"""轻雀周报入口。运行 python demo.py --help 查看用法。"""
import argparse
import json
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

from metrics import CN, LABELS, Stats, measure, window
from source import offline, online, tickets

ROOT = Path(__file__).resolve().parent
HEAD = ["执行人", "工单数量", "未处理工单数", "已处理未验收工单数", *LABELS]


def append(ws, values):
    ws.append(values)
    for cell in ws[ws.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"  # 外部昵称始终按文本，避免当作公式执行


def style(ws, widths):
    ws.freeze_panes = "B2"
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 54
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for row in ws:
        n = row[0].row
        total = row[0].value == "总计"
        if n > 1:
            ws.row_dimensions[n].height = 30
        for cell in row:
            color = "163654" if n == 1 else "CDEFE7" if total else "F0F6FA" if n % 2 == 0 else "FFFFFF"
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = Font(name="Microsoft YaHei", size=10, bold=n == 1 or total,
                             color="FFFFFF" if n == 1 else "163654")
            cell.alignment = Alignment(horizontal="left" if cell.column == 1 else "center",
                                       vertical="center", wrap_text=True)


def save_report(path, groups, log, start, stop, options):
    wb = Workbook()
    weekly = wb.active
    weekly.title = "轻雀工单数据"
    sizes = wb.create_sheet("有效样本量")
    notes = wb.create_sheet("统计口径")
    append(weekly, HEAD)
    append(sizes, ["执行人", *LABELS])
    total = Stats()
    for data in groups.values():
        total.merge(data)
    for name, data in [*groups.items(), ("总计", total)]:
        append(weekly, [name, data.count, data.pending, data.waiting, *data.means()])
        append(sizes, [name, *data.samples])
        for cell in weekly[weekly.max_row][4:]:
            cell.number_format = '0.00"h"'
    style(weekly, [23, 11, 14, 17, 14, 17, 23, 18, 18, 14, 20, 18])
    style(sizes, [23, 14, 17, 23, 18, 18, 14, 20, 18])
    log["忽略评论（第三方、创建前或关闭后）"] = total.ignored
    for pair in [
        ("轻雀周报", "统计说明与核对信息"),
        ("创建日期（北京时间）", f"{start} 至 {stop - timedelta(days=1)}，含首尾两天"),
        ("周末创建工单", "计入" if options.include_weekends else "排除，已纳入工单的等待时间仍按自然小时计"),
        ("评论来源", "轻雀 API" if options.online else "本地评论表"),
        ("时间范围", "按创建周选单，后续对话统计到导出时或实际关闭时。"),
        ("平均值", "往返回复按次数加权，其他指标按有效工单数加权。空白代表无样本。"),
        ("完成时间", "已关闭才计算关闭指标。缺少关闭时间时无法剔除关闭后的评论。"),
        ("最后回复", "仅执行人与创建人参与。若只有一次支持回复，处理时长为零。"),
        *log.items(),
    ]:
        append(notes, list(pair))
    style(notes, [40, 78])
    # 先写到同目录临时文件，写入成功后再替换旧报表。
    from tempfile import NamedTemporaryFile
    with NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as tmp:
        temp = Path(tmp.name)
    try:
        wb.save(temp)
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)
        wb.close()


def run(args=None):
    parser = argparse.ArgumentParser(description="按执行人生成轻雀周报，默认最近完整周四至周三")
    parser.add_argument("file", type=Path, help="轻雀工单导出 .xlsx")
    parser.add_argument("--week-end", type=date.fromisoformat, help="指定周三，如 2026-03-11")
    parser.add_argument("--include-weekends", action="store_true", help="纳入周六日创建的工单")
    parser.add_argument("--use-updated", action="store_true", help="缺少完成时间时采用最后更新时间近似")
    parser.add_argument("--members", type=Path, help="执行人账号到显示名的 JSON 文件")
    parser.add_argument("--output", type=Path, help="另存路径，默认在脚本旁")
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--comments", type=Path, help="独立评论工作簿，读取第一张表")
    group.add_argument("--online", action="store_true", help="显式启用在线查询")
    a = parser.parse_args(args)
    start, stop = window(datetime.now(CN).date(), a.week_end)
    path = a.output or ROOT / "上周轻雀工单数据统计表.xlsx"
    if path.suffix.lower() != ".xlsx" or any(
            f and path.resolve() == f.resolve() for f in (a.file, a.comments, a.members)):
        raise ValueError("输出必须是独立的 xlsx 文件")
    members = {}
    if a.members:
        members = json.loads(a.members.read_text(encoding="utf-8-sig"))
        if (not isinstance(members, dict) or not members
                or not all(isinstance(v, str) and v.strip() == v and v and v != "总计"
                           for v in [*members, *members.values()])
                or len(set(members.values())) != len(members)):
            raise ValueError("成员配置需要非空且不重名的账号与显示名")
    log = Counter()
    work = load_workbook(a.file, read_only=True, data_only=True)
    try:
        sheet = work["工单"] if "工单" in work.sheetnames else work.worksheets[0]
        tasks = list(tickets(sheet, start, stop, a.include_weekends, members, a.use_updated, log))
        keys = [t.key for t in tasks]
        if not tasks:
            raise ValueError("本期没有符合条件的工单，请核对 --week-end、成员和周末选项")
        if a.online:
            comments = online(keys)
        elif a.comments:
            other = load_workbook(a.comments, read_only=True, data_only=True)
            try:
                comments = offline(other.worksheets[0], set(keys))
            finally:
                other.close()
        elif "评论" in work.sheetnames:
            comments = offline(work["评论"], set(keys))
        else:
            raise ValueError("缺少评论数据，请使用 --comments 或 --online，不能只靠工单状态计算回复时间")
    finally:
        work.close()
    groups = {name: Stats() for name in members.values()}
    for task in tasks:
        name = members.get(task.owner, task.owner)
        if name == "总计":
            raise ValueError("请用 --members 为名为总计的执行人设置别名")
        if not comments.get(task.key):
            log["无评论记录的工单"] += 1
        groups.setdefault(name, Stats()).merge(measure(task, comments.get(task.key, [])))
    path.parent.mkdir(parents=True, exist_ok=True)
    save_report(path, groups, log, start, stop, a)
    print(f"{start} 至 {stop - timedelta(days=1)} | {len(tasks)} 张工单 | {path.name}")
    if log["已关闭但缺少完成时间"]:
        print("注意：部分已关闭工单缺少完成时间，已从关闭类均值中排除。详见统计口径。")
    return path


if __name__ == "__main__":
    try:
        run()
    except (OSError, ValueError, BadZipFile, InvalidFileException) as err:
        raise SystemExit(f"未生成周报：{err}") from None

"""生成完全虚构的示例，兼容原始前八行说明的导出布局。"""
from pathlib import Path
from openpyxl import Workbook


def generate(path):
    book = Workbook()
    ws = book.active
    ws.title = "工单"
    for i in range(7):
        ws.append(["虚构示例" if i == 0 else None])
    ws.append(["任务编号"] + [None]*8 + ["执行人", "状态", "创建时间", "创建人"]
              + [None]*9 + ["最后更新时间", "完成时间"])
    for key, agent, day, closed in [
        ("T1", "agent-a", "05", True), ("T2", "agent-a", "06", False),
        ("T3", "agent-b", "09", False), ("T4", "agent-b", "07", True),
        ("T5", "agent-b", "11", True), ("T6", "agent-a", "12", True),
    ]:
        prefix = "2026-03-" + day + " "
        ws.append([key] + [None]*8 + [agent, "已关闭" if closed else "处理中",
                  prefix+"09:00:00", "client"] + [None]*9 + [prefix+"17:00:00",
                  prefix+"16:00:00" if closed else None])
    comments = book.create_sheet("评论")
    comments.append(["任务编号", "评论时间", "评论人"])
    for key, day, author, hour in [
        ("T1", "05", "agent-a", 10), ("T1", "05", "client", 11),
        ("T1", "05", "agent-a", 13), ("T1", "05", "client", 14),
        ("T2", "06", "agent-a", 12), ("T4", "07", "agent-b", 10),
        ("T5", "11", "agent-b", 11), ("T5", "11", "client", 14),
    ]:
        comments.append([key, f"2026-03-{day} {hour}:00:00", author])
    book.save(path)


if __name__ == "__main__":
    output = Path(__file__).resolve().parent / "example.xlsx"
    generate(output)
    print(output.name)

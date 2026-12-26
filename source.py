"""读取工作簿或按原脚本的接口契约查询评论。不记录凭据和响应正文。"""
import json
import os
import re
from collections import defaultdict
from urllib.error import URLError
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, build_opener, Request

from metrics import Ticket, timestamp


def text(value):
    return "" if value is None else str(value).strip()


def task_key(value):
    key = text(value)
    if not key or (isinstance(value, (float, int)) and len(key) > 15) or re.fullmatch(
            r"\d+(\.\d+)?[Ee][+-]?\d+", key):
        raise ValueError("工单编号缺失或精度不安全，请使用原始文本编号")
    return key


def find(row, names):
    return next((row.index(n) for n in names if n in row), None)


def tickets(sheet, start, stop, weekends, members, use_updated, log):
    aliases = [("任务编号", "工单编号", "任务ID", "任务 ID", "工单ID"),
               ("执行人", "负责人"), ("状态", "任务状态", "工单状态"),
               ("创建时间", "任务创建时间"), ("创建人", "创建者")]
    columns = None
    rows = sheet.iter_rows(values_only=True)
    found = False
    seen = set()
    for line, raw in enumerate(rows, 1):
        if columns is None:
            labels = list(map(text, raw))
            positions = [find(labels, names) for names in aliases]
            if None not in positions:
                done = find(labels, ("完成时间", "关闭时间", "工单完成时间", "任务完成时间"))
                update = find(labels, ("最后更新时间", "更新时间", "最近更新时间"))
                columns = positions
                log["标题行"] = line
                continue
            if line < 9:
                continue
            if len(raw) < 23:
                raise ValueError("未识别工单表头，原版布局需要至少 23 列")
            columns, done, update = [0, 9, 10, 11, 12], None, 22
            log["按原版固定列读取"] += 1
        if not any(map(text, raw)):
            continue
        found = True
        try:
            key, owner, state, created, creator = [raw[i] for i in columns]
            created = timestamp(created)
            if not start <= created.date() < stop:
                log["非本期"] += 1
                continue
            if not weekends and created.weekday() >= 5:
                log["周末创建"] += 1
                continue
            owner, creator, state = map(text, (owner, creator, state))
            if members and owner not in members:
                log["非配置成员"] += 1
                continue
            if not owner or not creator or not state or owner == creator:
                raise ValueError("缺少角色、状态或执行人与创建人相同")
            key = task_key(key)
            if key in seen:
                raise ValueError("本期内存在重复编号")
            seen.add(key)
            closed = None
            if state == "已关闭":
                if done is not None and text(raw[done]):
                    closed = timestamp(raw[done])
                elif use_updated and update is not None and text(raw[update]):
                    closed = timestamp(raw[update])
                    log["用更新时间代替完成时间"] += 1
                else:
                    log["已关闭但缺少完成时间"] += 1
                if closed and closed < created:
                    raise ValueError("完成时间早于创建时间")
            yield Ticket(key, owner, creator, created, closed, state)
        except (ValueError, OverflowError, IndexError, OSError, TypeError) as exc:
            raise ValueError(f"工单第 {line} 行格式错误，检查时间、文本编号、重复、状态与双方身份") from exc
    if not found and columns is None:
        raise ValueError("未找到工单数据或可用表头")


def offline(sheet, wanted):
    rows = sheet.iter_rows(values_only=True)
    head = list(map(text, next(rows, ())))
    columns = [find(head, names) for names in (("任务编号", "工单编号", "任务ID"),
               ("评论时间", "创建时间"), ("评论人", "评论者", "用户名"))]
    if None in columns:
        raise ValueError("评论表首行需要任务编号、评论时间、评论人")
    result = defaultdict(list)
    for i, row in enumerate(rows, 2):
        if not any(map(text, row)):
            continue
        try:
            k, when, author = (row[c] for c in columns)
            key = task_key(k)
            if key in wanted:
                if not text(author):
                    raise ValueError
                result[key].append((timestamp(when), text(author)))
        except (IndexError, TypeError, ValueError, OverflowError, OSError) as exc:
            raise ValueError(f"评论表第 {i} 行无效") from exc
    return result


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, *args, **kwargs):
        return None


def post(url, body, token=None):
    parts = urlsplit(url)
    if (parts.scheme != "https" or not parts.hostname or parts.username is not None
            or parts.password is not None or parts.query or parts.fragment):
        raise ValueError("请配置不含凭据和查询参数的 HTTPS 接口")
    headers = {"Content-Type": "application/json"}
    if token:
        headers["Authorization"] = "Bearer " + token
    req = Request(url, data=json.dumps(body).encode(), headers=headers, method="POST")
    try:
        with build_opener(NoRedirect).open(req, timeout=25) as resp:
            data = json.load(resp)
    except (URLError, OSError, ValueError) as exc:
        raise ValueError("轻雀请求失败，检查网络、证书、授权与接口地址") from exc
    if not isinstance(data, dict) or str(data.get("code", 0)) not in ("0", "200") or data.get("success") is False:
        raise ValueError("接口返回失败状态，请检查当前租户的响应契约")
    return data.get("result")


def online(keys):
    names = ("TOKEN_URL", "COMMENTS_URL", "APP_KEY", "SECRET_KEY", "TENANT_ID")
    cfg = {k: os.getenv("QINGQUE_" + k) for k in names}
    if not all(cfg.values()) or not cfg["TENANT_ID"].isdigit():
        raise ValueError("缺少轻雀环境变量，或租户编号不是数字")
    auth = post(cfg["TOKEN_URL"], {"appKey": cfg["APP_KEY"], "secretKey": cfg["SECRET_KEY"]})
    if not isinstance(auth, dict) or not isinstance(auth.get("accessToken"), str) or not auth["accessToken"]:
        raise ValueError("未获取有效访问令牌")
    result = {}
    for i, key in enumerate(keys, 1):
        data = post(cfg["COMMENTS_URL"], {"tenantId": int(cfg["TENANT_ID"]),
                    "taskIds": [key], "startAt": 0, "endAt": 0}, auth["accessToken"])
        try:
            if not isinstance(data, list) or len(data) != 1 or not isinstance(data[0], dict):
                raise ValueError
            row = data[0]
            if str(row.get("taskId", key)) != key or not isinstance(row["commentTimes"], list):
                raise ValueError
            events = []
            for event in row["commentTimes"]:
                author = text(event["createdBy"]["userName"])
                if not author:
                    raise ValueError
                events.append((timestamp(event["createdAt"]), author))
            result[key] = events
        except (KeyError, TypeError, ValueError, OverflowError, OSError) as exc:
            raise ValueError(f"第 {i} 张工单的评论响应不完整，未生成周报") from exc
    return result

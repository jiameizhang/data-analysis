"""轻雀周报：时间口径及可合并的分子、分母。"""
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta, timezone
from math import isfinite

CN = timezone(timedelta(hours=8))
LABELS = (
    "平均响应时长", "平均用户首次回复时间", "平均用户首次回复到最后一次回复时间",
    "平均技术支持回复用户时间", "平均用户回复技术支持时间", "平均处理时长",
    "平均最后一次回复时间到工单关闭", "平均整体工单完结时长",
)


def timestamp(value):
    if isinstance(value, datetime):
        dt = value
    elif isinstance(value, date):
        dt = datetime.combine(value, time.min)
    elif isinstance(value, (int, float)) or str(value).strip().isdigit():
        n = float(value)
        if not isfinite(n) or not 1e9 <= n < 1e14:
            raise ValueError("时间戳应为秒或毫秒")
        dt = datetime.fromtimestamp(n / 1000 if n >= 1e11 else n, CN)
    else:
        dt = datetime.fromisoformat(str(value).strip().replace("/", "-").replace("Z", "+00:00"))
    return dt.astimezone(CN) if dt.tzinfo else dt.replace(tzinfo=CN)


def window(today, end=None):
    # 最近完整的周四到周三，以周四零点为右开边界。
    stop = today - timedelta(days=(today.weekday() - 3) % 7)
    if end:
        if end.weekday() != 2:
            raise ValueError("--week-end 必须是周三")
        stop = end + timedelta(days=1)
    return stop - timedelta(days=7), stop


@dataclass(frozen=True)
class Ticket:
    key: str
    owner: str
    creator: str
    created: datetime
    closed: datetime | None
    status: str


@dataclass
class Stats:
    count: int = 0
    pending: int = 0
    waiting: int = 0
    seconds: list = field(default_factory=lambda: [0.0] * 8)
    samples: list = field(default_factory=lambda: [0] * 8)
    ignored: int = 0

    def add(self, i, start, end):
        self.seconds[i] += (end - start).total_seconds()
        self.samples[i] += 1

    def merge(self, other):
        for key in ("count", "pending", "waiting", "ignored"):
            setattr(self, key, getattr(self, key) + getattr(other, key))
        for i in range(8):
            self.seconds[i] += other.seconds[i]
            self.samples[i] += other.samples[i]

    def means(self):
        return [s / n / 3600 if n else None for s, n in zip(self.seconds, self.samples)]


def measure(t, comments):
    if t.closed and t.closed < t.created:
        raise ValueError("关闭时间早于创建时间")
    result = Stats(count=1)
    if t.closed:
        result.add(7, t.created, t.closed)
    # 仅统计当前执行人和创建人的对话，第三方不切断对话轮次。
    events = []
    for moment, author in comments:
        if (author not in (t.owner, t.creator) or moment < t.created
                or (t.closed and moment > t.closed)):
            result.ignored += 1
        else:
            events.append((moment, author))
    events.sort(key=lambda e: e[0])
    first_support = first_user = previous = None
    for moment, author in events:
        if author == t.owner and first_support is None:
            first_support = moment
            result.add(0, t.created, moment)
        if previous and previous[1] != author:
            if author == t.owner:
                result.add(3, previous[0], moment)
            else:
                result.add(4, previous[0], moment)
                if first_user is None:
                    first_user = moment
                    result.add(1, previous[0], moment)
        previous = moment, author
    if first_support is None:
        result.pending = 1
    else:
        result.waiting = int(t.status != "已关闭")
        result.add(5, first_support, events[-1][0])
        if first_user is not None:
            result.add(2, first_user, events[-1][0])
    if t.closed and events:
        result.add(6, events[-1][0], t.closed)
    return result

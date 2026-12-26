import unittest
from collections import Counter
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from demo import run
from example import generate
from metrics import Ticket, measure, timestamp, window
from source import online, tickets, post


class WeeklyTests(unittest.TestCase):
    def setUp(self):
        self.start = timestamp("2026-03-05 09:00:00")
        self.ticket = Ticket("1", "s", "u", self.start, self.at(10), "已关闭")

    def at(self, hours):
        return self.start + timedelta(hours=hours)

    def test_eight_measures(self):
        events = [(self.at(i), a) for i, a in [(11, "s"), (7, "s"), (1, "s"),
                  (2, "s"), (3, "bot"), (4, "u"), (6, "u"), (-1, "u")]]
        stats = measure(self.ticket, events)
        self.assertEqual(stats.means(), [1, 2, 3, 1, 2, 6, 3, 10])
        self.assertEqual(stats.ignored, 3)

    def test_first_reply_not_first_comment(self):
        stats = measure(self.ticket, [(self.at(i), a) for i, a in [(1, "u"), (2, "s"), (5, "u")]])
        self.assertEqual(stats.means(), [2, 3, 0, 1, 3, 3, 5, 10])

    def test_empty_and_zero(self):
        self.assertEqual(measure(self.ticket, []).means(), [None]*7+[10])
        self.assertEqual(measure(self.ticket, [(self.at(10), "s")]).means()[5:7], [0, 0])

    def test_reject_plain_http(self):
        with self.assertRaises(ValueError):
            post("http://example.invalid", {})

    def test_external_comments_and_aliases(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            path, comments = folder / "input.xlsx", folder / "comments.xlsx"
            generate(path)
            work = load_workbook(path)
            external = Workbook()
            for row in work["评论"].values:
                external.active.append(row)
            external.save(comments)
            del work["评论"]
            work.save(path)
            work.close()
            config = folder / "members.json"
            config.write_text('{"agent-a":"=demo", "absent":"Nobody"}', encoding="utf-8")
            dest = folder / "weekly.xlsx"
            args = [str(path), "--output", str(dest), "--week-end", "2026-03-11"]
            with self.assertRaises(ValueError):
                run(args)
            self.assertFalse(dest.exists())
            run(args + ["--members", str(config), "--comments", str(comments)])
            report = load_workbook(dest)
            self.assertEqual(report.active["A2"].data_type, "s")
            self.assertEqual(report.active["B3"].value, 0)
            self.assertIsNone(report.active["E3"].value)
            self.assertEqual(report.active["B4"].value, 2)
            report.close()

    def test_week(self):
        for day in (12, 15, 18):
            self.assertEqual(window(date(2026, 3, day)), (date(2026, 3, 5), date(2026, 3, 12)))
        with self.assertRaises(ValueError):
            window(date.today(), date(2026, 3, 12))

    def test_original_columns(self):
        ws = Workbook().active
        for _ in range(8):
            ws.append(["导出说明"])
        row = ["100000000000000098"] + [None]*8 + ["s", "已关闭", self.start.replace(tzinfo=None),
               "u"] + [None]*9 + [self.at(10).replace(tzinfo=None)]
        ws.append(row)
        args = (ws, date(2026, 3, 5), date(2026, 3, 12), False, {})
        self.assertIsNone(next(tickets(*args, False, Counter())).closed)
        self.assertEqual(next(tickets(*args, True, Counter())).closed, self.at(10))
        ws.append(row)
        with self.assertRaises(ValueError):
            list(tickets(*args, False, Counter()))

    def test_output_and_weights(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "input.xlsx"
            dest = Path(tmp) / "weekly.xlsx"
            generate(path)
            args = [str(path), "--week-end", "2026-03-11", "--output", str(dest)]
            run(args)
            book = load_workbook(dest)
            self.assertEqual(len(book.sheetnames), 3)
            total = list(book.worksheets[0].values)[-1]
            self.assertEqual(total[:4], ("总计", 4, 1, 1))
            for actual, expected in zip(total[4:], (2, 2, 1.5, 2, 5/3, 7/3, 2, 7)):
                self.assertAlmostEqual(actual, expected)
            self.assertEqual(list(book.worksheets[1].values)[-1][1:], (3, 2, 2, 1, 3, 3, 2, 2))
            book.close()
            run(args + ["--include-weekends"])
            book = load_workbook(dest)
            self.assertEqual(list(book.worksheets[0].values)[-1][1], 5)
            book.close()

    @patch.dict("os.environ", {"QINGQUE_" + key: "1" for key in
                               ("TOKEN_URL", "COMMENTS_URL", "APP_KEY", "SECRET_KEY", "TENANT_ID")})
    @patch("source.post")
    def test_online_contract(self, post):
        auth = {"accessToken": "mock"}
        post.side_effect = [auth, [{"taskId": "1", "commentTimes": [{
            "createdAt": int(self.start.timestamp()*1000), "createdBy": {"userName": "s"}}]}]]
        self.assertEqual(online(["1"]), {"1": [(self.start, "s")]})
        post.side_effect = [auth, []]
        with self.assertRaises(ValueError):
            online(["1"])


if __name__ == "__main__":
    unittest.main()

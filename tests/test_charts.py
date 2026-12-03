import unittest

from spr_charts import pace_bins, pace_series


class PaceBinsTest(unittest.TestCase):
    def test_moscow_monday_starts_before_utc_monday(self):
        labels, counts, unit, _ = pace_bins(
            ["2026-01-04T20:59:59Z", "2026-01-04T21:00:00Z"],
            "2025-12-01T09:00:00Z",
            "2026-01-05T23:59:59+03:00",
        )
        self.assertEqual(unit, "week")
        self.assertEqual(labels[-2:], ["29.12", "05.01"])
        self.assertEqual(counts[-2:], [1, 1])


    def test_uses_only_finish_dates_when_everyone_started(self):
        metrics = {
            "N": 100, "started": 99, "snap": "2026-01-15T23:59:59+03:00",
            "first_dates": ["2026-01-02T10:00:00+03:00"] * 99,
            "done_dates": ["2026-01-03T10:00:00+03:00"] * 4,
        }
        self.assertEqual(set(pace_series(metrics)[1]), {"starts"})
        metrics["done_dates"].append("2026-01-04T10:00:00+03:00")
        series = pace_series(metrics)[1]
        self.assertEqual({key: sum(values) for key, values in series.items()},
                         {"starts": 99, "finishes": 5})
        metrics["started"] = 100
        metrics["first_dates"].append("2026-01-15T10:00:00+03:00")
        metrics["done_dates"] = metrics["done_dates"][:1]
        self.assertEqual({key: sum(values) for key, values in pace_series(metrics)[1].items()},
                         {"finishes": 1})
        metrics["done_dates"] = []
        self.assertEqual(pace_series(metrics)[1], {})

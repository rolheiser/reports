import unittest

from spr_charts import pace_bins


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

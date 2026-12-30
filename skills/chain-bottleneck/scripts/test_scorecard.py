"""验证公开示例、分档边界和无效输入。"""
import json
import unittest
from pathlib import Path

from bottleneck_scorecard import score, to_markdown


class ScorecardTests(unittest.TestCase):
    def setUp(self):
        self.case = json.loads((Path(__file__).resolve().parents[1] / "examples/haijia-scorecard.json").read_text(encoding="utf-8"))

    def test_example(self):
        result, verdict = score(self.case)
        self.assertEqual((result["raw_factor_points"], result["penalty_points"], result["final_score"]), (69, 8, 61))
        self.assertEqual(verdict, "Worth tracking")
        expected = (Path(__file__).resolve().parents[1] / "examples/haijia-expected.md").read_text(encoding="utf-8")
        self.assertEqual(to_markdown(result) + "\n", expected)

    def test_boundaries(self):
        self.case["penalties"] = dict.fromkeys(self.case["penalties"], 0)
        for rating, label in [(5, "Top research priority"), (3.5, "High research priority"), (2.75, "Worth tracking"), (0, "Early lead or low priority")]:
            with self.subTest(rating=rating):
                self.case["factors"] = dict.fromkeys(self.case["factors"], rating)
                self.assertEqual(score(self.case)[1], label)

    def test_invalid_ratings(self):
        for invalid in [True, "1", float("nan"), float("inf"), -1, 6]:
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                self.case["factors"]["demand_inflection"] = invalid
                score(self.case)

    def test_missing_risk(self):
        del self.case["penalties"]["cyclicality"]
        with self.assertRaises(ValueError):
            score(self.case)

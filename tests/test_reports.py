"""Run: python tests/test_reports.py"""
import copy
import json
import sys
import tempfile
import unittest
from pathlib import Path

SKILL = Path(__file__).resolve().parent.parent / "refaq-reports"
sys.path.insert(0, str(SKILL / "scripts"))
import build_docx
import build_pptx
import common as c


def example(name):
    return c.load(SKILL / "examples" / f"{name}.json")


class Reports(unittest.TestCase):
    def test_examples_build(self):
        with tempfile.TemporaryDirectory() as d:
            for name in ("monthly", "performance"):
                data = example(name)
                self.assertEqual(c.validate(data), ([], []))
                build_docx.build(data, Path(d) / "a.docx")
                build_pptx.build(data, str(Path(d) / "a.pptx"))

    def test_missing_fields_are_reported(self):
        data = example("monthly")
        del data["department"]
        self.assertIn("department", c.validate(data)[0][0])

    def test_sensitive_numbers_are_caught(self):
        for text in ("هوية 1012345678", "جوال 0551234567", "+966 55 123 4567", "٠٥٥١٢٣٤٥٦٧", "SA0380000000608010167519"):
            data = copy.deepcopy(example("monthly"))
            data["summary"] = text
            self.assertTrue(c.validate(data)[1], text)

    def test_kpi_rules(self):
        k = lambda **kw: c.kpi_score({"name": "x", **kw})
        self.assertAlmostEqual(k(target=94, actual=93), 93 / 94)
        self.assertEqual(k(target=45, actual="٤٥"), 1)
        self.assertEqual(k(target=50, actual=89), 1)
        self.assertEqual(k(target=24, actual=30, polarity="-"), 0.8)
        self.assertEqual(k(target=24, actual=0, polarity="-"), 1)
        self.assertEqual(k(target=10, actual=None), 0)
        self.assertIsNone(k(target=10, actual=None, status="مؤجل"))


if __name__ == "__main__":
    unittest.main()

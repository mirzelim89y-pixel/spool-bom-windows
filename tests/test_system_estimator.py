import tempfile
import unittest
from pathlib import Path

import openpyxl
from system_estimate_core import (
    Segment, append_segment, calibration, export_excel, pipe_size,
    pipe_size_candidates, polyline_mm, summarize,
)


def segment(route_id="R1", wall=3.91, plan=12000, vertical=3000):
    return Segment(route_id, "CS", 60.3, wall, plan, vertical,
                   "GA.pdf", 1, "Deck A", "PID.pdf", 3, 100)


class EstimatorTests(unittest.TestCase):
    def test_calibration_and_polyline(self):
        scale = calibration([(0, 0), (100, 0)], 10000)
        self.assertEqual(scale, 100)
        self.assertEqual(polyline_mm([(0, 0), (100, 0), (100, 50)], scale), 15000)
        with self.assertRaises(ValueError):
            calibration([(1, 1), (1, 1)], 500)

    def test_invalid_numbers_and_route(self):
        for size in ("0 x 1", "10 x 5", "20", "-20 x 3"):
            with self.assertRaises(ValueError):
                pipe_size(size)
        with self.assertRaises(ValueError):
            polyline_mm([(0, 0), (1, 1)], float("nan"))
        with self.assertRaises(ValueError):
            polyline_mm([(0, 0)], 100)

    def test_candidates_and_decimal_comma(self):
        self.assertEqual(pipe_size("60,3 × 3,91"), (60.3, 3.91))
        self.assertEqual(pipe_size_candidates("60.3x3.91\n60,3 x 5,54\n60.3x3.91"), [(60.3, 3.91), (60.3, 5.54)])
        self.assertEqual(pipe_size_candidates(""), [])

    def test_sum_separates_wall_thickness(self):
        rows = [segment("R1"), segment("R2"), segment("R3", wall=5.54, plan=1000, vertical=0)]
        self.assertEqual(summarize(rows), [("CS", 60.3, 3.91, 2, 30000), ("CS", 60.3, 5.54, 1, 1000)])

    def test_duplicate_route(self):
        rows = [segment("R1")]
        with self.assertRaises(ValueError):
            append_segment(rows, segment(" r1 "))
        with self.assertRaises(ValueError):
            summarize([segment("R1"), segment("r1")])
        self.assertEqual(len(rows), 1)

    def test_no_uncalibrated_plan(self):
        with self.assertRaises(ValueError):
            Segment("R1", "CS", 60.3, 3.91, 100, 0, "ga", 1, "deck", "pid", 1)

    def test_export_and_sources(self):
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / "estimate.xlsx"
            export_excel(target, [segment("R1"), segment("R2")])
            wb = openpyxl.load_workbook(target)
            try:
                self.assertIn("PRELIMINARY", wb["Pipe estimate"]["A1"].value)
                self.assertEqual(wb["Pipe estimate"]["E4"].value, 30000)
                self.assertEqual(wb["Pipe estimate"]["F4"].value, 30)
                self.assertEqual(wb["Route detail"]["H3"].value, "GA.pdf")
                self.assertEqual(wb["Route detail"]["K3"].value, "PID.pdf")
            finally:
                wb.close()


if __name__ == "__main__":
    unittest.main()

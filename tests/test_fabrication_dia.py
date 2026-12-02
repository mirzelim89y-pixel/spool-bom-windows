import tempfile
import unittest
from pathlib import Path
import openpyxl

from fabrication_dia import nominal_sizes, read_pdf_fab, estimate_fab, fabrication_dia
import spool_register as reg


def part(kind, desc, qty=1, no=1, dn="", length=None):
    return dict(type=kind, desc=desc, qty=qty, no=no, dn=dn, length=length, spool="S1")


def metadata(**kw):
    return dict(src="sample.pdf", page=1, block="B", system="FM", **kw)


class FabTests(unittest.TestCase):
    def test_nominal_conversion(self):
        self.assertEqual(nominal_sizes("DN100 x DN50"), [4, 2])
        self.assertEqual(nominal_sizes('REDUCER 4" x 2"'), [4, 2])
        self.assertEqual(nominal_sizes('TEE 4 x 2"'), [4, 2])
        self.assertEqual(nominal_sizes('PIPE 1 1/2"'), [1.5])
        self.assertEqual(nominal_sizes("DN65"), [2.5])
        self.assertEqual(nominal_sizes("DN77"), [None])

    def test_explicit_pdf_total(self):
        self.assertEqual(read_pdf_fab("FABRICATION DIA-INCH: 16,5")[:2], (16.5, "PDF"))
        self.assertEqual(read_pdf_fab('SHOP WELD SUMMARY: 2 x DN100; 1 x 2"')[:2], (10, "PDF"))
        self.assertEqual(read_pdf_fab("FAB DIA INCH: 0")[:2], (0, "PDF"))
        self.assertEqual(read_pdf_fab("FAB DIA INCH: 4\nFAB DIA INCH: 6")[1], "REVIEW")
        self.assertEqual(read_pdf_fab("INSTALLATION DIA INCH: 8")[1], "MISSING")

    def test_fitting_estimates(self):
        rows = [part("ELBOW", 'ELBOW 4" BW'), part("FLANGE", 'FLANGE 4" WN', qty=2)]
        self.assertEqual(estimate_fab(rows)[:2], (16, "ESTIMATE"))
        self.assertEqual(estimate_fab([part("REDUCER", 'REDUCER 4" x 2"')])[0], 6)
        self.assertEqual(estimate_fab([part("TEE", 'TEE 4" x 2"')])[0], 10)
        self.assertEqual(estimate_fab([part("PIPE", 'PIPE 4"')])[1], "REVIEW")
        self.assertEqual(estimate_fab(rows + [part("PENETRATION", "PENETRATION DN100")])[0], None)

    def test_precedence_and_incomplete(self):
        rows = [part("ELBOW", 'ELBOW 4"')]
        self.assertEqual(fabrication_dia({"fab_pdf": (9, "PDF", "explicit")}, rows)[0], 9)
        self.assertEqual(fabrication_dia({"part_list_complete": False}, rows)[0], None)
        self.assertEqual(fabrication_dia({}, rows, False)[0], None)

    def test_material_revision_and_export(self):
        rows = [part("PIPE", 'PIPE 4" SCH 40S ASTM A312 TP316L', dn='4"', length=500),
                part("ELBOW", 'ELBOW 4" BW', no=2)]
        rr = reg.build_rows(rows, {"S1": metadata(rev="B02", fab_pdf=(12, "PDF", "explicit"))})
        self.assertEqual(rr[0][reg.COL["Material"]], "SS")
        self.assertEqual(rr[0][reg.COL["Rev"]], "B02")
        self.assertEqual(rr[0][reg.COL["Pipe (SCH)"]], "Sch-40S")
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "register.xlsx"
            reg.write_excel(path, rr)
            wb = openpyxl.load_workbook(path)
            try:
                self.assertEqual(wb["ÜMUMİ"].cell(2, reg.COL["Fab Dia \nINCH"] + 1).value, 12)
                self.assertEqual(wb["MIRNEX Fab Review"]["C4"].value, "PDF")
            finally:
                wb.close()

    def test_reordered_template_and_preserve_manual(self):
        rows = [part("ELBOW", 'ELBOW 4"')]
        rr = reg.build_rows(rows, {"S1": metadata()})
        with tempfile.TemporaryDirectory() as directory:
            src = Path(directory) / "source.xlsx"
            dest = Path(directory) / "out.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["Project register"])
            ws.append(["Welder ID", "Fabrication Dia Inch", "Revision", "Spool Number", "No", "Custom field"])
            ws.append(["W01", 99, "OLD", "S1", 5, "KEEP"])
            wb.save(src)
            wb.close()
            reg.write_excel(dest, rr, source_register=src)
            wb = openpyxl.load_workbook(dest)
            try:
                ws = wb.worksheets[0]
                self.assertEqual(ws["A3"].value, "W01")
                self.assertEqual(ws["B3"].value, 99)
                self.assertEqual(ws["C3"].value, "C01")
                self.assertEqual(ws["F3"].value, "KEEP")
                self.assertEqual(ws["G2"].value, "REMARKS")
                self.assertEqual(wb["MIRNEX Fab Review"]["B4"].value, 8)
                self.assertEqual(wb["MIRNEX Fab Review"]["D4"].value, 99)
            finally:
                wb.close()


if __name__ == "__main__":
    unittest.main()

import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl
import spool_bom as core
import spool_register as reg
from safe_io import default_bom_path, save_workbook


def meta(page=1, src="drawing.pdf", cuts=None):
    return dict(src=src, page=page, system="SW", weight=10, cls="II",
                block="P-FWD", hold=False, tbc=False, cuts=[500] if cuts is None else cuts)


def pipe(spool="P-FWD-SW100-5", length=500, qty=1, dn='2"', no=1):
    desc = f"PIPE {dn} SCH 40"
    return dict(spool=spool, page=1, src="drawing.pdf", no=no, type="PIPE",
                desc=desc, raw=desc, dn=dn, qty=qty, length=length)


class RegressionTests(unittest.TestCase):
    def setUp(self):
        self.sp = "P-FWD-SW100-5"
        self.rows = [pipe(self.sp)]
        self.spools = {self.sp: meta()}

    def test_shifted_header_and_network_copy_match_local_pdf(self):
        import fitz
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "different-vessel.pdf"
            with fitz.open() as doc:
                for page_no, y in enumerate((50, 180), 1):
                    page = doc.new_page(width=800, height=600)
                    for x, offset, value in [
                        (30, 0, f"SPOOL: SHIP-{page_no}"), (30, 20, "CLASS: II"),
                        (30, 40, "BLOCK: FWD"), (360, 0, "No."), (410, 0, "SIZE"),
                        (480, 0, "Description"), (670, 0, "Qty"), (730, 0, "Total"),
                        (360, 22, "1"), (410, 22, "50 mm"), (480, 22, "PIPE DN50"),
                        (670, 22, "2"), (730, 22, "980"), (360, 52, "NOTES")
                    ]:
                        page.insert_text((x, y + offset), value)
                doc.save(path)
            warnings = []
            expected = core.parse_pdf(path, warnings)
            self.assertEqual([r['length'] for r in expected[0]], [980, 980])
            remote_warnings = []
            with patch.object(core, "is_network_path", return_value=True):
                actual = core.parse_pdf_parallel(path, remote_warnings, workers=1)
            self.assertEqual(expected, actual)
            self.assertEqual(warnings, remote_warnings)

    def test_automatic_output_uses_local_folder_for_network_drawings(self):
        with tempfile.TemporaryDirectory() as folder:
            pdf = Path(folder) / "A" / "test.pdf"
            with patch("safe_io.is_network_path", return_value=False):
                self.assertEqual(Path(default_bom_path(pdf)), pdf.with_name("test_BOM_mm.xlsx"))
            with patch.dict("os.environ", {"LOCALAPPDATA": folder}), patch("safe_io.is_network_path", return_value=True):
                local = Path(default_bom_path(pdf))
                self.assertTrue(local.is_relative_to(Path(folder) / "MIRNEX" / "Reports"))
                self.assertEqual(local.name, "test_BOM_mm.xlsx")
                self.assertNotEqual(local, Path(default_bom_path(Path(folder) / "B" / pdf.name)))

    def test_network_save_reports_transfer_and_produces_readable_excel(self):
        with tempfile.TemporaryDirectory() as folder:
            out = Path(folder) / "result.xlsx"
            notes = []
            wb = openpyxl.Workbook()
            wb.active["A1"] = "MIRNEX"
            with patch("safe_io.is_network_path", return_value=True):
                save_workbook(wb, out, notes.append)
            self.assertEqual(len(notes), 3)
            self.assertIn("şəbəkə", notes[1])
            loaded = openpyxl.load_workbook(out)
            self.assertEqual(loaded.active["A1"].value, "MIRNEX")
            loaded.close()

    def test_network_save_preserves_existing_output_after_failed_copy(self):
        with tempfile.TemporaryDirectory() as folder:
            out = Path(folder) / "existing.xlsx"
            out.write_bytes(b"original")
            with patch("safe_io.is_network_path", return_value=True), patch(
                "safe_io.shutil.copyfile", side_effect=OSError("network unavailable")
            ):
                with self.assertRaises(OSError):
                    save_workbook(openpyxl.Workbook(), out)
            self.assertEqual(out.read_bytes(), b"original")
            self.assertEqual(list(out.parent.iterdir()), [out])

    def test_duplicate_rejected_without_mutation(self):
        with self.assertRaisesRegex(ValueError, "Duplicate spool IDs"):
            core.merge_spool_results(self.rows, self.spools, [pipe(self.sp)], {self.sp: meta(src="rev2.pdf")})
        self.assertEqual(len(self.rows), 1)
        self.assertEqual(self.spools[self.sp]["src"], "drawing.pdf")

    def test_distinct_spools_merge(self):
        core.merge_spool_results(self.rows, self.spools, [pipe("another")], {"another": meta(page=2)})
        self.assertEqual(len(self.rows), 2)
        self.assertEqual(len(self.spools), 2)

    def test_summary_matches_cut_list(self):
        bom, sl = core.summarize(self.rows, self.spools)
        self.assertEqual(bom[0]["mm"], 500)
        self.assertTrue(sl[0]["ok"])

    def test_missing_length_and_empty_spool_not_ok(self):
        self.spools[self.sp]["cuts"] = [0]
        _, sl = core.summarize([pipe(self.sp, length=None)], self.spools)
        self.assertFalse(sl[0]["ok"])
        self.spools[self.sp]["cuts"] = []
        _, sl = core.summarize([], self.spools)
        self.assertFalse(sl[0]["ok"])

    def test_cancellation_before_parse(self):
        event = threading.Event()
        event.set()
        with patch.object(core, "count_pages", return_value=1), patch.object(core, "parse_pdf") as parse:
            with self.assertRaises(core.Cancelled):
                core.parse_pdf_parallel("ignored.pdf", [], workers=1, cancel=event)
            parse.assert_not_called()

    def test_sequential_cancellation_during_progress(self):
        event = threading.Event()
        def fake_parse(path, warnings, cb):
            event.set()
            cb("reading", 1, 2)
        with patch.object(core, "count_pages", return_value=2), patch.object(core, "parse_pdf", side_effect=fake_parse):
            with self.assertRaises(core.Cancelled):
                core.parse_pdf_parallel("ignored.pdf", [], workers=1, cancel=event)

    def test_excel_warning_control_and_sheet_structure(self):
        with tempfile.TemporaryDirectory() as folder:
            out = Path(folder) / "bom.xlsx"
            core.build_excel(self.rows, self.spools, [("drawing.pdf", 1, "REVIEW")], out, "TEST", ["drawing.pdf"])
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb.sheetnames, ["BOM", "Spool detail", "Spools", "Check", "Warnings"])
            self.assertEqual(wb["Spool detail"]["K2"].value, 500)
            self.assertIn("$M5", wb["BOM"]["C5"].value)
            self.assertEqual(wb["Check"]["C9"].value, 1)
            self.assertIn("C9=0", wb["Check"]["C8"].value)
            self.assertIn("COUNTIFS", wb["Check"]["H2"].value)
            wb.close()

    def test_atomic_save_preserves_original_on_failure(self):
        with tempfile.TemporaryDirectory() as folder:
            out = Path(folder) / "existing.xlsx"
            out.write_bytes(b"original")
            wb = openpyxl.Workbook()
            with patch("safe_io.os.replace", side_effect=PermissionError("locked")):
                with self.assertRaises(PermissionError):
                    save_workbook(wb, out)
            self.assertEqual(out.read_bytes(), b"original")
            self.assertEqual(list(Path(folder).iterdir()), [out])
            with self.assertRaises(ValueError):
                save_workbook(wb, Path(folder) / "drawing.pdf")
            wb.close()

    def test_register_extra_diameters_visible(self):
        rows = [pipe(self.sp, 500, dn='4"'), pipe(self.sp, 200, dn='2"', no=2),
                pipe(self.sp, 100, dn='1"', no=3)]
        row = reg.build_rows(rows, self.spools)[0]
        self.assertEqual(len(row), len(reg.HEADERS))
        self.assertEqual(row[reg.COL["Pipe length,\n mm"]], 500)
        self.assertEqual(row[reg.COL["Pipe length 2,\n mm"]], 200)
        self.assertIn('1": 100', row[reg.COL["REMARKS"]])

    def test_register_update_preserves_production_and_numbering(self):
        with tempfile.TemporaryDirectory() as folder:
            src = Path(folder) / "original.xlsx"
            out = Path(folder) / "new.xlsx"
            original = reg.build_rows(self.rows, self.spools)
            original[0][reg.COL["N"]] = 20
            original[0][reg.COL["Fabrication Group"]] = "A"
            reg.write_excel(src, original)
            another = "P-FWD-SW100-6"
            updated = reg.build_rows([pipe(self.sp, 600), pipe(another)], {self.sp: meta(), another: meta(page=2)})
            self.assertEqual(reg.write_excel(out, updated, source_register=src), {"updated": 1, "added": 1})
            wb = openpyxl.load_workbook(out)
            ws = wb.active
            self.assertEqual(ws.cell(2, reg.COL["Fabrication Group"] + 1).value, "A")
            self.assertEqual(ws.cell(2, reg.COL["N"] + 1).value, 20)
            self.assertEqual(ws.cell(3, reg.COL["N"] + 1).value, 21)
            self.assertEqual(ws.cell(2, reg.COL["Pipe length,\n mm"] + 1).value, 600)
            wb.close()

    def test_register_rejects_wrong_headers(self):
        with tempfile.TemporaryDirectory() as folder:
            src = Path(folder) / "wrong.xlsx"
            out = Path(folder) / "out.xlsx"
            wb = openpyxl.Workbook()
            wb.active["A1"] = "wrong"
            wb.save(src)
            wb.close()
            with self.assertRaises(ValueError):
                reg.write_excel(out, reg.build_rows(self.rows, self.spools), source_register=src)
            self.assertFalse(out.exists())


if __name__ == "__main__":
    unittest.main()

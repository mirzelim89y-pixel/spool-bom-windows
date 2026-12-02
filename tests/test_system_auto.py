import tempfile
import unittest
from pathlib import Path
import openpyxl
from system_auto import ga_dimensions, tagged_rows, schedule_rows, frame_range, frame_pitch, estimate_pages, export_auto, schedule_candidates, merged_label_line

class AutoTests(unittest.TestCase):
    def test_ga(self):
        self.assertEqual(ga_dimensions("GENERAL DATA\n120.5 m\nLength OA\n110 m\nLength between PP\n20 m\nBreadth\n8 m\nDepth"),
                         {"LOA":120.5,"LBP":110,"Breadth":20,"Depth":8})
        self.assertEqual(frame_pitch("Frame spacing: 700 mm",[],0,None)[0],.7)

    def test_aligned_bilingual_ga(self):
        text = ("Other label 160.50 m/m Length OA\n"
                "Other label 150.00 u/m Length between PP\n"
                "Other label 18.50 m/m Breadth\n"
                "Other label 8.50 u/m Depth\n")
        self.assertEqual(ga_dimensions(text),{"LOA":160.5,"LBP":150,"Breadth":18.5,"Depth":8.5})
        self.assertIsNone(frame_pitch("Frame spacing 600 mm\nFrame spacing 700 mm",[],0,None)[0])

    def test_faint_rotated_schedule_ocr(self):
        text = ("Copper pipe\nsize and thickness as below\n| 12x1,5\n"
                "Steel seamless pipe API 5L Grade B\n"
                "Dimension and thickness ANSI-B36.10\n| 60,3x3,91\n| 60,3x5,54\n")
        self.assertEqual(schedule_candidates(text),[((12,1.5),"Copper"),((60.3,3.91),"API 5L Grade B"),((60.3,5.54),"API 5L Grade B")])
        self.assertEqual(tagged_rows("FW001-60,3x3, 91"),[("FW001",(60.3,3.91))])
        self.assertEqual(schedule_candidates("Valve 60x3\nValve 80x4"),[])

    def test_label_reread_preserves_context(self):
        text = merged_label_line("Deck 30 fr. AB021-73x9,16", "AB021-73x5,16")
        self.assertIn("30 fr.",text)
        self.assertEqual(tagged_rows(text),[("AB021",(73,5.16))])
        self.assertEqual(merged_label_line("AB021-73x9,16","CD021-73x5,16"),"AB021-73x9,16")
        self.assertEqual(merged_label_line("AB021-73x9,16",""),"AB021-73x9,16")
        self.assertEqual(tagged_rows(merged_label_line("AB021-73x9,16 AB022-73x9,16",
                             "AB021-73x5,16AB022-73x5,16")),
                         [("AB021",(73,5.16)),("AB022",(73,5.16))])
        self.assertEqual(merged_label_line("AB021-73x9,16 AB022-73x9,16","AB021-73x5,16"),
                         "AB021-73x9,16 AB022-73x9,16")

    def test_labels(self):
        self.assertEqual(tagged_rows("FW001-60,3x3,91\nFW002-60.3x5.54"),
                         [("FW001",(60.3,3.91)),("FW002",(60.3,5.54))])
        self.assertEqual(schedule_rows("Copper pipe\n10x1.5\nSteel seamless pipe API 5L Grade B\n60.3x3.91"),
                         [((10,1.5),"Copper"),((60.3,3.91),"API 5L Grade B")])
        self.assertEqual(frame_range("34 fr.\n100 fr.\n180 fr."),(34,180))

    def test_scenario_and_missing(self):
        schedule=[(8,(60.3,3.91),"Steel"),(8,(60.3,5.54),"Steel"),(8,(10,1.5),"Copper")]
        diagram=[(3,"Port side\n20 fr.\n60 fr.\n100 fr.\nFW001-60.3x3.91\nFW002-60.3x3.91\nFW003-60.3x5.54")]
        rows,details,conflicts=estimate_pages({"Breadth":20},.7,"explicit",schedule,diagram)
        by={(r["od"],r["wall"]):r for r in rows}
        self.assertIsNone(by[10,1.5]["estimate"])
        # Same OD, different wall thickness is kept separate. Largest tuple with
        # >=2 tags gets a separate axial scenario, not double-counted as local.
        self.assertEqual(by[60.3,3.91]["estimate"],56)
        self.assertEqual(by[60.3,5.54]["estimate"],10)
        self.assertEqual(by[60.3,5.54]["low"],5)
        self.assertEqual(by[60.3,5.54]["high"],20)

    def test_conflict_not_counted(self):
        rows,_,conflicts=estimate_pages({"Breadth":20},None,"",[],
                [(1,"FW001-60.3x3.91\nFW001-60.3x5.54")])
        self.assertEqual(conflicts,["FW001"])
        self.assertTrue(all(r["estimate"] is None for r in rows))

    def test_export(self):
        rows,detail,conflicts=estimate_pages({"Breadth":20},None,"",[(1,(10,1.5),"Copper")],
                                            [(2,"FW001-10x1.5")])
        with tempfile.TemporaryDirectory() as folder:
            p=Path(folder)/"output.xlsx"
            export_auto(p,dict(rows=rows,detail=detail,warnings=["test"],dimensions={"Breadth":20},
                              pitch=None,pitch_note="",ga="ga.pdf",pid="pid.pdf"))
            wb=openpyxl.load_workbook(p)
            self.assertEqual(wb["Auto scenario"]["G4"].value,10)
            self.assertIn("Sources and assumptions",wb.sheetnames)
            wb.close()

if __name__=="__main__":
    unittest.main()

"""Checks against the numbers Biotite_Fe_calculator.xls itself produced.

Run from the repository folder:   python -m unittest discover tests
"""
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import biotite_calc as bc  # noqa: E402

M = {m.key: m for m in bc.METHODS}
ORDER = ["Si", "Ti", "Al", "Fe3", "Fe2", "Mn", "Mg", "Ca", "Na", "K"]

# Made-up biotite compositions (not real analyses). EXPECTED values come from
# typing these into the original Biotite_Fe_calculator.xls (rows 11-21 and,
# for the A-site box, rows 193-203) and letting it recalculate.
SHEET_INPUT = {"SiO2": 36.50, "TiO2": 3.20, "Al2O3": 15.80, "FeO": 19.40, "MnO": 0.25,
               "MgO": 11.20, "CaO": 0.05, "Na2O": 0.20, "K2O": 9.40, "H2O": 3.95}

# "Atom Units" columns, in ORDER
EXPECTED = {
    "ferrous": [2.76661792719045, 0.182474929383222, 1.41145863871911, 0.0, 1.22977705417439, 0.0160502702993947, 1.26556668036477, 0.00406069520205489, 0.0293920979487416, 0.908951159518],
    "ferric": [2.62015404866972, 0.172814764303108, 1.33673646455597, 1.1646730456664, 0.0, 0.0152005740633326, 1.19856798035957, 0.00384572328166851, 0.0278360895743559, 0.860831572458099],
    "si3": [3.0, 0.197867867033445, 1.53052428184669, 0.0, 1.33351668340766, 0.0174042141579997, 1.37232539548745, 0.00440324104258797, 0.0318715110531252, 0.98562705451821],
    "al6": [3.80679085685884, 0.251080529029693, 1.94212861411147, 0.0, 1.692139705955, 0.0220847344424955, 1.74138525605893, 0.00558740591382315, 0.0404427256237708, 1.25069201980421],
    "mg6": [2.41557613674693, 0.159321632611668, 1.23236597731353, 1.07373702613115, 0.0, 0.0140137347996324, 1.10498549239709, 0.00354545466227339, 0.0256626871806651, 0.793619064208784],
    "mg7": [2.81817215953809, 0.185875238046947, 1.43776030686578, 0.0, 1.25269319715301, 0.0163493572662378, 1.28914974112994, 0.00413636377265229, 0.0299398017107759, 0.925888908243582],
}

# The A-site box is fed separately (the spreadsheet didn't link it to the input).
# This composition gives a partial, uncapped Fe3+ there.
ASITE_INPUT = {"SiO2": 37.60, "TiO2": 1.60, "Al2O3": 17.90, "FeO": 15.10, "MnO": 0.10,
               "MgO": 12.80, "CaO": 0.02, "Na2O": 0.20, "K2O": 10.40, "H2O": 4.05}
ASITE_EXPECTED = [2.74919758837736, 0.0880106028129378, 1.54250253768867, 0.372604536587101, 0.550739162471773, 0.00619304347894795, 1.39520738472769, 0.00156683105467885, 0.0283525662089502, 0.970080602736371]


class MatchesSpreadsheet(unittest.TestCase):
    def check(self, inp, key, expected):
        res = bc.calculate(inp, M[key])
        for c, exp in zip(ORDER, expected):
            self.assertAlmostEqual(res.apfu[c], exp, places=10, msg=f"{key} {c}")

    def test_boxes_that_were_correct(self):
        for key, exp in EXPECTED.items():
            with self.subTest(key=key):
                self.check(SHEET_INPUT, key, exp)

    def test_asite_box(self):
        self.check(ASITE_INPUT, "asite", ASITE_EXPECTED)

    def test_si4_box_fixed(self):
        # The spreadsheet's Si=4 box was broken; check it is the Si=3 result scaled by 4/3
        # before the Fe3+ step, and that Si comes out at 4.
        r3 = bc.calculate(SHEET_INPUT, M["si3"])
        r4 = bc.calculate(SHEET_INPUT, M["si4"])
        self.assertAlmostEqual(r4.apfu["Si"], 4.0)
        for c in ["Ti", "Al", "Mn", "K"]:
            self.assertAlmostEqual(r4.apfu[c], r3.apfu[c] * 4 / 3)
        self.assertEqual(r4.apfu["Fe3"], 0.0)

    def test_fe3_branches(self):
        self.assertIn("capped", bc.calculate(SHEET_INPUT, M["mg6"]).note)
        self.assertEqual(bc.calculate(ASITE_INPUT, M["asite"]).note, "")

    def test_charge_balance_when_fe3_not_limited(self):
        wt = dict(ASITE_INPUT)
        for m in bc.METHODS:
            r = bc.calculate(wt, m)
            if not r.note:
                self.assertAlmostEqual(r.oxygens, bc.OXYGENS, places=9, msg=m.key)


def write_fake_jeol(path):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    for line in ["path", "Lab", "Instrument", "Project", "Nominal Beam:  1"]:
        ws.append([line])
    ws.append(["  SAMPLE", "    LINE", "Na2O WT%", "Al2O3 WT%", "SiO2 WT%", " MgO WT%",
               " K2O WT%", " CaO WT%", " MnO WT%", "TiO2 WT%", " FeO WT%", "Cr2O3 WT%",
               " H2O WT%", "   TOTAL"])
    ws.append(["Un   14  ROCK-A_ROI-1", 1, 0.20, 15.80, 36.50, 11.20, 9.40, 0.05, -0.003, 3.20,
               19.40, -0.004, 3.95, 99.7])
    ws.append(["Un   14  ROCK-A_ROI-1", 2, 0.20, 17.90, 37.60, 12.80, 10.40, 0.02, 0.10, 1.60,
               15.10, 0.0, 4.05, 99.8])
    ws.append(["Un   16  ROCK-A_ROI-2", 3, 0.10, 15.00, 33.00, 10.00, 8.00, 0.02, 0.10, 1.50,
               17.00, 0.0, 3.50, 88.2])
    ws.append(["St   23  Anorthite", 4, 0, 36, 43, 0, 0, 20, 0, 0, 0.5, 0, 0, 99.5])
    wb.save(path)


class EndToEnd(unittest.TestCase):
    def test_workbook(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            src = Path(d) / "export.xlsx"
            write_fake_jeol(src)
            out, summary, msgs = bc.process(src)
            self.assertTrue(out.exists())
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb.sheetnames[:2], ["Summary", "Input data"])
            for m in bc.METHODS:
                self.assertIn(m.title[:31], wb.sheetnames)
            self.assertIn("3 analyses in 2 groups (1 flagged)", summary)
            self.assertTrue(any("not 'Un'" in s for s in msgs))
            inp = wb["Input data"]
            mno_col = 6 + bc.INPUT_OXIDES.index("MnO")
            self.assertEqual(inp.cell(row=6, column=mno_col).value, 0)  # negative -> 0


def _sheet(ws, rows):
    for line in ["path", "Lab", "Instrument", "Project", "Nominal Beam:  1"]:
        ws.append([line])
    ws.append(["  SAMPLE", "    LINE", "SiO2 WT%", "TiO2 WT%", "Al2O3 WT%", " FeO WT%", " MnO WT%",
               " MgO WT%", " CaO WT%", "Na2O WT%", " K2O WT%", " H2O WT%"])
    for r in rows:
        ws.append(r)


class SheetChoice(unittest.TestCase):
    def make(self, d):
        import openpyxl
        wb = openpyxl.Workbook()
        _sheet(wb.active, [["Un   1  RAW_A", 1, 36.5, 3.2, 15.8, 19.4, 0.25, 11.2, 0.05, 0.2, 9.4, 3.95]])
        wb.active.title = "Sheet2"
        _sheet(wb.create_sheet("working"),
               [[f"Un   7  ROCK-B_BSE1_bt{i}", None, 37.6, 1.6, 17.9, 15.1, 0.1, 12.8, 0.02, 0.2, 10.4, 4.05]
                for i in (1, 2, 3)])
        path = Path(d) / "two_sheets.xlsx"
        wb.save(path)
        return path

    def test_working_sheet_preferred(self):
        with tempfile.TemporaryDirectory() as d:
            analyses, msgs = bc.read_jeol_export(self.make(d))
            self.assertEqual({a.un for a in analyses}, {7})
            self.assertIn("'working'", msgs[0])

    def test_sheet_option(self):
        with tempfile.TemporaryDirectory() as d:
            analyses, _ = bc.read_jeol_export(self.make(d), "Sheet2")
            self.assertEqual({a.un for a in analyses}, {1})
            with self.assertRaises(SystemExit):
                bc.read_jeol_export(self.make(d), "nope")

    def test_group_label(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            out, _, _ = bc.process(self.make(d))
            ws = openpyxl.load_workbook(out)["Summary"]
            self.assertEqual(ws["B5"].value, "ROCK-B_BSE1  (3 point names)")


if __name__ == "__main__":
    unittest.main()

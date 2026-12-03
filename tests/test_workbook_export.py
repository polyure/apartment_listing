from datetime import date
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import zipfile
from xml.etree import ElementTree as ET

import openpyxl

from workbook_export import create_workbook, number, SHEETS


class WorkbookTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(dir=Path.cwd())
        self.addCleanup(self.temp.cleanup)
        self.output = Path(self.temp.name) / "report.xlsx"
        self.record = dict(
            url="https://asunnot.oikotie.fi/example", rooms=2,
            roomConfiguration="2h + k", price="1 250,50 €/kk",
            published="2026-11-25T10:30:00+02:00", size=65,
            address="Mannerheimintie 1", district="Keskusta", city="Helsinki",
            buildYear=1930, latitude=60.1689, longitude=24.9319,
        )

    def export(self, records):
        create_workbook(records, self.output, today=date(2026, 12, 3))
        workbook = openpyxl.load_workbook(self.output, data_only=True)
        self.addCleanup(workbook.close)
        return workbook

    def test_layout_data_and_cached_calculations(self):
        w = self.export([self.record])
        self.assertEqual(w.sheetnames, list(SHEETS))
        self.assertNotIn("Kartta", w.sheetnames)
        self.assertNotIn("Lähin raitiovaunupysäkki", w.sheetnames)
        data = w["Data"]
        self.assertEqual(data.max_row, 2)
        self.assertEqual(data.max_column, 344)
        self.assertEqual(data["A1"].value, "URL")
        self.assertEqual(data["AG1"].value, "Lähin raitiovaunupysäkki")
        self.assertEqual(data.freeze_panes, "A2")
        self.assertEqual(data.auto_filter.ref, "A1:MF2")
        self.assertIn("AG1:AH1", data.merged_cells)
        self.assertEqual(data["AG1"].fill.fgColor.rgb, "FF00985F")
        self.assertEqual(data["D2"].font.name, "Arial")
        self.assertEqual(data["D2"].font.sz, 9)
        self.assertEqual(data["A2"].hyperlink.target, self.record["url"])
        self.assertEqual(data["I2"].value, 1250.5)
        self.assertEqual(data["P2"].value, 19)
        self.assertEqual(data["L2"].value, 8)
        self.assertEqual(data["AC2"].value, "Kamppi")
        self.assertAlmostEqual(data["AD2"].value, 0)
        self.assertEqual(data["AE2"].value, "Helsinki")
        self.assertAlmostEqual(data["AF2"].value, 0.622398173, places=6)
        self.assertEqual(data["AG2"].value, "Kamppi (M)")
        self.assertEqual(w["CSV"]["D1"].value, self.record["price"])
        self.assertEqual(w["Osoitteet"]["A2"].value, "Mannerheimintie 1, Helsinki")
        self.assertEqual(len(w.chartsheets), 2)
        with zipfile.ZipFile(self.output) as z:
            charts = [n for n in z.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")]
            self.assertEqual(len(charts), 2)
            for path in charts:
                xml = z.read(path).decode()
                self.assertNotIn("3042", xml)
                self.assertIn("$2", xml)
            self.assertFalse(any(n.startswith("xl/media/") for n in z.namelist()))
            ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            for path in z.namelist():
                if path.startswith("xl/worksheets/sheet") and path.endswith(".xml"):
                    for f in ET.fromstring(z.read(path)).findall(".//s:f", ns):
                        self.assertNotEqual(f.get("t"), "array")
                        self.assertNotIn("INDIRECT", f.text)

    def test_deciles_include_highest_rent_and_ties(self):
        records = [dict(self.record, price=p, size=50) for p in (500, 500, 1000, 1500)]
        data = self.export(records)["Data"]
        self.assertEqual([data.cell(i, 17).value for i in range(2, 6)], [1, 1, 7, 10])
        self.assertEqual(data["AA5"].value, self.record["latitude"])
        self.assertIn(data["R5"].value, (None, ""))

    def test_missing_values_do_not_create_false_zero_locations(self):
        data = self.export([dict(self.record, price=None, size=0, published="invalid",
                                 latitude=None, longitude=200)])["Data"]
        for cell in ("I2", "J2", "L2", "N2", "O2", "P2", "Q2", "AC2", "AD2", "AI2"):
            self.assertIn(data[cell].value, (None, ""), cell)

    def test_empty_workbook_has_headers_and_charts(self):
        w = self.export([])
        self.assertEqual(w["Data"].max_row, 1)
        self.assertEqual(w["Data"]["A1"].value, "URL")
        self.assertEqual(w["CSV"]["A1"].value, None)
        self.assertEqual(w.sheetnames, list(SHEETS))

    def test_input_text_is_not_interpreted_as_formula(self):
        w = self.export([dict(self.record, roomConfiguration='=HYPERLINK("bad")')])
        self.assertEqual(w["Data"]["C2"].data_type, "s")
        self.assertEqual(w["CSV"]["C1"].data_type, "s")

    def test_dataframe_integration_does_not_call_network_on_import(self):
        with patch("requests.get", side_effect=AssertionError("Unexpected network call")):
            import asunnot
        import pandas as pd
        with patch("asunnot.create_workbook", wraps=lambda rows: create_workbook(rows, self.output)):
            result = asunnot.create_excel_workbook(pd.DataFrame([self.record]))
        self.assertEqual(result, self.output)
        self.assertTrue(result.exists())

    def test_price_parsing(self):
        self.assertEqual(number("1\u00a0250,50 €/kk"), 1250.5)
        self.assertEqual(number(1250.5), 1250.5)
        self.assertIsNone(number(float("nan")))
        self.assertIsNone(number("Sopimuksen mukaan"))


if __name__ == "__main__":
    unittest.main()

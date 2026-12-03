from __future__ import annotations

import datetime as dt
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

from hw09cio.cli import solve_spreadsheet
from hw09cio.ods_handler import NS, create_minimal_ods_bytes

RU_MONTHS = [
    "января",
    "февраля",
    "марта",
    "апреля",
    "мая",
    "июня",
    "июля",
    "августа",
    "сентября",
    "октября",
    "ноября",
    "декабря",
]
WINDS = ["СЗ", "С", "СВ", "В", "ЮВ", "Ю", "ЮЗ", "З"]


def make_365_rows(as_date_objects: bool = False) -> list[list[object]]:
    rows: list[list[object]] = [
        ["Дата", "Температура", "Осадки", "Давление", "Ветер", "Скорость ветра"]
    ]
    start = dt.date(2022, 1, 1)
    for i in range(365):
        d = start + dt.timedelta(days=i)
        date_cell: object = d if as_date_objects else f"{d.day} {RU_MONTHS[d.month - 1]}"
        temp = round(-10.0 + (i % 35) * 0.9, 1)
        precip = round((i % 15) * 0.7, 1)
        pressure = 745 + (i % 20)
        wind = WINDS[i % len(WINDS)]
        speed = round(1.5 + (i % 8) * 0.5, 1)
        rows.append([date_cell, temp, precip, pressure, wind, speed])
    return rows


class TestTask14Solver(unittest.TestCase):
    def _expected(self, rows: list[list[object]]) -> tuple[float, float, dict[str, int]]:
        autumn_precips = []
        north_temps = []
        counts = {"В": 0, "СВ": 0, "ЮВ": 0}
        start = dt.date(2022, 1, 1)
        for i, row in enumerate(rows[1:]):
            d = start + dt.timedelta(days=i)
            if d.month in (9, 10, 11):
                autumn_precips.append(float(row[2]))
            if row[4] == "С":
                north_temps.append(float(row[1]))
            if row[4] in counts:
                counts[row[4]] += 1
        return (
            sum(autumn_precips) / len(autumn_precips),
            sum(north_temps) / len(north_temps),
            counts,
        )

    def test_ods_roundtrip_with_string_dates(self) -> None:
        rows = make_365_rows(as_date_objects=False)
        exp_precip, exp_temp, exp_counts = self._expected(rows)

        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_ods = tmp_dir / "weather.ods"
            in_ods.write_bytes(create_minimal_ods_bytes("Лист1", rows))

            out_ods, result = solve_spreadsheet(in_ods)
            self.assertEqual(out_ods.suffix, ".ods")
            self.assertAlmostEqual(result.avg_autumn_precip, exp_precip, places=6)
            self.assertAlmostEqual(result.avg_north_temp, exp_temp, places=6)
            self.assertEqual(result.wind_counts, exp_counts)
            self.assertTrue(result.autumn_is_contiguous)
            self.assertEqual(result.last_data_row, 366)

            with zipfile.ZipFile(out_ods, "r") as zf:
                infos = zf.infolist()
                self.assertEqual(infos[0].filename, "mimetype")
                self.assertEqual(infos[0].compress_type, zipfile.ZIP_STORED)
                self.assertIn("Object 1/content.xml", zf.namelist())
                self.assertIn("Object 1/styles.xml", zf.namelist())
                self.assertIn("Object 1/meta.xml", zf.namelist())

                content = ET.fromstring(zf.read("content.xml"))
                manifest = ET.fromstring(zf.read("META-INF/manifest.xml"))
                chart_xml = ET.fromstring(zf.read("Object 1/content.xml"))

                # Verify chart object embedded in content.xml
                frames = content.findall(f".//{{{NS['draw']}}}frame")
                self.assertEqual(len(frames), 1)
                obj = frames[0].find(f"{{{NS['draw']}}}object")
                self.assertIsNotNone(obj)
                self.assertEqual(obj.get(f"{{{NS['xlink']}}}href"), "./Object 1")

                # Verify pie chart properties
                chart_el = chart_xml.find(f".//{{{NS['chart']}}}chart")
                self.assertIsNotNone(chart_el)
                self.assertEqual(chart_el.get(f"{{{NS['chart']}}}class"), "chart:circle")

                # Verify manifest entries
                mpaths = {
                    el.get(f"{{{NS['manifest']}}}full-path")
                    for el in manifest.findall(f"{{{NS['manifest']}}}file-entry")
                }
                self.assertIn("Object 1/", mpaths)
                self.assertIn("Object 1/content.xml", mpaths)

                # Verify formulas, xmlns:of, and cached values in content.xml
                xml_text = zf.read("content.xml").decode("utf-8")
                self.assertIn('xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"', xml_text)
                h2_cell = content.findall(f".//{{{NS['table']}}}table-row")[1].findall(
                    f"{{{NS['table']}}}table-cell"
                )
                # Parse formulas directly from ElementTree attributes (auto-unescaped)
                formulas = {
                    el.get(f"{{{NS['table']}}}formula")
                    for el in content.iter(f"{{{NS['table']}}}table-cell")
                    if el.get(f"{{{NS['table']}}}formula")
                }
                self.assertIn("of:=AVERAGE([.C245:.C335])", formulas)
                self.assertIn('of:=AVERAGEIF([.E2:.E366];"С";[.B2:.B366])', formulas)
                self.assertIn("of:=COUNTIF([.$E$2:.$E$366];[.J2])", formulas)
                self.assertIn("of:=COUNTIF([.$E$2:.$E$366];[.J3])", formulas)
                self.assertIn("of:=COUNTIF([.$E$2:.$E$366];[.J4])", formulas)
                self.assertTrue(len(h2_cell) >= 8)

    def test_xlsx_roundtrip_and_ods_export(self) -> None:
        rows = make_365_rows(as_date_objects=True)
        exp_precip, exp_temp, exp_counts = self._expected(rows)

        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_xlsx = tmp_dir / "weather.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Погода"
            for r in rows:
                ws.append(r)
            wb.save(in_xlsx)
            wb.close()

            # 1) Solve as .xlsx
            out_xlsx, result = solve_spreadsheet(in_xlsx)
            self.assertEqual(out_xlsx.suffix, ".xlsx")
            self.assertAlmostEqual(result.avg_autumn_precip, exp_precip, places=6)
            self.assertAlmostEqual(result.avg_north_temp, exp_temp, places=6)
            self.assertEqual(result.wind_counts, exp_counts)

            wb_f = load_workbook(out_xlsx, data_only=False)
            ws_f = wb_f.active
            self.assertEqual(ws_f["H2"].value, "=AVERAGE(C245:C335)")
            self.assertEqual(ws_f["H3"].value, '=AVERAGEIF(E2:E366,"С",B2:B366)')
            self.assertEqual(ws_f["H2"].number_format, "0.00")
            self.assertEqual(ws_f["J2"].value, "В")
            self.assertEqual(ws_f["J3"].value, "СВ")
            self.assertEqual(ws_f["J4"].value, "ЮВ")
            self.assertEqual(len(ws_f._charts), 1)
            anchor = ws_f._charts[0].anchor
            # 0-based col=6 -> G, row=5 -> row 6 (G6)
            self.assertEqual(anchor._from.col, 6)
            self.assertEqual(anchor._from.row, 5)
            wb_f.close()

            # Verify cached values were injected cleanly
            wb_v = load_workbook(out_xlsx, data_only=True)
            ws_v = wb_v.active
            self.assertAlmostEqual(ws_v["H2"].value, exp_precip, places=6)
            self.assertAlmostEqual(ws_v["H3"].value, exp_temp, places=6)
            self.assertEqual(ws_v["K2"].value, exp_counts["В"])
            self.assertEqual(ws_v["K3"].value, exp_counts["СВ"])
            self.assertEqual(ws_v["K4"].value, exp_counts["ЮВ"])
            wb_v.close()

            # 2) Solve .xlsx -> native .ods for LibreOffice Calc
            out_ods, result2 = solve_spreadsheet(in_xlsx, out_format="ods")
            self.assertEqual(out_ods.suffix, ".ods")
            self.assertAlmostEqual(result2.avg_autumn_precip, exp_precip, places=6)
            with zipfile.ZipFile(out_ods, "r") as zf:
                self.assertIn("Object 1/content.xml", zf.namelist())


if __name__ == "__main__":
    unittest.main()

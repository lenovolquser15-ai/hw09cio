from __future__ import annotations

import io
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.chart import PieChart, Reference
from openpyxl.chart.label import DataLabelList

from .core import PIE_WINDS, Task14Result, compute_task14

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def read_xlsx_rows(path: Path) -> tuple[str, list[list[Any]]]:
    """Read first worksheet of an .xlsx file as (sheet_name, rows)."""
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        sheet_name = ws.title
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    return sheet_name, rows


def _inject_cached_values(xlsx_path: Path, cached_values: dict[str, float]) -> None:
    """Inject <v> cached values into formula cells so LibreOffice Calc and Excel render immediately."""
    if not cached_values:
        return

    raw = xlsx_path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    # First worksheet is almost always xl/worksheets/sheet1.xml; fall back to first sheet*.xml
    target_sheet = "xl/worksheets/sheet1.xml"
    if target_sheet not in files:
        candidates = sorted(
            n for n in files if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
        )
        if not candidates:
            return
        target_sheet = candidates[0]

    ET.register_namespace("", _MAIN_NS)
    ET.register_namespace(
        "r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    )
    root = ET.fromstring(files[target_sheet])

    c_tag = f"{{{_MAIN_NS}}}c"
    f_tag = f"{{{_MAIN_NS}}}f"
    v_tag = f"{{{_MAIN_NS}}}v"

    for cell in root.iter(c_tag):
        ref = cell.get("r")
        if ref not in cached_values:
            continue
        if cell.find(f_tag) is None:
            continue
        if cell.get("t") in ("str", "inlineStr"):
            cell.attrib.pop("t", None)
        v_el = cell.find(v_tag)
        if v_el is None:
            v_el = ET.SubElement(cell, v_tag)
        v_el.text = repr(float(cached_values[ref]))

    files[target_sheet] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)
    xlsx_path.write_bytes(out_buf.getvalue())


def solve_xlsx(input_path: Path, output_path: Path) -> Task14Result:
    """Solve Task 14 on an .xlsx file (compatible with LibreOffice Calc and MS Excel)."""
    _sheet_name, rows = read_xlsx_rows(input_path)
    result = compute_task14(rows)

    wb = load_workbook(input_path)
    ws = wb.active

    cached_values: dict[str, float] = {}

    # 1) H2: average precipitation in autumn months
    if result.autumn_is_contiguous:
        start_r = result.autumn_rows[0]
        end_r = result.autumn_rows[-1]
        ws["H2"] = f"=AVERAGE(C{start_r}:C{end_r})"
        cached_values["H2"] = result.avg_autumn_precip
    else:
        ws["H2"] = result.avg_autumn_precip
    ws["H2"].number_format = "0.00"

    # 2) H3: average temperature when wind == 'С'
    if result.wind_values_clean:
        ws["H3"] = f'=AVERAGEIF(E2:E{result.last_data_row},"С",B2:B{result.last_data_row})'
        cached_values["H3"] = result.avg_north_temp
    else:
        ws["H3"] = result.avg_north_temp
    ws["H3"].number_format = "0.00"

    # 3) Helper table J1:K4 for Pie Chart ('В', 'СВ', 'ЮВ')
    ws["J1"] = "Ветер"
    ws["K1"] = "Количество дней"
    for offset, wind in enumerate(PIE_WINDS):
        r_idx = 2 + offset
        ws[f"J{r_idx}"] = wind
        if result.wind_values_clean:
            ws[f"K{r_idx}"] = f"=COUNTIF($E$2:$E${result.last_data_row},J{r_idx})"
            cached_values[f"K{r_idx}"] = float(result.wind_counts[wind])
        else:
            ws[f"K{r_idx}"] = result.wind_counts[wind]

    # 4) Pie Chart anchored at G6 with legend and data value labels
    chart = PieChart()
    chart.title = "Количество дней по направлению ветра"
    chart.varyColors = True
    chart.legend.position = "r"

    data_ref = Reference(ws, min_col=11, min_row=1, max_row=4)
    cats_ref = Reference(ws, min_col=10, min_row=2, max_row=4)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.dataLabels.showCatName = False
    chart.dataLabels.showSerName = False
    chart.dataLabels.showPercent = False
    chart.dataLabels.showLegendKey = False

    chart.width = 13.5
    chart.height = 8.5
    ws.add_chart(chart, "G6")

    wb.calculation.fullCalcOnLoad = True

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()

    _inject_cached_values(output_path, cached_values)
    return result

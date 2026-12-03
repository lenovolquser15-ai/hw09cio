from __future__ import annotations

import copy
import datetime as dt
import io
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Sequence

from .core import PIE_WINDS, Task14Result, compute_task14, format_ru_number

NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "dc": "http://purl.org/dc/elements/1.1/",
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "number": "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "chart": "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
    "dr3d": "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0",
    "math": "http://www.w3.org/1998/Math/MathML",
    "form": "urn:oasis:names:tc:opendocument:xmlns:form:1.0",
    "script": "urn:oasis:names:tc:opendocument:xmlns:script:1.0",
    "of": "urn:oasis:names:tc:opendocument:xmlns:of:1.2",
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
    "calcext": "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
}

for _prefix, _uri in NS.items():
    ET.register_namespace(_prefix, _uri)


def _q(prefix: str, local: str) -> str:
    return f"{{{NS[prefix]}}}{local}"


def _quote_sheet_name(name: str) -> str:
    """Quote sheet name for ODF cell-range-address if it contains spaces or special chars."""
    if re.fullmatch(r"[\w]+", name, flags=re.UNICODE):
        return name
    escaped = name.replace("'", "''")
    return f"'{escaped}'"


def _extract_cell_value(cell: ET.Element) -> Any:
    vtype = cell.get(_q("office", "value-type"))
    if vtype == "date":
        dval = cell.get(_q("office", "date-value"))
        if dval:
            try:
                return dt.date.fromisoformat(dval[:10])
            except ValueError:
                pass
    if vtype in ("float", "currency", "percentage"):
        fval = cell.get(_q("office", "value"))
        if fval is not None:
            try:
                return float(fval)
            except ValueError:
                pass
    texts = ["".join(p.itertext()) for p in cell.findall(_q("text", "p"))]
    joined = "\n".join(texts).strip()
    return joined if joined else None


def read_ods_rows(path: Path) -> tuple[str, list[list[Any]]]:
    """Read first sheet of an .ods file as (sheet_name, list_of_rows)."""
    with zipfile.ZipFile(path, "r") as zf:
        content_bytes = zf.read("content.xml")

    root = ET.fromstring(content_bytes)
    spreadsheet = root.find(f".//{_q('office', 'spreadsheet')}")
    if spreadsheet is None:
        raise ValueError("В файле .ods не найден элемент office:spreadsheet.")
    table = spreadsheet.find(_q("table", "table"))
    if table is None:
        raise ValueError("В файле .ods не найден ни один лист.")

    sheet_name = table.get(_q("table", "name")) or "Лист1"
    rows: list[list[Any]] = []

    for row_el in table.findall(_q("table", "table-row")):
        row_rep = int(row_el.get(_q("table", "number-rows-repeated"), "1"))
        row_vals: list[Any] = []
        has_any = False

        for child in row_el:
            if child.tag not in (_q("table", "table-cell"), _q("table", "covered-table-cell")):
                continue
            col_rep = int(child.get(_q("table", "number-columns-repeated"), "1"))
            val = _extract_cell_value(child) if child.tag == _q("table", "table-cell") else None
            if val is not None:
                has_any = True
            # Avoid blowing up memory on trailing empty repeated columns
            if val is None and col_rep > 64:
                continue
            take = min(col_rep, 64)
            if len(row_vals) < 16:
                row_vals.extend([val] * min(take, 16 - len(row_vals)))

        if not has_any:
            # Skip huge trailing empty blocks (e.g. 1048576)
            if row_rep > 100:
                continue
            for _ in range(row_rep):
                rows.append([])
        else:
            for _ in range(min(row_rep, 1000)):
                rows.append(list(row_vals))

    # Strip trailing empty rows
    while rows and not any(v is not None for v in rows[-1]):
        rows.pop()

    return sheet_name, rows


def _ensure_2dec_style(root: ET.Element) -> str:
    """Ensure a 2-decimal-place cell style exists in office:automatic-styles."""
    auto_styles = root.find(_q("office", "automatic-styles"))
    if auto_styles is None:
        auto_styles = ET.Element(_q("office", "automatic-styles"))
        # Insert before office:body
        body = root.find(_q("office", "body"))
        idx = list(root).index(body) if body is not None else len(root)
        root.insert(idx, auto_styles)

    num_style_name = "N_HW09_2DEC"
    cell_style_name = "CE_HW09_2DEC"

    existing_names = {el.get(_q("style", "name")) for el in auto_styles}
    if num_style_name not in existing_names:
        ns_el = ET.SubElement(
            auto_styles,
            _q("number", "number-style"),
            {_q("style", "name"): num_style_name},
        )
        ET.SubElement(
            ns_el,
            _q("number", "number"),
            {
                _q("number", "decimal-places"): "2",
                _q("number", "min-decimal-places"): "2",
                _q("number", "min-integer-digits"): "1",
            },
        )
    if cell_style_name not in existing_names:
        ET.SubElement(
            auto_styles,
            _q("style", "style"),
            {
                _q("style", "name"): cell_style_name,
                _q("style", "family"): "table-cell",
                _q("style", "data-style-name"): num_style_name,
            },
        )
    return cell_style_name


def _get_or_create_row(table: ET.Element, target_row: int) -> ET.Element:
    """Return the <table:table-row> at 1-based target_row, splitting repeated rows cleanly."""
    rep_attr = _q("table", "number-rows-repeated")
    row_tag = _q("table", "table-row")

    cur_row = 1
    children = list(table)
    for idx, child in enumerate(children):
        if child.tag != row_tag:
            continue
        rep = int(child.get(rep_attr, "1"))
        end_row = cur_row + rep - 1
        if cur_row <= target_row <= end_row:
            if rep == 1:
                return child
            before = target_row - cur_row
            after = end_row - target_row
            template = copy.deepcopy(child)
            template.attrib.pop(rep_attr, None)

            insert_pos = idx
            table.remove(child)

            if before > 0:
                b_el = copy.deepcopy(template)
                if before > 1:
                    b_el.set(rep_attr, str(before))
                table.insert(insert_pos, b_el)
                insert_pos += 1

            target_el = copy.deepcopy(template)
            table.insert(insert_pos, target_el)
            insert_pos += 1

            if after > 0:
                a_el = copy.deepcopy(template)
                if after > 1:
                    a_el.set(rep_attr, str(after))
                table.insert(insert_pos, a_el)

            return target_el
        cur_row = end_row + 1

    # Append missing empty rows
    missing = target_row - cur_row
    if missing > 0:
        filler = ET.SubElement(table, row_tag)
        if missing > 1:
            filler.set(rep_attr, str(missing))
    return ET.SubElement(table, row_tag)


def _get_or_create_cell(row_el: ET.Element, target_col: int) -> ET.Element:
    """Return the <table:table-cell> at 1-based target_col, splitting repeated cells cleanly."""
    rep_attr = _q("table", "number-columns-repeated")
    cell_tag = _q("table", "table-cell")
    covered_tag = _q("table", "covered-table-cell")

    cur_col = 1
    children = list(row_el)
    for idx, child in enumerate(children):
        if child.tag not in (cell_tag, covered_tag):
            continue
        rep = int(child.get(rep_attr, "1"))
        end_col = cur_col + rep - 1
        if cur_col <= target_col <= end_col:
            if rep == 1:
                return child
            before = target_col - cur_col
            after = end_col - target_col
            template = copy.deepcopy(child)
            template.attrib.pop(rep_attr, None)

            insert_pos = idx
            row_el.remove(child)

            if before > 0:
                b_el = copy.deepcopy(template)
                if before > 1:
                    b_el.set(rep_attr, str(before))
                row_el.insert(insert_pos, b_el)
                insert_pos += 1

            target_el = copy.deepcopy(template)
            row_el.insert(insert_pos, target_el)
            insert_pos += 1

            if after > 0:
                a_el = copy.deepcopy(template)
                if after > 1:
                    a_el.set(rep_attr, str(after))
                row_el.insert(insert_pos, a_el)

            return target_el
        cur_col = end_col + 1

    missing = target_col - cur_col
    if missing > 0:
        filler = ET.SubElement(row_el, cell_tag)
        if missing > 1:
            filler.set(rep_attr, str(missing))
    return ET.SubElement(row_el, cell_tag)


def _clear_cell_content(cell: ET.Element) -> None:
    """Clear value/formula attributes and text paragraphs from a cell."""
    for attr in (
        _q("office", "value-type"),
        _q("office", "value"),
        _q("office", "date-value"),
        _q("office", "string-value"),
        _q("calcext", "value-type"),
        _q("table", "formula"),
    ):
        cell.attrib.pop(attr, None)
    for p in list(cell.findall(_q("text", "p"))):
        cell.remove(p)


def _set_cell_string(cell: ET.Element, text: str) -> None:
    _clear_cell_content(cell)
    cell.set(_q("office", "value-type"), "string")
    cell.set(_q("calcext", "value-type"), "string")
    p = ET.SubElement(cell, _q("text", "p"))
    p.text = text


def _set_cell_float(
    cell: ET.Element,
    value: float,
    display_text: str,
    formula: str | None = None,
    style_name: str | None = None,
) -> None:
    _clear_cell_content(cell)
    if style_name:
        cell.set(_q("table", "style-name"), style_name)
    if formula:
        cell.set(_q("table", "formula"), formula)
    cell.set(_q("office", "value-type"), "float")
    cell.set(_q("calcext", "value-type"), "float")
    cell.set(_q("office", "value"), repr(float(value)))
    p = ET.SubElement(cell, _q("text", "p"))
    p.text = display_text


def _build_chart_content_xml(sheet_name: str, wind_counts: dict[str, int]) -> bytes:
    """Build valid ODF 1.2 Pie Chart (chart:circle) content.xml for LibreOffice Calc."""
    sref = _quote_sheet_name(sheet_name)
    range_all = f"{sref}.J2:{sref}.K4"
    range_cats = f"{sref}.J2:{sref}.J4"
    range_vals = f"{sref}.K2:{sref}.K4"
    label_cell = f"{sref}.K1"

    local_rows = []
    for wind in PIE_WINDS:
        cnt = wind_counts[wind]
        local_rows.append(
            f'          <table:table-row>\n'
            f'            <table:table-cell office:value-type="string"><text:p>{wind}</text:p></table:table-cell>\n'
            f'            <table:table-cell office:value-type="float" office:value="{cnt}"><text:p>{cnt}</text:p></table:table-cell>\n'
            f'          </table:table-row>'
        )
    local_rows_xml = "\n".join(local_rows)

    xml_str = f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
    xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
    xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
    xmlns:xlink="http://www.w3.org/1999/xlink"
    xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
    xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0"
    xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"
    office:version="1.2">
  <office:automatic-styles>
    <style:style style:name="ch1" style:family="chart">
      <style:graphic-properties draw:stroke="solid" svg:stroke-color="#b3b3b3" draw:fill="solid" draw:fill-color="#ffffff"/>
    </style:style>
    <style:style style:name="ch2" style:family="chart">
      <style:graphic-properties draw:stroke="none" draw:fill="none"/>
      <style:text-properties fo:font-size="13pt" fo:font-weight="bold"/>
    </style:style>
    <style:style style:name="ch3" style:family="chart">
      <style:graphic-properties draw:stroke="none" draw:fill="none"/>
      <style:text-properties fo:font-size="10pt"/>
    </style:style>
    <style:style style:name="ch4" style:family="chart">
      <style:chart-properties chart:include-hidden-cells="false" chart:auto-position="true" chart:auto-size="true" chart:treat-empty-cells="leave-gap" chart:right-angled-axes="true"/>
      <style:graphic-properties draw:stroke="none" draw:fill="none"/>
    </style:style>
    <style:style style:name="ch5" style:family="chart">
      <style:chart-properties chart:data-label-number="value" chart:pie-offset="0"/>
      <style:graphic-properties draw:stroke="solid" svg:stroke-color="#ffffff"/>
      <style:text-properties fo:font-size="10pt" fo:font-weight="bold"/>
    </style:style>
    <style:style style:name="ch6" style:family="chart">
      <style:graphic-properties draw:fill="solid" draw:fill-color="#004586" draw:stroke="solid" svg:stroke-color="#ffffff"/>
    </style:style>
    <style:style style:name="ch7" style:family="chart">
      <style:graphic-properties draw:fill="solid" draw:fill-color="#ff420e" draw:stroke="solid" svg:stroke-color="#ffffff"/>
    </style:style>
    <style:style style:name="ch8" style:family="chart">
      <style:graphic-properties draw:fill="solid" draw:fill-color="#ffd320" draw:stroke="solid" svg:stroke-color="#ffffff"/>
    </style:style>
    <style:style style:name="ch9" style:family="chart">
      <style:chart-properties chart:display-label="true"/>
    </style:style>
  </office:automatic-styles>
  <office:body>
    <office:chart>
      <chart:chart svg:width="13cm" svg:height="8.5cm" xlink:href=".." xlink:type="simple" chart:class="chart:circle" chart:style-name="ch1">
        <chart:title chart:style-name="ch2" svg:x="1.5cm" svg:y="0.3cm">
          <text:p>Количество дней по направлению ветра</text:p>
        </chart:title>
        <chart:legend chart:legend-position="end" style:legend-expansion="high" chart:style-name="ch3"/>
        <chart:plot-area chart:style-name="ch4" table:cell-range-address="{range_all}" chart:data-source-has-labels="row">
          <chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="ch9">
            <chart:categories table:cell-range-address="{range_cats}"/>
          </chart:axis>
          <chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="ch9"/>
          <chart:series chart:style-name="ch5" chart:values-cell-range-address="{range_vals}" chart:label-cell-address="{label_cell}" chart:class="chart:circle">
            <chart:data-point chart:style-name="ch6"/>
            <chart:data-point chart:style-name="ch7"/>
            <chart:data-point chart:style-name="ch8"/>
          </chart:series>
        </chart:plot-area>
        <table:table table:name="local-table">
          <table:table-header-columns>
            <table:table-column/>
          </table:table-header-columns>
          <table:table-columns>
            <table:table-column/>
          </table:table-columns>
          <table:table-header-rows>
            <table:table-row>
              <table:table-cell/>
              <table:table-cell office:value-type="string"><text:p>Количество дней</text:p></table:table-cell>
            </table:table-row>
          </table:table-header-rows>
          <table:table-rows>
{local_rows_xml}
          </table:table-rows>
        </table:table>
      </chart:chart>
    </office:chart>
  </office:body>
</office:document-content>
"""
    return xml_str.encode("utf-8")


def _build_chart_styles_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<office:document-styles'
        ' xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"'
        ' office:version="1.2">\n'
        '  <office:styles/>\n'
        '</office:document-styles>\n'
    ).encode("utf-8")


def _build_chart_meta_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<office:document-meta'
        ' xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"'
        ' xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"'
        ' office:version="1.2">\n'
        '  <office:meta>\n'
        '    <meta:generator>hw09cio</meta:generator>\n'
        '  </office:meta>\n'
        '</office:document-meta>\n'
    ).encode("utf-8")


def _pick_next_object_name(existing_names: Sequence[str]) -> str:
    used = set()
    for name in existing_names:
        m = re.match(r"^Object (\d+)/", name)
        if m:
            used.add(int(m.group(1)))
    idx = 1
    while idx in used:
        idx += 1
    return f"Object {idx}"


def _update_manifest(manifest_bytes: bytes, obj_name: str) -> bytes:
    root = ET.fromstring(manifest_bytes)
    full_path_attr = _q("manifest", "full-path")
    media_type_attr = _q("manifest", "media-type")
    version_attr = _q("manifest", "version")

    entries = [
        (f"{obj_name}/", "application/vnd.oasis.opendocument.chart", "1.2"),
        (f"{obj_name}/content.xml", "text/xml", None),
        (f"{obj_name}/styles.xml", "text/xml", None),
        (f"{obj_name}/meta.xml", "text/xml", None),
    ]
    existing_paths = {el.get(full_path_attr) for el in root.findall(_q("manifest", "file-entry"))}
    for path, mtype, ver in entries:
        if path in existing_paths:
            continue
        attrs = {full_path_attr: path, media_type_attr: mtype}
        if ver:
            attrs[version_attr] = ver
        ET.SubElement(root, _q("manifest", "file-entry"), attrs)

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def create_minimal_ods_bytes(sheet_name: str, rows: Sequence[Sequence[Any]]) -> bytes:
    """Create a clean, minimal valid ODF 1.2 .ods archive in memory from raw rows."""
    root = ET.Element(
        _q("office", "document-content"),
        {_q("office", "version"): "1.2"},
    )
    ET.SubElement(root, _q("office", "automatic-styles"))
    body = ET.SubElement(root, _q("office", "body"))
    ss = ET.SubElement(body, _q("office", "spreadsheet"))
    table = ET.SubElement(ss, _q("table", "table"), {_q("table", "name"): sheet_name})

    max_cols = max((len(r) for r in rows), default=6)
    col = ET.SubElement(table, _q("table", "table-column"))
    if max_cols > 1:
        col.set(_q("table", "number-columns-repeated"), str(max_cols))

    for row in rows:
        row_el = ET.SubElement(table, _q("table", "table-row"))
        for val in row:
            cell = ET.SubElement(row_el, _q("table", "table-cell"))
            if val is None or val == "":
                continue
            if isinstance(val, (dt.datetime, dt.date)):
                iso = val.date().isoformat() if isinstance(val, dt.datetime) else val.isoformat()
                cell.set(_q("office", "value-type"), "date")
                cell.set(_q("office", "date-value"), iso)
                p = ET.SubElement(cell, _q("text", "p"))
                p.text = val.strftime("%d.%m.%Y")
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                cell.set(_q("office", "value-type"), "float")
                cell.set(_q("office", "value"), repr(float(val)))
                p = ET.SubElement(cell, _q("text", "p"))
                p.text = str(val).replace(".", ",")
            else:
                cell.set(_q("office", "value-type"), "string")
                p = ET.SubElement(cell, _q("text", "p"))
                p.text = str(val)

    content_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<office:document-styles'
        ' xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"'
        ' office:version="1.2">\n'
        '  <office:styles/>\n'
        '</office:document-styles>\n'
    ).encode("utf-8")
    meta_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<office:document-meta'
        ' xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"'
        ' xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"'
        ' office:version="1.2">\n'
        '  <office:meta><meta:generator>hw09cio</meta:generator></office:meta>\n'
        '</office:document-meta>\n'
    ).encode("utf-8")
    manifest_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<manifest:manifest'
        ' xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"'
        ' manifest:version="1.2">\n'
        '  <manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>\n'
        '  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>\n'
        '  <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>\n'
        '  <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>\n'
        '</manifest:manifest>\n'
    ).encode("utf-8")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr(
            "mimetype",
            "application/vnd.oasis.opendocument.spreadsheet",
            compress_type=zipfile.ZIP_STORED,
        )
        zf.writestr("content.xml", content_xml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("styles.xml", styles_xml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("meta.xml", meta_xml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("META-INF/manifest.xml", manifest_xml, compress_type=zipfile.ZIP_DEFLATED)
    return buf.getvalue()


def _apply_solution_to_ods_bytes(ods_bytes: bytes, result: Task14Result) -> bytes:
    """Inject Task 14 answers, formulas, helper table, and ODF Pie Chart into .ods bytes."""
    with zipfile.ZipFile(io.BytesIO(ods_bytes), "r") as zin:
        names = zin.namelist()
        files = {name: zin.read(name) for name in names}

    content_root = ET.fromstring(files["content.xml"])
    spreadsheet = content_root.find(f".//{_q('office', 'spreadsheet')}")
    if spreadsheet is None:
        raise ValueError("Не удалось найти office:spreadsheet в content.xml.")
    table = spreadsheet.find(_q("table", "table"))
    if table is None:
        raise ValueError("Не удалось найти лист в content.xml.")

    sheet_name = table.get(_q("table", "name")) or "Лист1"
    sref = _quote_sheet_name(sheet_name)
    style_2dec = _ensure_2dec_style(content_root)

    # 1) H2: average precipitation in autumn months (September, October, November)
    h2_formula = None
    if result.autumn_is_contiguous:
        start_r = result.autumn_rows[0]
        end_r = result.autumn_rows[-1]
        h2_formula = f"of:=AVERAGE([.C{start_r}:.C{end_r}])"
    row2 = _get_or_create_row(table, 2)
    h2_cell = _get_or_create_cell(row2, 8)
    _set_cell_float(
        h2_cell,
        result.avg_autumn_precip,
        format_ru_number(result.avg_autumn_precip, 2),
        formula=h2_formula,
        style_name=style_2dec,
    )

    # 2) H3: average temperature on days with North ('С') wind
    h3_formula = (
        f'of:=AVERAGEIF([.E2:.E{result.last_data_row}];"С";[.B2:.B{result.last_data_row}])'
        if result.wind_values_clean
        else None
    )
    row3 = _get_or_create_row(table, 3)
    h3_cell = _get_or_create_cell(row3, 8)
    _set_cell_float(
        h3_cell,
        result.avg_north_temp,
        format_ru_number(result.avg_north_temp, 2),
        formula=h3_formula,
        style_name=style_2dec,
    )

    # 3) Helper table J1:K4 for Pie Chart ('В', 'СВ', 'ЮВ')
    row1 = _get_or_create_row(table, 1)
    _set_cell_string(_get_or_create_cell(row1, 10), "Ветер")
    _set_cell_string(_get_or_create_cell(row1, 11), "Количество дней")

    for offset, wind in enumerate(PIE_WINDS):
        r_idx = 2 + offset
        r_el = _get_or_create_row(table, r_idx)
        _set_cell_string(_get_or_create_cell(r_el, 10), wind)
        cnt = result.wind_counts[wind]
        cnt_formula = (
            f"of:=COUNTIF([.$E$2:.$E${result.last_data_row}];[.J{r_idx}])"
            if result.wind_values_clean
            else None
        )
        _set_cell_float(
            _get_or_create_cell(r_el, 11),
            float(cnt),
            str(cnt),
            formula=cnt_formula,
        )

    # 4) Embedded Pie Chart anchored at G6 (row 6, col 7)
    obj_name = _pick_next_object_name(names)
    row6 = _get_or_create_row(table, 6)
    g6_cell = _get_or_create_cell(row6, 7)

    # Remove any previous chart frame we might have added to G6
    for old_frame in list(g6_cell.findall(_q("draw", "frame"))):
        if old_frame.get(_q("draw", "name")) == "Диаграмма ветров":
            g6_cell.remove(old_frame)

    frame = ET.SubElement(
        g6_cell,
        _q("draw", "frame"),
        {
            _q("draw", "z-index"): "0",
            _q("draw", "name"): "Диаграмма ветров",
            _q("svg", "width"): "13cm",
            _q("svg", "height"): "8.5cm",
            _q("svg", "x"): "0cm",
            _q("svg", "y"): "0cm",
        },
    )
    ET.SubElement(
        frame,
        _q("draw", "object"),
        {
            _q("xlink", "href"): f"./{obj_name}",
            _q("xlink", "type"): "simple",
            _q("xlink", "show"): "embed",
            _q("xlink", "actuate"): "onLoad",
            _q("draw", "notify-on-update-of-ranges"): f"{sref}.J2:{sref}.K4",
        },
    )

    content_bytes = ET.tostring(content_root, encoding="utf-8", xml_declaration=True)
    if b'xmlns:of=' not in content_bytes[:1024]:
        content_bytes = content_bytes.replace(
            b"<office:document-content ",
            b'<office:document-content xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" ',
            1,
        )
    files["content.xml"] = content_bytes
    files[f"{obj_name}/content.xml"] = _build_chart_content_xml(sheet_name, result.wind_counts)
    files[f"{obj_name}/styles.xml"] = _build_chart_styles_xml()
    files[f"{obj_name}/meta.xml"] = _build_chart_meta_xml()
    files["META-INF/manifest.xml"] = _update_manifest(files["META-INF/manifest.xml"], obj_name)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w") as zout:
        # ODF requires 'mimetype' uncompressed as the VERY FIRST ZIP entry
        mimetype_bytes = files.get("mimetype", b"application/vnd.oasis.opendocument.spreadsheet")
        zout.writestr("mimetype", mimetype_bytes, compress_type=zipfile.ZIP_STORED)
        for name, data in files.items():
            if name == "mimetype":
                continue
            zout.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)

    return out_buf.getvalue()


def solve_ods(input_path: Path, output_path: Path) -> Task14Result:
    """Solve Task 14 on an .ods file and write native LibreOffice Calc .ods output."""
    _sheet_name, rows = read_ods_rows(input_path)
    result = compute_task14(rows)
    solved_bytes = _apply_solution_to_ods_bytes(input_path.read_bytes(), result)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(solved_bytes)
    return result


def write_rows_as_solved_ods(
    sheet_name: str,
    rows: Sequence[Sequence[Any]],
    output_path: Path,
) -> Task14Result:
    """Create a solved native LibreOffice Calc .ods file from raw rows (used for .xls/.xlsx -> .ods)."""
    result = compute_task14(rows)
    base_ods = create_minimal_ods_bytes(sheet_name, rows)
    solved_bytes = _apply_solution_to_ods_bytes(base_ods, result)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(solved_bytes)
    return result

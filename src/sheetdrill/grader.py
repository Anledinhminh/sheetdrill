"""
Automated MO-210 Excel 365 Grading Engine & HTML Score Report Generator.
Combines openpyxl (formula + evaluated cached values) with direct .xlsx XML inspection
for Sparklines, Charts, Chart Sheets, Alt Text, Threaded Comments, and AutoFilter XML.
"""

from __future__ import annotations

import datetime
import html
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.utils import column_index_from_string, range_boundaries

from sheetdrill.catalog import DOMAINS


def _norm_str(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def _norm_ref(ref: str) -> str:
    return ref.replace("$", "").replace("'", "").strip().upper()


def _to_float(val: Any) -> Optional[float]:
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).replace(",", "").strip())
    except Exception:
        return None


def _read_xml_from_zip(zf: zipfile.ZipFile, member: str) -> Optional[ET.Element]:
    try:
        data = zf.read(member)
        return ET.fromstring(data)
    except Exception:
        return None


def _get_sheet_xml_map(zf: zipfile.ZipFile) -> Dict[str, str]:
    """Map worksheet/chartsheet names -> target path inside xlsx zip (e.g. 'xl/worksheets/sheet1.xml')."""
    mapping: Dict[str, str] = {}
    wb_root = _read_xml_from_zip(zf, "xl/workbook.xml")
    rels_root = _read_xml_from_zip(zf, "xl/_rels/workbook.xml.rels")
    if wb_root is None or rels_root is None:
        return mapping

    rel_map: Dict[str, str] = {}
    for rel in rels_root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        if rid and target:
            clean = target.lstrip("/")
            if not clean.startswith("xl/"):
                clean = "xl/" + clean
            rel_map[rid] = clean

    for elem in wb_root.iter():
        if elem.tag.endswith("}sheet") or elem.tag == "sheet":
            name = elem.attrib.get("name")
            rid = None
            for k, v in elem.attrib.items():
                if k.endswith("}id") or k == "id":
                    rid = v
                    break
            if name and rid and rid in rel_map:
                mapping[name] = rel_map[rid]
    return mapping


def _get_rels_for_part(zf: zipfile.ZipFile, part_path: str) -> Dict[str, str]:
    """Return rId -> resolved zip member path for a given part."""
    p = Path(part_path)
    rels_path = f"{p.parent.as_posix()}/_rels/{p.name}.rels"
    root = _read_xml_from_zip(zf, rels_path)
    out: Dict[str, str] = {}
    if root is None:
        return out
    for rel in root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        if not rid or not target:
            continue
        if target.startswith("/"):
            out[rid] = target.lstrip("/")
            continue
        # Resolve relative paths like ../charts/chart1.xml
        base_parts = p.parent.as_posix().split("/")
        for seg in target.split("/"):
            if seg == "..":
                if base_parts:
                    base_parts.pop()
            elif seg and seg != ".":
                base_parts.append(seg)
        out[rid] = "/".join(base_parts)
    return out


_THEME_COLOR_ORDER = (
    "lt1",
    "dk1",
    "lt2",
    "dk2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)


def _expand_sqref(sqref: str) -> set[str]:
    """Expand an Excel sqref string (single or space-separated ranges) into uppercase cell coordinates."""
    cells: set[str] = set()
    if not sqref:
        return cells
    for part in str(sqref).split():
        token = part.split("!")[-1].replace("$", "").replace("'", "").strip().upper()
        if not token:
            continue
        try:
            min_c, min_r, max_c, max_r = range_boundaries(token)
        except Exception:
            continue
        if min_c is None or min_r is None or max_c is None or max_r is None:
            continue
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                cells.add(f"{openpyxl.utils.get_column_letter(c)}{r}")
    return cells


def _resolve_theme_rgb(zf: zipfile.ZipFile, theme_idx: int) -> Optional[str]:
    """Resolve an OpenXML CT_Color theme index (0..11) to a 6-digit hex RGB string via xl/theme/theme1.xml."""
    if theme_idx < 0 or theme_idx >= len(_THEME_COLOR_ORDER):
        return None
    theme_root = _read_xml_from_zip(zf, "xl/theme/theme1.xml")
    if theme_root is None:
        return None
    slot_name = _THEME_COLOR_ORDER[theme_idx]
    for elem in theme_root.iter():
        if elem.tag.split("}")[-1] != "clrScheme":
            continue
        for child in elem:
            if child.tag.split("}")[-1] == slot_name:
                for sub in child:
                    stag = sub.tag.split("}")[-1]
                    if stag == "srgbClr" and sub.attrib.get("val"):
                        return sub.attrib["val"][-6:].upper()
                    if stag == "sysClr" and sub.attrib.get("lastClr"):
                        return sub.attrib["lastClr"][-6:].upper()
        break
    return None


def _is_blue_hex(hex6: str) -> bool:
    """Return True if a 6-char hex RGB color belongs to the Blue color family."""
    if not hex6 or len(hex6) < 6:
        return False
    hex6 = hex6[-6:]
    r, g, b = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
    return b >= 80 and b > r + 15 and b >= g - 10


def _extract_formula_str(raw: Any) -> Optional[str]:
    """Extract formula string from either a plain str or openpyxl ArrayFormula/DataTableFormula."""
    if isinstance(raw, str):
        return raw if raw.startswith("=") else None
    text = getattr(raw, "text", None)
    if isinstance(text, str) and text.strip():
        return text if text.startswith("=") else f"={text}"
    return None


def _get_defined_name_from_xml(
    zf: zipfile.ZipFile,
    wb_sheetnames: List[str],
    sheet_name: str,
    defined_name: str,
) -> Optional[str]:
    """Read a sheet-scoped or workbook-scoped definedName (e.g. _xlnm.Print_Area) directly from xl/workbook.xml."""
    wb_root = _read_xml_from_zip(zf, "xl/workbook.xml")
    if wb_root is None:
        return None
    try:
        sheet_idx = str(wb_sheetnames.index(sheet_name))
    except ValueError:
        sheet_idx = None

    fallback = None
    for elem in wb_root.iter():
        if elem.tag.split("}")[-1] != "definedName":
            continue
        if elem.attrib.get("name", "").lower() != defined_name.lower():
            continue
        local_id = elem.attrib.get("localSheetId")
        text = (elem.text or "").strip()
        if not text:
            continue
        if sheet_idx is not None and local_id == sheet_idx:
            return text
        if local_id is None and sheet_name.lower() in text.lower():
            fallback = text
    return fallback


def _extract_charts_for_sheet(zf: zipfile.ZipFile, sheet_xml_path: str) -> List[Dict[str, Any]]:
    """Inspect drawing XML + chart XML linked from a worksheet or chartsheet."""
    charts: List[Dict[str, Any]] = []
    sheet_rels = _get_rels_for_part(zf, sheet_xml_path)
    drawing_paths = [t for t in sheet_rels.values() if "/drawings/" in t or t.startswith("xl/drawings/")]
    seen_charts: set[str] = set()

    # Check if chartsheet XML itself carries a cNvPr descr/title
    sheet_alt = ""
    s_root = _read_xml_from_zip(zf, sheet_xml_path)
    if s_root is not None:
        for el in s_root.iter():
            if el.tag.split("}")[-1] == "cNvPr":
                cand = (el.attrib.get("descr") or el.attrib.get("title") or "").strip()
                if cand:
                    sheet_alt = cand
                    break

    for d_path in drawing_paths:
        d_root = _read_xml_from_zip(zf, d_path)
        if d_root is None:
            continue
        d_rels = _get_rels_for_part(zf, d_path)

        for elem in d_root.iter():
            if elem.tag.split("}")[-1] != "graphicFrame":
                continue
            alt_text = sheet_alt
            chart_rid = None
            for sub in elem.iter():
                stag = sub.tag.split("}")[-1]
                if stag == "cNvPr":
                    cand = (sub.attrib.get("descr") or sub.attrib.get("title") or "").strip()
                    if cand:
                        alt_text = cand
                if stag == "chart":
                    for k, v in sub.attrib.items():
                        if k.endswith("}id") or k == "id":
                            chart_rid = v
                            break
            if not chart_rid or chart_rid not in d_rels:
                continue

            c_path = d_rels[chart_rid]
            c_root = _read_xml_from_zip(zf, c_path)
            if c_root is None:
                continue
            seen_charts.add(c_path)
            extra_styles: List[int] = []
            for st_target in _get_rels_for_part(zf, c_path).values():
                if "style" in Path(st_target).name.lower():
                    st_root = _read_xml_from_zip(zf, st_target)
                    if st_root is not None and st_root.attrib.get("id", "").isdigit():
                        extra_styles.append(int(st_root.attrib["id"]))
            charts.append(_parse_chart_xml(c_root, alt_text, extra_styles))

    # Fallback: direct chartsheet -> xl/charts/chart*.xml relationship
    for target in sheet_rels.values():
        if ("/charts/" in target or target.startswith("xl/charts/")) and target not in seen_charts:
            c_root = _read_xml_from_zip(zf, target)
            if c_root is not None:
                seen_charts.add(target)
                extra_styles = []
                for st_target in _get_rels_for_part(zf, target).values():
                    if "style" in Path(st_target).name.lower():
                        st_root = _read_xml_from_zip(zf, st_target)
                        if st_root is not None and st_root.attrib.get("id", "").isdigit():
                            extra_styles.append(int(st_root.attrib["id"]))
                charts.append(_parse_chart_xml(c_root, sheet_alt, extra_styles))
    return charts


def _parse_chart_xml(
    c_root: ET.Element,
    alt_text: str,
    extra_styles: Optional[List[int]] = None,
) -> Dict[str, Any]:
    chart_type = "unknown"
    title_parts: List[str] = []
    axis_titles: List[str] = []
    legend_pos: Optional[str] = None
    has_data_labels = False
    show_percent = False
    grouping: Optional[str] = None
    is_3d = False
    series_count = 0
    series_refs: List[str] = []
    cat_refs: List[str] = []
    val_refs: List[str] = []
    chart_styles: List[int] = list(extra_styles or [])

    def _collect_title_text(title_el: ET.Element) -> str:
        parts: List[str] = []
        for t in title_el.iter():
            ttag = t.tag.split("}")[-1]
            if ttag in ("t", "v") and t.text:
                parts.append(t.text)
        return "".join(parts).strip()

    # Extract ONLY the top-level chart title (<c:chart>/<c:title>), never axis titles
    for chart_el in c_root.iter():
        if chart_el.tag.split("}")[-1] == "chart":
            for child in chart_el:
                if child.tag.split("}")[-1] == "title":
                    txt = _collect_title_text(child)
                    if txt:
                        title_parts.append(txt)
            break

    for elem in c_root.iter():
        tag = elem.tag.split("}")[-1]
        if tag == "style" and elem.attrib.get("val", "").isdigit():
            chart_styles.append(int(elem.attrib["val"]))
        elif tag in ("barChart", "bar3DChart"):
            if tag == "bar3DChart":
                is_3d = True
            bar_dir = "col"
            for child in elem:
                ctag = child.tag.split("}")[-1]
                if ctag == "barDir":
                    bar_dir = child.attrib.get("val", "col")
                elif ctag == "grouping":
                    grouping = child.attrib.get("val")
            chart_type = "col" if bar_dir == "col" else "bar"
        elif tag in ("lineChart", "line3DChart"):
            if tag == "line3DChart":
                is_3d = True
            chart_type = "line"
            for child in elem:
                if child.tag.split("}")[-1] == "grouping":
                    grouping = child.attrib.get("val")
        elif tag in ("pieChart", "pie3DChart", "doughnutChart"):
            if tag == "pie3DChart":
                is_3d = True
            chart_type = "pie"
        elif tag == "scatterChart":
            chart_type = "scatter"
        elif tag in ("areaChart", "area3DChart"):
            if tag == "area3DChart":
                is_3d = True
            chart_type = "area"
            for child in elem:
                if child.tag.split("}")[-1] == "grouping":
                    grouping = child.attrib.get("val")
        elif tag in ("catAx", "valAx", "dateAx", "serAx"):
            for child in elem:
                if child.tag.split("}")[-1] == "title":
                    atxt = _collect_title_text(child)
                    if atxt:
                        axis_titles.append(atxt)
        elif tag == "ser":
            series_count += 1
            for child in elem:
                ctag = child.tag.split("}")[-1]
                if ctag == "cat":
                    for sub in child.iter():
                        if sub.tag.split("}")[-1] == "f" and sub.text:
                            cat_refs.append(sub.text)
                elif ctag == "val":
                    for sub in child.iter():
                        if sub.tag.split("}")[-1] == "f" and sub.text:
                            val_refs.append(sub.text)
        elif tag == "legend":
            legend_pos = "r"  # default
            for child in elem:
                if child.tag.split("}")[-1] == "legendPos":
                    legend_pos = child.attrib.get("val", "r")
        elif tag == "dLbls":
            deleted = False
            show_flags = []
            for child in elem:
                ctag = child.tag.split("}")[-1]
                if ctag == "delete" and child.attrib.get("val", "1") == "1":
                    deleted = True
                if ctag in ("showVal", "showPercent", "showCatName", "showSerName"):
                    if child.attrib.get("val", "1") == "1":
                        show_flags.append(ctag)
            if show_flags and not deleted:
                has_data_labels = True
                if "showPercent" in show_flags:
                    show_percent = True
        elif tag == "f" and elem.text:
            series_refs.append(elem.text)

    return {
        "chart_type": chart_type,
        "title": " ".join(title_parts).strip(),
        "axis_titles": axis_titles,
        "legend_pos": legend_pos,
        "data_labels": has_data_labels,
        "show_percent": show_percent,
        "grouping": grouping,
        "is_3d": is_3d,
        "series_count": series_count,
        "alt_text": alt_text,
        "series_refs": series_refs,
        "cat_refs": cat_refs,
        "val_refs": val_refs,
        "chart_styles": chart_styles,
    }


def _match_chart_spec(charts: List[Dict[str, Any]], spec: dict) -> Tuple[bool, str]:
    if not charts:
        return False, "No chart found on the target worksheet."

    reasons = []
    for ch in charts:
        ok = True
        err = []
        if "chart_type" in spec and ch["chart_type"] != spec["chart_type"]:
            ok = False
            err.append(f"chart type is '{ch['chart_type']}', expected '{spec['chart_type']}'")
        if "grouping" in spec and (ch["grouping"] or "").lower() != spec["grouping"].lower():
            ok = False
            err.append(f"chart grouping is '{ch['grouping']}', expected '{spec['grouping']}'")
        if "is_3d" in spec and ch["is_3d"] != bool(spec["is_3d"]):
            ok = False
            err.append(f"chart 3-D is {ch['is_3d']}, expected {spec['is_3d']}")
        if "title" in spec:
            if _norm_str(ch["title"]).lower() != _norm_str(spec["title"]).lower():
                ok = False
                err.append(f"title is '{ch['title']}', expected '{spec['title']}'")
        if "axis_title_contains" in spec:
            joined_axes = [_norm_str(t).lower() for t in ch["axis_titles"]]
            for expected_ax in spec["axis_title_contains"]:
                needle_ax = _norm_str(expected_ax).lower()
                if not any(needle_ax in ax for ax in joined_axes):
                    ok = False
                    err.append(f"axis title '{expected_ax}' not found (found: {ch['axis_titles']})")
        if spec.get("data_labels") and not ch["data_labels"]:
            ok = False
            err.append("Data Labels are not enabled")
        if spec.get("show_percent") and not ch["show_percent"]:
            ok = False
            err.append("Percentage Data Labels are not enabled")
        if "legend_pos" in spec and ch["legend_pos"] != spec["legend_pos"]:
            ok = False
            err.append(f"legend position is '{ch['legend_pos']}', expected '{spec['legend_pos']}'")
        if spec.get("legend_absent") and ch["legend_pos"] is not None:
            ok = False
            err.append(f"legend is still visible (position '{ch['legend_pos']}'), expected removed")
        if "alt_text" in spec:
            if _norm_str(spec["alt_text"]).lower() not in _norm_str(ch["alt_text"]).lower():
                ok = False
                err.append(f"Alt Text is '{ch['alt_text']}', expected '{spec['alt_text']}'")
        if "min_series" in spec and ch["series_count"] < spec["min_series"]:
            ok = False
            err.append(f"chart has {ch['series_count']} series, expected at least {spec['min_series']}")
        if "exact_series" in spec and ch["series_count"] != spec["exact_series"]:
            ok = False
            err.append(f"chart has {ch['series_count']} series, expected {spec['exact_series']}")
        if "cat_ref_contains" in spec:
            cat_needle = _norm_ref(spec["cat_ref_contains"])
            if not any(cat_needle in _norm_ref(r) for r in ch["cat_refs"]):
                ok = False
                err.append(f"category axis reference does not match '{spec['cat_ref_contains']}' (found: {ch['cat_refs']})")
        if spec.get("chart_style_changed"):
            non_default = [st for st in ch["chart_styles"] if st not in (2, 102, 201)]
            if not non_default:
                ok = False
                err.append(f"chart style is still default ({ch['chart_styles']})")
        if "series_ref_contains" in spec:
            needle = spec["series_ref_contains"].upper()
            col_m = re.fullmatch(r"\$([A-Z]+)\$", needle)
            if col_m:
                col_re = re.compile(rf"(?:^|!|\$){re.escape(col_m.group(1))}\$?\d")
                matched_ref = any(needle in r.upper() or col_re.search(r.upper()) for r in ch["series_refs"])
            else:
                matched_ref = any(needle in r.upper() for r in ch["series_refs"])
            if not matched_ref:
                ok = False
                err.append(f"chart data series does not reference '{needle}'")
        if ok:
            return True, "Matched chart requirements."
        reasons.append("; ".join(err))

    return False, "Chart mismatch: " + " | ".join(reasons)


def _check_single(
    wb_f: openpyxl.Workbook,
    wb_v: openpyxl.Workbook,
    zf: zipfile.ZipFile,
    sheet_xml_map: Dict[str, str],
    spec: dict,
) -> Tuple[bool, str]:
    ctype = spec["type"]

    # ------------------------------------------------------------------
    # 1. Sheet existence / ordering / state / tab color
    # ------------------------------------------------------------------
    if ctype == "sheet_exists":
        s = spec["sheet"]
        if s in wb_f.sheetnames:
            return True, f"Worksheet '{s}' exists."
        return False, f"Worksheet '{s}' was not found."

    if ctype == "sheet_absent":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return True, f"Worksheet '{s}' was removed."
        return False, f"Worksheet '{s}' still exists in the workbook."

    if ctype == "sheet_index":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' was not found."
        idx = wb_f.sheetnames.index(s)
        expected = spec["index"]
        if expected < 0:
            expected = len(wb_f.sheetnames) + expected
        if idx == expected:
            return True, f"Worksheet '{s}' is at position {idx + 1}."
        return False, f"Worksheet '{s}' is at position {idx + 1}, expected position {expected + 1}."

    if ctype == "sheet_state":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' was not found."
        actual = wb_f[s].sheet_state
        expected = spec["state"]
        if expected == "hidden":
            ok = actual in ("hidden", "veryHidden")
        else:
            ok = actual == expected
        return (ok, f"Worksheet '{s}' state is '{actual}'." if ok else f"Worksheet '{s}' is '{actual}', expected '{expected}'.")

    if ctype == "sheet_tab_color":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' was not found."
        tc = wb_f[s].sheet_properties.tabColor
        if tc is None:
            return False, f"Worksheet '{s}' has no tab color set."
        fam = spec.get("color_family", "blue").lower()
        if tc.type == "rgb" and tc.rgb and len(tc.rgb) >= 6:
            hex6 = tc.rgb[-6:]
            if fam == "blue" and _is_blue_hex(hex6):
                return True, f"Tab color is Blue (#{hex6})."
            return False, f"Tab color (#{hex6}) does not appear to be {fam}."
        if tc.type == "theme":
            resolved = _resolve_theme_rgb(zf, int(tc.theme)) if tc.theme is not None else None
            if resolved is not None:
                if fam == "blue" and _is_blue_hex(resolved):
                    return True, f"Tab color is Blue theme index {tc.theme} (#{resolved})."
                return False, f"Tab theme color index {tc.theme} (#{resolved}) does not appear to be {fam}."
            if fam == "blue" and tc.theme in (3, 4, 5, 7, 8, 9):
                return True, f"Tab color is set to Blue theme index {tc.theme}."
            return False, f"Tab theme color index {tc.theme} is not a Blue theme accent."
        return True, "Tab color is set."

    # ------------------------------------------------------------------
    # 2. Data Import
    # ------------------------------------------------------------------
    if ctype == "data_import":
        s = spec["sheet"]
        if s not in wb_v.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_v[s]
        all_text = []
        nonempty_rows = 0
        max_cols = 0
        for row in ws.iter_rows(min_row=1, max_row=40, max_col=15, values_only=True):
            vals = [v for v in row if v is not None and str(v).strip() != ""]
            if vals:
                nonempty_rows += 1
                max_cols = max(max_cols, len(vals))
                all_text.extend(str(v) for v in vals)
        blob = " ".join(all_text).lower()
        if nonempty_rows < spec.get("min_rows", 2) or max_cols < spec.get("min_cols", 2):
            return False, f"Found {nonempty_rows} rows x {max_cols} cols on '{s}', expected imported table data."
        missing = [tok for tok in spec.get("expected_tokens", []) if tok.lower() not in blob]
        if missing:
            return False, f"Imported data missing expected entries: {', '.join(missing)}."
        return True, f"Imported {nonempty_rows} rows cleanly into '{s}'."

    # ------------------------------------------------------------------
    # 3. Named Range
    # ------------------------------------------------------------------
    if ctype == "named_range":
        name = spec["name"]
        dn = wb_f.defined_names.get(name)
        if dn is None:
            # Case-insensitive fallback
            for k, v in wb_f.defined_names.items():
                if k.lower() == name.lower():
                    dn = v
                    break
        if dn is None:
            return False, f"Named range '{name}' was not found."
        attr_text = _norm_ref(dn.attr_text or "")
        exp_sheet = spec["sheet"].upper()
        exp_range = spec["range"].upper()
        if exp_sheet in attr_text and exp_range in attr_text:
            return True, f"Named range '{name}' refers to {dn.attr_text}."
        return False, f"Named range '{name}' refers to '{dn.attr_text}', expected {spec['sheet']}!{spec['range']}."

    # ------------------------------------------------------------------
    # 4. Formulas & Values
    # ------------------------------------------------------------------
    if ctype == "cell_formula":
        s, coord = spec["sheet"], spec["cell"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        raw_obj = wb_f[s][coord].value
        raw = _extract_formula_str(raw_obj)
        val = wb_v[s][coord].value
        if raw is None:
            return False, f"{s}!{coord} does not contain a formula (found: {raw_obj!r})."
        raw_u = raw.upper()
        for req in spec.get("must_contain", []):
            if req.upper() not in raw_u:
                return False, f"Formula in {s}!{coord} ({raw}) must include '{req}'."
        any_reqs = spec.get("must_contain_any", [])
        if any_reqs and not any(r.upper() in raw_u for r in any_reqs):
            return False, f"Formula in {s}!{coord} ({raw}) must use one of {any_reqs}."
        if "expected_value" in spec:
            exp = spec["expected_value"]
            if isinstance(exp, (int, float)):
                got = _to_float(val)
                if got is None or abs(got - float(exp)) > spec.get("tol", 0.05):
                    return False, f"{s}!{coord} evaluated to {val!r}, expected {exp}."
            else:
                if _norm_str(val).lower() != _norm_str(exp).lower():
                    return False, f"{s}!{coord} evaluated to {val!r}, expected {exp!r}."
        return True, f"{s}!{coord} formula ({raw}) evaluated to {val!r}."

    if ctype == "range_formula":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        cells = spec["cells"]
        exp_vals = spec.get("expected_values", [])
        tol = spec.get("tol", 0.05)
        for i, coord in enumerate(cells):
            raw_obj = wb_f[s][coord].value
            raw = _extract_formula_str(raw_obj)
            val = wb_v[s][coord].value
            if raw is None:
                return False, f"{s}!{coord} does not contain a formula (found: {raw_obj!r})."
            raw_u = raw.upper()
            for req in spec.get("must_contain", []):
                if req.upper() not in raw_u:
                    return False, f"Formula in {s}!{coord} ({raw}) is missing '{req}'."
            any_reqs = spec.get("must_contain_any", [])
            if any_reqs and not any(r.upper() in raw_u for r in any_reqs):
                return False, f"Formula in {s}!{coord} ({raw}) must use one of {any_reqs}."
            if i < len(exp_vals):
                exp = exp_vals[i]
                if isinstance(exp, (int, float)):
                    got = _to_float(val)
                    if got is None or abs(got - float(exp)) > tol:
                        return False, f"{s}!{coord} evaluated to {val!r}, expected {exp}."
                else:
                    if _norm_str(val).lower() != _norm_str(exp).lower():
                        return False, f"{s}!{coord} evaluated to {val!r}, expected {exp!r}."
        return True, f"All checked formulas in {s} passed."

    if ctype == "randbetween_check":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        low, high = spec["low"], spec["high"]
        for coord in spec["cells"]:
            raw_obj = wb_f[s][coord].value
            raw = _extract_formula_str(raw_obj)
            val = wb_v[s][coord].value
            if raw is None or "RANDBETWEEN" not in raw.upper():
                return False, f"{s}!{coord} does not use RANDBETWEEN (found: {raw_obj!r})."
            num = _to_float(val)
            if num is None or not (low <= num <= high):
                return False, f"{s}!{coord} evaluated to {val!r}, outside [{low}, {high}]."
        return True, f"RANDBETWEEN({low},{high}) verified."

    if ctype == "cells_exact":
        s = spec["sheet"]
        if s not in wb_v.sheetnames:
            return False, f"Worksheet '{s}' not found."
        for coord, exp in spec["expected"].items():
            val = wb_v[s][coord].value
            if exp is None:
                if val is not None and str(val).strip() != "":
                    return False, f"{s}!{coord} expected blank, found {val!r}."
            elif isinstance(exp, (int, float)):
                got = _to_float(val)
                if got is None or abs(got - float(exp)) > 0.05:
                    return False, f"{s}!{coord} is {val!r}, expected {exp}."
            else:
                if _norm_str(val).lower() != _norm_str(exp).lower():
                    return False, f"{s}!{coord} is {val!r}, expected {exp!r}."
        return True, f"Expected cell values verified on '{s}'."

    if ctype == "values_not_formulas":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        tol = spec.get("tol", 0.05)
        if "expected_values" in spec:
            for coord, exp in zip(spec["cells"], spec["expected_values"]):
                raw = wb_f[s][coord].value
                if isinstance(raw, str) and raw.startswith("="):
                    return False, f"{s}!{coord} contains a formula ({raw}) instead of a pasted static value."
                got = _to_float(raw)
                if got is None or abs(got - float(exp)) > tol:
                    return False, f"{s}!{coord} has value {raw!r}, expected {exp}."
        else:
            low, high = spec["low"], spec["high"]
            for coord in spec["cells"]:
                raw = wb_f[s][coord].value
                if isinstance(raw, str) and raw.startswith("="):
                    return False, f"{s}!{coord} contains a formula ({raw}) instead of a pasted static value."
                got = _to_float(raw)
                if got is None or not (low <= got <= high):
                    return False, f"{s}!{coord} has value {raw!r}, expected integer in [{low}, {high}]."
        return True, f"Static pasted values verified on '{s}'."

    # ------------------------------------------------------------------
    # 5. Tables, Styles, Totals, Sorting, Filtering, Deduplication
    # ------------------------------------------------------------------
    def _find_table(ws_obj, target_name: str):
        found = ws_obj.tables.get(target_name)
        if found is not None:
            return found
        tl = target_name.lower()
        for k in ws_obj.tables.keys():
            if k.lower() == tl:
                return ws_obj.tables.get(k)
        return None

    if ctype == "table":
        s, name = spec["sheet"], spec["name"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        tbl = _find_table(ws, name)
        if tbl is None:
            names = list(ws.tables.keys())
            hint = ""
            if any(k.lower() == name.lower() for k in wb_f.defined_names.keys()):
                hint = (
                    f" Hint: '{name}' was found as a Named Range (Name Box) — "
                    "rename the table in Table Design > Table Name instead."
                )
            return False, f"Table '{name}' not found on '{s}' (found tables: {names}).{hint}"
        if "ref_start" in spec:
            start = tbl.ref.split(":")[0].upper()
            if start != spec["ref_start"].upper():
                return False, f"Table '{name}' starts at {start}, expected {spec['ref_start']}."
        if "min_cols" in spec:
            min_c, _min_r, max_c, _max_r = range_boundaries(tbl.ref)
            if (max_c - min_c + 1) < spec["min_cols"]:
                return False, f"Table '{name}' has {max_c - min_c + 1} columns, expected at least {spec['min_cols']}."
        if "min_rows" in spec:
            _min_c, min_r, _max_c, max_r = range_boundaries(tbl.ref)
            if (max_r - min_r + 1) < spec["min_rows"]:
                return False, f"Table '{name}' spans {max_r - min_r + 1} rows, expected at least {spec['min_rows']}."
        if "has_column" in spec:
            min_c, min_r, max_c, _max_r = range_boundaries(tbl.ref)
            hdrs = [
                _norm_str(ws.cell(row=min_r, column=c).value).lower()
                for c in range(min_c, max_c + 1)
            ]
            if _norm_str(spec["has_column"]).lower() not in hdrs:
                return False, f"Table '{name}' header row does not include column '{spec['has_column']}'."
        return True, f"Table '{name}' ({tbl.ref}) verified."

    if ctype == "table_style":
        s, name = spec["sheet"], spec["name"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        tbl = _find_table(wb_f[s], name)
        if tbl is None:
            return False, f"Table '{name}' not found on '{s}'."
        info = tbl.tableStyleInfo
        if info is None:
            return False, f"Table '{name}' has no table style info."
        if "style_name" in spec and (info.name or "").lower() != spec["style_name"].lower():
            return False, f"Table '{name}' style is '{info.name}', expected '{spec['style_name']}'."
        if spec.get("first_column") and not info.showFirstColumn:
            return False, f"Table '{name}' does not have 'First Column' enabled."
        if "last_column" in spec and bool(info.showLastColumn) != bool(spec["last_column"]):
            return False, f"Table '{name}' 'Last Column' option is {bool(info.showLastColumn)}, expected {spec['last_column']}."
        if "banded_rows" in spec and bool(info.showRowStripes) != bool(spec["banded_rows"]):
            return False, f"Table '{name}' 'Banded Rows' option is {bool(info.showRowStripes)}, expected {spec['banded_rows']}."
        if "banded_columns" in spec and bool(info.showColumnStripes) != bool(spec["banded_columns"]):
            return False, f"Table '{name}' 'Banded Columns' option is {bool(info.showColumnStripes)}, expected {spec['banded_columns']}."
        if "filter_button" in spec:
            if tbl.autoFilter is None:
                has_filter_btn = False
            else:
                fcols = list(tbl.autoFilter.filterColumn or [])
                if fcols and all(bool(getattr(fc, "hiddenButton", False)) for fc in fcols):
                    has_filter_btn = False
                else:
                    has_filter_btn = True
            if has_filter_btn != bool(spec["filter_button"]):
                return False, f"Table '{name}' 'Filter Button' state is {has_filter_btn}, expected {spec['filter_button']}."
        return True, f"Table '{name}' style ({info.name}) verified."

    if ctype == "table_total_row":
        s, name = spec["sheet"], spec["name"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws_f, ws_v = wb_f[s], wb_v[s]
        tbl = _find_table(ws_f, name)
        if tbl is None:
            return False, f"Table '{name}' not found on '{s}'."
        if not (tbl.totalsRowShown or (tbl.totalsRowCount and tbl.totalsRowCount >= 1)):
            return False, f"Total Row is not enabled on table '{name}'."
        coord = spec["total_cell"]
        raw = _extract_formula_str(ws_f[coord].value) or ""
        val = ws_v[coord].value
        code = spec.get("subtotal_code", "109")
        alt_map = {
            "109": ("SUBTOTAL(109", "SUM("),
            "101": ("SUBTOTAL(101", "AVERAGE("),
            "103": ("SUBTOTAL(103", "SUBTOTAL(102", "COUNTA(", "COUNT("),
            "104": ("SUBTOTAL(104", "MAX("),
            "105": ("SUBTOTAL(105", "MIN("),
        }
        accepted_tokens = alt_map.get(code, (f"SUBTOTAL({code}",))
        raw_u = raw.upper()
        if not any(tok in raw_u for tok in accepted_tokens):
            return False, f"Total Row cell {s}!{coord} formula is '{raw}', expected SUBTOTAL({code},...)."
        if "expected_value" in spec:
            got = _to_float(val)
            if got is None or abs(got - float(spec["expected_value"])) > spec.get("tol", 1.0):
                return False, f"Total Row cell {s}!{coord} evaluated to {val!r}, expected {spec['expected_value']}."
        return True, f"Total Row on '{name}' verified ({raw} = {val})."

    if ctype == "table_absent":
        s, name = spec["sheet"], spec["name"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        if _find_table(ws, name) is not None or len(ws.tables) > 0:
            return False, f"Table '{name}' still exists on '{s}' (not converted to range)."
        keep = spec.get("keep_cell")
        if keep and ws[keep].value is None:
            return False, f"Data in {s}!{keep} was deleted instead of converting the table to a range."
        return True, f"Table '{name}' converted to a normal range with data preserved."

    if ctype == "row_count_nonempty":
        s = spec["sheet"]
        if s not in wb_v.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_v[s]
        col_idx = column_index_from_string(spec["col"])
        count = 0
        for r in range(spec["start_row"], ws.max_row + 1):
            v = ws.cell(row=r, column=col_idx).value
            if v is not None and str(v).strip() != "":
                count += 1
        exp = spec["expected_count"]
        if count == exp:
            return True, f"Found {count} unique rows on '{s}'."
        return False, f"Found {count} non-empty rows on '{s}', expected {exp} after deduplication."

    if ctype == "sorted_check":
        s = spec["sheet"]
        if s not in wb_v.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_v[s]
        rows = []
        for r in range(spec["start_row"], spec["end_row"] + 1):
            row_vals = []
            for col_letter, desc in spec["keys"]:
                v = ws[f"{col_letter}{r}"].value
                row_vals.append((v, desc))
            rows.append(row_vals)
        # Verify adjacent row ordering
        for i in range(len(rows) - 1):
            a, b = rows[i], rows[i + 1]
            for (va, desc), (vb, _) in zip(a, b):
                na, nb = _to_float(va), _to_float(vb)
                if na is not None and nb is not None:
                    cmp_a, cmp_b = na, nb
                else:
                    cmp_a, cmp_b = _norm_str(va).lower(), _norm_str(vb).lower()
                if cmp_a == cmp_b:
                    continue
                if desc and cmp_a < cmp_b:
                    return False, f"Row {spec['start_row']+i} ({va}) is out of descending order before ({vb})."
                if not desc and cmp_a > cmp_b:
                    return False, f"Row {spec['start_row']+i} ({va}) is out of ascending order before ({vb})."
                break
        return True, f"Multi-level sort order verified on '{s}'."

    if ctype == "filter_active":
        s = spec["sheet"]
        sx = sheet_xml_map.get(s)
        if not sx:
            return False, f"Worksheet '{s}' not found."
        target_val = spec["filter_value"].lower()
        sheet_rels = _get_rels_for_part(zf, sx)
        table_paths = [
            t for t in sheet_rels.values()
            if "/tables/" in t or t.startswith("xl/tables/")
        ]
        xml_targets = [sx, *table_paths]
        found_in_xml = False
        for name in xml_targets:
            root = _read_xml_from_zip(zf, name)
            if root is None:
                continue
            for elem in root.iter():
                tag = elem.tag.split("}")[-1]
                if tag == "filters":
                    vals = [
                        f.attrib.get("val", "").lower()
                        for f in elem
                        if f.tag.split("}")[-1] == "filter"
                    ]
                    if vals == [target_val]:
                        found_in_xml = True
                        break
                elif tag == "customFilter":
                    op = elem.attrib.get("operator", "equal").lower()
                    exp_op = spec.get("operator", "equal").lower()
                    actual_val = elem.attrib.get("val", "").lower()
                    if exp_op == "equal":
                        if op in ("", "equal") and actual_val == target_val:
                            found_in_xml = True
                            break
                    elif op == exp_op:
                        na, nb = _to_float(actual_val), _to_float(target_val)
                        if (na is not None and nb is not None and abs(na - nb) < 1e-6) or actual_val == target_val:
                            found_in_xml = True
                            break
            if found_in_xml:
                break
        if found_in_xml:
            return True, f"Active filter for '{spec['filter_value']}' verified."
        return False, f"No active AutoFilter criteria matching '{spec['filter_value']}' found on '{s}'."

    # ------------------------------------------------------------------
    # 6. Page Setup, Headers/Footers, Freeze Panes, Properties, Comments
    # ------------------------------------------------------------------
    if ctype == "page_setup":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        if "orientation" in spec:
            if (ws.page_setup.orientation or "").lower() != spec["orientation"].lower():
                return False, f"Orientation on '{s}' is '{ws.page_setup.orientation}', expected '{spec['orientation']}'."
        if spec.get("fit_to_page"):
            if not ws.sheet_properties.pageSetUpPr.fitToPage:
                return False, f"'Fit to page' scaling is not enabled on '{s}'."
        if "fit_width" in spec:
            # OpenXML ECMA-376 default for fitToWidth is 1 when omitted by Excel
            fw = 1 if ws.page_setup.fitToWidth is None else int(ws.page_setup.fitToWidth)
            if fw != spec["fit_width"]:
                return False, f"Fit Width on '{s}' is {fw}, expected {spec['fit_width']}."
        if "fit_height" in spec:
            # OpenXML ECMA-376 default for fitToHeight is 1 when omitted (0 means Automatic)
            fh = 1 if ws.page_setup.fitToHeight is None else int(ws.page_setup.fitToHeight)
            if fh != spec["fit_height"]:
                return False, f"Fit Height on '{s}' is {fh}, expected {spec['fit_height']} (0 = Automatic)."
        if "print_area" in spec:
            exp_pa = _norm_ref(spec["print_area"])
            pa = _norm_ref(str(ws.print_area or ""))
            pa_matched = exp_pa in pa
            if not pa_matched:
                # Excel stores Print Area on a Table as 'TableName[#All]', which openpyxl drops.
                raw_pa = _get_defined_name_from_xml(zf, wb_f.sheetnames, s, "_xlnm.Print_Area")
                if raw_pa:
                    norm_raw = _norm_ref(raw_pa)
                    if exp_pa in norm_raw:
                        pa_matched = True
                    else:
                        # Resolve structured table reference like CourseList[#All]
                        tbl_name = raw_pa.split("[")[0].strip().strip("'")
                        tbl_obj = _find_table(ws, tbl_name)
                        if tbl_obj is not None and _norm_ref(tbl_obj.ref) == exp_pa:
                            pa_matched = True
            if not pa_matched:
                return False, f"Print Area on '{s}' is '{ws.print_area or ''}', expected '{spec['print_area']}'."
        if "print_title_rows" in spec:
            ptr = _norm_ref(str(ws.print_title_rows or ""))
            exp_ptr = _norm_ref(spec["print_title_rows"])
            if exp_ptr not in ptr:
                raw_pt = _get_defined_name_from_xml(zf, wb_f.sheetnames, s, "_xlnm.Print_Titles") or ""
                if exp_ptr not in _norm_ref(raw_pt):
                    return False, f"Print Title Rows on '{s}' is '{ws.print_title_rows}', expected '${spec['print_title_rows']}'."
        if "print_title_cols" in spec:
            ptc = _norm_ref(str(ws.print_title_cols or ""))
            exp_ptc = _norm_ref(spec["print_title_cols"])
            if exp_ptc not in ptc:
                raw_pt = _get_defined_name_from_xml(zf, wb_f.sheetnames, s, "_xlnm.Print_Titles") or ""
                if exp_ptc not in _norm_ref(raw_pt):
                    return False, f"Print Title Columns on '{s}' is '{ws.print_title_cols}', expected '${spec['print_title_cols']}'."
        if spec.get("print_gridlines"):
            if not ws.print_options.gridLines:
                return False, f"Print Gridlines is not checked on '{s}'."
        if spec.get("print_headings"):
            if not ws.print_options.headings:
                return False, f"Print Headings is not checked on '{s}'."
        if spec.get("center_horizontal"):
            if not ws.print_options.horizontalCentered:
                return False, f"Center Horizontally on page is not checked on '{s}'."
        if spec.get("center_vertical"):
            if not ws.print_options.verticalCentered:
                return False, f"Center Vertically on page is not checked on '{s}'."
        margin_tol = float(spec.get("margin_tol", 0.12))
        if "margin_top" in spec:
            mt = ws.page_margins.top
            if mt is None or abs(float(mt) - float(spec["margin_top"])) > margin_tol:
                return False, f"Top margin on '{s}' is {mt}, expected {spec['margin_top']} in."
        if "margin_bottom" in spec:
            mb = ws.page_margins.bottom
            if mb is None or abs(float(mb) - float(spec["margin_bottom"])) > margin_tol:
                return False, f"Bottom margin on '{s}' is {mb}, expected {spec['margin_bottom']} in."
        return True, f"Page setup verified on '{s}'."

    if ctype == "footer_check":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        center = (ws.oddFooter.center.text or "").upper()
        right = (ws.oddFooter.right.text or "").upper()
        if "center_contains" in spec and spec["center_contains"].upper() not in center:
            return False, f"Center footer on '{s}' is '{center}', expected '{spec['center_contains']}'."
        if "right_contains" in spec and spec["right_contains"].upper() not in right:
            return False, f"Right footer on '{s}' is '{right}', expected '{spec['right_contains']}'."
        return True, f"Custom footer verified on '{s}'."

    if ctype == "header_check":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        left = (ws.oddHeader.left.text or "").upper()
        center = (ws.oddHeader.center.text or "").upper()
        right = (ws.oddHeader.right.text or "").upper()
        if "left_contains" in spec and spec["left_contains"].upper() not in left:
            return False, f"Left header on '{s}' is '{left}', expected '{spec['left_contains']}'."
        if "center_contains" in spec and spec["center_contains"].upper() not in center:
            return False, f"Center header on '{s}' is '{center}', expected '{spec['center_contains']}'."
        if "right_contains" in spec and spec["right_contains"].upper() not in right:
            return False, f"Right header on '{s}' is '{right}', expected '{spec['right_contains']}'."
        return True, f"Custom header verified on '{s}'."

    if ctype == "sheet_view":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        sv = ws.views.sheetView[0] if ws.views and ws.views.sheetView else None
        sx = sheet_xml_map.get(s)
        s_root = _read_xml_from_zip(zf, sx) if sx else None
        xml_sv = None
        if s_root is not None:
            for elem in s_root.iter():
                if elem.tag.split("}")[-1] == "sheetView":
                    xml_sv = elem
                    break
        if "show_formulas" in spec:
            actual_sf = bool(sv and sv.showFormulas) or bool(xml_sv is not None and xml_sv.attrib.get("showFormulas") == "1")
            if actual_sf != bool(spec["show_formulas"]):
                return False, f"Show Formulas on '{s}' is {actual_sf}, expected {spec['show_formulas']}."
        if "view" in spec:
            actual_view = (sv.view if sv and sv.view else "") or (xml_sv.attrib.get("view", "") if xml_sv is not None else "")
            if actual_view.lower() != spec["view"].lower():
                return False, f"Worksheet view on '{s}' is '{actual_view or 'normal'}', expected '{spec['view']}'."
        if "zoom" in spec:
            raw_zoom = (sv.zoomScale if sv and sv.zoomScale is not None else None)
            if raw_zoom is None and xml_sv is not None and xml_sv.attrib.get("zoomScale", "").isdigit():
                raw_zoom = int(xml_sv.attrib["zoomScale"])
            actual_zoom = 100 if raw_zoom is None else int(raw_zoom)
            if actual_zoom != int(spec["zoom"]):
                return False, f"Zoom on '{s}' is {actual_zoom}%, expected {spec['zoom']}%."
        return True, f"Worksheet view settings verified on '{s}'."

    if ctype == "col_width":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        col = spec["col"].upper()
        width = wb_f[s].column_dimensions[col].width
        exp_w = float(spec["expected_width"])
        tol = float(spec.get("tol", 1.5))
        if width is None or abs(float(width) - exp_w) > tol:
            return False, f"Column {col} width on '{s}' is {width}, expected {exp_w}."
        return True, f"Column {col} width ({width}) verified on '{s}'."

    if ctype == "freeze_panes":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        fp = (wb_f[s].freeze_panes or "").upper()
        exp = spec["expected"].upper()
        if fp == exp:
            return True, f"Freeze Panes on '{s}' is set at {fp}."
        return False, f"Freeze Panes on '{s}' is '{fp or 'None'}', expected '{exp}'."

    if ctype == "workbook_property":
        prop = spec["prop"]
        actual = _norm_str(getattr(wb_f.properties, prop, ""))
        exp = _norm_str(spec["expected"])
        if actual.lower() == exp.lower():
            return True, f"Workbook property '{prop}' = '{actual}'."
        return False, f"Workbook property '{prop}' is '{actual}', expected '{exp}'."

    if ctype == "properties_cleared":
        wb_xml = _read_xml_from_zip(zf, "xl/workbook.xml")
        remove_pi = False
        if wb_xml is not None:
            for el in wb_xml.iter():
                if el.tag.split("}")[-1] == "workbookPr" and el.attrib.get("removePersonalInformation") == "1":
                    remove_pi = True
                    break
        leftover = []
        for prop in spec["props"]:
            if prop == "creator" and remove_pi:
                continue
            val = _norm_str(getattr(wb_f.properties, prop, ""))
            if val:
                leftover.append(f"{prop}='{val}'")
        if leftover:
            return False, "Workbook properties still populated: " + ", ".join(leftover)
        return True, "Document Properties and Personal Information cleared."

    if ctype == "no_comments":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        for row in ws.iter_rows():
            for cell in row:
                if cell.comment is not None:
                    return False, f"Note/comment still exists on {s}!{cell.coordinate}."
        # Also check sheet rels for threadedComments or legacy comments XML
        sx = sheet_xml_map.get(s)
        if sx:
            srels = _get_rels_for_part(zf, sx)
            for target in srels.values():
                if "comments" in target.lower() or "threadedcomment" in target.lower():
                    croot = _read_xml_from_zip(zf, target)
                    if croot is not None:
                        # Check if any comment node exists inside
                        for el in croot.iter():
                            t = el.tag.split("}")[-1]
                            if t in ("comment", "threadedComment"):
                                return False, f"Comment XML still contains entries on '{s}'."
        return True, f"No comments/notes remain on '{s}'."

    # ------------------------------------------------------------------
    # 7. Formatting, Alignment, Styles, Hyperlinks, Conditional Formatting, Sparklines
    # ------------------------------------------------------------------
    if ctype == "cell_wrap_and_style":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        for coord in spec["cells"]:
            c = ws[coord]
            if spec.get("wrap_text") and not (c.alignment and c.alignment.wrap_text):
                return False, f"Wrap Text is not enabled on {s}!{coord}."
            if "style_contains" in spec:
                st = str(c.style or "")
                # Also accept Heading 1 hallmark (bold + bottom border + theme color) if Excel re-indexed style
                if spec["style_contains"].lower() not in st.lower():
                    has_h1_look = bool(c.font and c.font.bold and c.font.size and c.font.size >= 14)
                    if not has_h1_look:
                        return False, f"{s}!{coord} style is '{st}', expected '{spec['style_contains']}'."
        return True, f"Wrap Text and style verified on '{s}'."

    if ctype == "merged_and_height":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        exp_m = spec["merge_range"].upper()
        merged = [str(rng).upper() for rng in ws.merged_cells.ranges]
        if exp_m not in merged:
            return False, f"Range {exp_m} is not merged on '{s}' (found: {merged})."
        row_h = ws.row_dimensions[spec["row"]].height
        if row_h is None or abs(row_h - spec["height"]) > spec.get("tol", 1.5):
            return False, f"Row {spec['row']} height is {row_h}, expected {spec['height']}."
        return True, f"Merged range {exp_m} and Row {spec['row']} height ({row_h}) verified."

    if ctype == "text_rotation":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        for coord in spec["cells"]:
            rot = ws[coord].alignment.text_rotation if ws[coord].alignment else 0
            if rot != spec["rotation"]:
                return False, f"{s}!{coord} text rotation is {rot} deg, expected {spec['rotation']} deg."
        return True, f"Text orientation ({spec['rotation']} deg) verified on '{s}'."

    if ctype == "number_format":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        kind = spec["kind"]
        for coord in spec["cells"]:
            fmt = str(ws[coord].number_format or "")
            if kind == "currency_0":
                has_curr = ("$" in fmt or "₫" in fmt or "€" in fmt or "£" in fmt or "[$" in fmt)
                has_dec = ".0" in fmt
                if not has_curr or has_dec:
                    return False, f"{s}!{coord} number format is '{fmt}', expected Currency with 0 decimals."
            elif kind == "percent_1":
                if "0.0%" not in fmt:
                    return False, f"{s}!{coord} number format is '{fmt}', expected Percentage with 1 decimal (0.0%)."
            elif kind == "accounting_2":
                has_curr = ("$" in fmt or "₫" in fmt or "€" in fmt or "£" in fmt or "[$" in fmt)
                has_acct = ("*" in fmt or "_(" in fmt)
                if not has_curr or ".00" not in fmt or not has_acct:
                    return False, f"{s}!{coord} number format is '{fmt}', expected Accounting with 2 decimals."
            elif kind == "date_short":
                fl = fmt.lower()
                if not ("m" in fl and "d" in fl and "y" in fl) or "mmmm" in fl or "dddd" in fl:
                    return False, f"{s}!{coord} number format is '{fmt}', expected Short Date format."
            elif kind == "custom_contains":
                if spec["pattern"] not in fmt:
                    return False, f"{s}!{coord} number format is '{fmt}', expected pattern containing '{spec['pattern']}'."
        return True, f"Number format ({kind}) verified on '{s}'."

    if ctype == "cell_align_and_style":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        for coord in spec["cells"]:
            c = ws[coord]
            al = c.alignment
            if "horizontal" in spec:
                actual_h = (al.horizontal or "").lower() if al else ""
                if actual_h != spec["horizontal"].lower():
                    return False, f"{s}!{coord} horizontal alignment is '{actual_h or 'general'}', expected '{spec['horizontal']}'."
            if "vertical" in spec:
                actual_v = (al.vertical or "").lower() if al else ""
                if actual_v != spec["vertical"].lower():
                    return False, f"{s}!{coord} vertical alignment is '{actual_v or 'bottom'}', expected '{spec['vertical']}'."
            if "shrink_to_fit" in spec:
                actual_stf = bool(al and al.shrink_to_fit)
                if actual_stf != bool(spec["shrink_to_fit"]):
                    return False, f"{s}!{coord} Shrink to Fit is {actual_stf}, expected {spec['shrink_to_fit']}."
            if "style_contains" in spec:
                st = str(c.style or "")
                norm_exp = re.sub(r"\s+", "", spec["style_contains"]).lower()
                norm_st = re.sub(r"\s+", "", st).lower()
                if norm_exp not in norm_st:
                    fg = str(c.fill.fgColor.rgb or "").upper() if c.fill and c.fill.fgColor and c.fill.fgColor.rgb else ""
                    fc = str(c.font.color.rgb or "").upper() if c.font and c.font.color and c.font.color.rgb else ""
                    has_fill = bool(c.fill and c.fill.fill_type == "solid")
                    hallmark_ok = False
                    if norm_exp == "good" and has_fill and ("C6EFCE" in fg or "006100" in fc):
                        hallmark_ok = True
                    elif norm_exp == "accent1" and has_fill:
                        hallmark_ok = True
                    if not hallmark_ok:
                        return False, f"{s}!{coord} style is '{st}', expected '{spec['style_contains']}'."
        return True, f"Alignment and cell style verified on '{s}'."

    if ctype == "unmerged_and_indent":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        unmerge_rng = spec["unmerge_range"].upper()
        merged = [str(rng).upper() for rng in ws.merged_cells.ranges]
        if unmerge_rng in merged:
            return False, f"Range {unmerge_rng} is still merged on '{s}'."
        min_indent = int(spec.get("min_indent", 1))
        for coord in spec["indent_cells"]:
            ind = ws[coord].alignment.indent if ws[coord].alignment and ws[coord].alignment.indent is not None else 0
            if int(ind) < min_indent:
                return False, f"{s}!{coord} indent is {ind}, expected at least {min_indent}."
        return True, f"Range {unmerge_rng} unmerged and indent >= {min_indent} verified on '{s}'."

    if ctype == "cell_format_match":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        src = ws[spec["source_cell"]]
        src_fill_type = src.fill.fill_type if src.fill else None
        src_fg = (src.fill.fgColor.rgb or src.fill.fgColor.theme) if src.fill and src.fill.fgColor else None
        src_bold = bool(src.font and src.font.bold)
        for coord in spec["target_cells"]:
            tgt = ws[coord]
            if tgt.value is None or str(tgt.value).strip() == "":
                return False, f"{s}!{coord} text was cleared; copy formatting only."
            tgt_fill_type = tgt.fill.fill_type if tgt.fill else None
            tgt_fg = (tgt.fill.fgColor.rgb or tgt.fill.fgColor.theme) if tgt.fill and tgt.fill.fgColor else None
            tgt_bold = bool(tgt.font and tgt.font.bold)
            if src_fill_type not in (None, "none") and (tgt_fill_type != src_fill_type or tgt_fg != src_fg):
                return False, f"{s}!{coord} fill formatting does not match {spec['source_cell']}."
            if src_bold and not tgt_bold:
                return False, f"{s}!{coord} font bold does not match {spec['source_cell']}."
        return True, f"Cell formatting on {spec['target_cells']} matches {spec['source_cell']}."

    if ctype == "clear_formats":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        for coord in spec["cells"]:
            c = ws[coord]
            if c.value is None or str(c.value).strip() == "":
                return False, f"{s}!{coord} value was deleted! Use 'Clear Formats' only."
            if c.fill and c.fill.fill_type not in (None, "none"):
                return False, f"{s}!{coord} still has fill formatting ({c.fill.fill_type})."
            if c.font and (c.font.bold or c.font.italic):
                return False, f"{s}!{coord} still has bold/italic font formatting."
        return True, f"Formatting cleared while preserving values on '{s}'."

    if ctype == "hyperlink":
        s, coord = spec["sheet"], spec["cell"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        hl = wb_f[s][coord].hyperlink
        if hl is None:
            return False, f"No hyperlink found in {s}!{coord}."
        combined = f"{hl.target or ''} {hl.location or ''}".replace("'", "").replace("$", "")
        if spec["target_contains"].lower() in combined.lower():
            return True, f"Hyperlink in {s}!{coord} -> '{combined.strip()}' verified."
        return False, f"Hyperlink in {s}!{coord} points to '{combined.strip()}', expected '{spec['target_contains']}'."

    if ctype == "no_hyperlink":
        s, coord = spec["sheet"], spec["cell"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        if ws[coord].hyperlink is not None:
            return False, f"Hyperlink still exists in {s}!{coord}."
        sx = sheet_xml_map.get(s)
        s_root = _read_xml_from_zip(zf, sx) if sx else None
        if s_root is not None:
            for elem in s_root.iter():
                if elem.tag.split("}")[-1] == "hyperlink" and _norm_ref(elem.attrib.get("ref", "")) == _norm_ref(coord):
                    return False, f"Hyperlink XML still exists in {s}!{coord}."
        if spec.get("keep_text"):
            val = ws[coord].value
            if val is None or str(val).strip() == "":
                return False, f"{s}!{coord} text was deleted; remove the hyperlink only."
        return True, f"Hyperlink removed from {s}!{coord} with text preserved."

    if ctype == "conditional_formatting":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        exp_cells = _expand_sqref(spec["range"])
        exp_type = spec["rule_type"]
        matched_cells: set[str] = set()
        for cf in ws.conditional_formatting:
            cf_cells = _expand_sqref(str(cf.sqref))
            if not (exp_cells & cf_cells):
                continue
            for rule in cf.rules:
                if rule.type != exp_type:
                    continue
                if "operator" in spec and rule.operator != spec["operator"]:
                    continue
                if "rank" in spec and int(getattr(rule, "rank", None) or 10) != int(spec["rank"]):
                    continue
                if "bottom" in spec and bool(getattr(rule, "bottom", False)) != bool(spec["bottom"]):
                    continue
                if "percent" in spec and bool(getattr(rule, "percent", False)) != bool(spec["percent"]):
                    continue
                f_str = " ".join(str(x) for x in (rule.formula or []))
                if "formula_contains" in spec and spec["formula_contains"] not in f_str:
                    continue
                if "formulas_contain" in spec and not all(tok in f_str for tok in spec["formulas_contain"]):
                    continue
                if "text" in spec:
                    r_txt = str(getattr(rule, "text", "") or "").lower()
                    if spec["text"].lower() not in r_txt and spec["text"].lower() not in f_str.lower():
                        continue
                matched_cells |= cf_cells
        if exp_cells and exp_cells.issubset(matched_cells):
            return True, f"Conditional formatting ({exp_type}) verified on {s}!{spec['range']}."

        # Fallback: inspect raw worksheet XML including <x14:conditionalFormatting> extensions
        sx = sheet_xml_map.get(s)
        s_root = _read_xml_from_zip(zf, sx) if sx else None
        if s_root is not None:
            xml_matched_cells: set[str] = set()
            for elem in s_root.iter():
                if elem.tag.split("}")[-1] != "conditionalFormatting":
                    continue
                sqref_txt = elem.attrib.get("sqref", "")
                if not sqref_txt:
                    for sub in elem:
                        if sub.tag.split("}")[-1] == "sqref" and sub.text:
                            sqref_txt = sub.text
                            break
                cf_cells = _expand_sqref(sqref_txt)
                if not (exp_cells & cf_cells):
                    continue
                for sub in elem:
                    if sub.tag.split("}")[-1] != "cfRule":
                        continue
                    if sub.attrib.get("type", "") != exp_type:
                        continue
                    if "operator" in spec and sub.attrib.get("operator", "") != spec["operator"]:
                        continue
                    if "rank" in spec and int(sub.attrib.get("rank", "10")) != int(spec["rank"]):
                        continue
                    if "bottom" in spec and (sub.attrib.get("bottom") == "1") != bool(spec["bottom"]):
                        continue
                    if "percent" in spec and (sub.attrib.get("percent") == "1") != bool(spec["percent"]):
                        continue
                    f_vals = " ".join(
                        (f_el.text or "")
                        for f_el in sub
                        if f_el.tag.split("}")[-1] in ("formula", "f")
                    )
                    if "formula_contains" in spec and spec["formula_contains"] not in f_vals:
                        continue
                    if "formulas_contain" in spec and not all(tok in f_vals for tok in spec["formulas_contain"]):
                        continue
                    if "text" in spec:
                        r_txt = sub.attrib.get("text", "").lower()
                        if spec["text"].lower() not in r_txt and spec["text"].lower() not in f_vals.lower():
                            continue
                    xml_matched_cells |= cf_cells
            if exp_cells and exp_cells.issubset(xml_matched_cells):
                return True, f"Conditional formatting ({exp_type}) verified on {s}!{spec['range']}."

        return False, f"Expected Conditional Formatting ({exp_type}) not found on {s}!{spec['range']}."

    if ctype == "no_conditional_formatting":
        s = spec["sheet"]
        if s not in wb_f.sheetnames:
            return False, f"Worksheet '{s}' not found."
        ws = wb_f[s]
        exp_cells = _expand_sqref(spec["range"])
        for cf in ws.conditional_formatting:
            if len(cf.rules) > 0 and (exp_cells & _expand_sqref(str(cf.sqref))):
                return False, f"Conditional Formatting rules still exist on {s}!{cf.sqref}."
        sx = sheet_xml_map.get(s)
        s_root = _read_xml_from_zip(zf, sx) if sx else None
        if s_root is not None:
            for elem in s_root.iter():
                if elem.tag.split("}")[-1] != "conditionalFormatting":
                    continue
                has_rule = any(sub.tag.split("}")[-1] == "cfRule" for sub in elem)
                if not has_rule:
                    continue
                sqref_txt = elem.attrib.get("sqref", "")
                if not sqref_txt:
                    for sub in elem:
                        if sub.tag.split("}")[-1] == "sqref" and sub.text:
                            sqref_txt = sub.text
                            break
                if exp_cells & _expand_sqref(sqref_txt):
                    return False, f"Conditional Formatting rules still exist on {s}!{sqref_txt}."
        return True, f"Conditional Formatting cleared from {s}!{spec['range']}."

    if ctype == "sparkline":
        s = spec["sheet"]
        sx = sheet_xml_map.get(s)
        if not sx:
            return False, f"Worksheet '{s}' XML not found."
        root = _read_xml_from_zip(zf, sx)
        if root is None:
            return False, f"Unable to parse XML for '{s}'."
        exp_type = spec["spark_type"]  # 'line', 'column', 'stacked'
        expected_cells = _expand_sqref(spec["location"])
        matched_cells: set[str] = set()
        for elem in root.iter():
            if elem.tag.split("}")[-1] != "sparklineGroup":
                continue
            actual_type = elem.attrib.get("type", "line")  # Excel omits type attr when 'line'
            if actual_type != exp_type:
                continue
            if spec.get("high_point") and elem.attrib.get("high") != "1":
                continue
            if spec.get("low_point") and elem.attrib.get("low") != "1":
                continue
            if spec.get("first_point") and elem.attrib.get("first") != "1":
                continue
            if spec.get("last_point") and elem.attrib.get("last") != "1":
                continue
            if spec.get("markers") and elem.attrib.get("markers") != "1":
                continue
            if spec.get("negative_points") and elem.attrib.get("negative") != "1":
                continue
            for sub in elem.iter():
                if sub.tag.split("}")[-1] == "sqref" and sub.text:
                    matched_cells |= _expand_sqref(sub.text)
        if expected_cells and expected_cells.issubset(matched_cells):
            return True, f"Sparklines ({exp_type}) verified in {s}!{spec['location']}."
        return False, f"Expected Sparklines ({exp_type}) in {s}!{spec['location']} with requested options not found."

    # ------------------------------------------------------------------
    # 8. Charts & Chart Sheets
    # ------------------------------------------------------------------
    if ctype == "chart":
        s = spec["sheet"]
        sx = sheet_xml_map.get(s)
        if not sx:
            return False, f"Worksheet '{s}' not found."
        charts = _extract_charts_for_sheet(zf, sx)
        return _match_chart_spec(charts, spec)

    if ctype == "no_charts":
        s = spec["sheet"]
        sx = sheet_xml_map.get(s)
        if not sx:
            return False, f"Worksheet '{s}' not found."
        charts = _extract_charts_for_sheet(zf, sx)
        if charts:
            return False, f"{len(charts)} chart(s) still remain on '{s}'."
        return True, f"No charts remain on '{s}'."

    if ctype == "chart_anywhere":
        all_charts: List[Dict[str, Any]] = []
        for s in spec.get("preferred_sheets", []):
            sx = sheet_xml_map.get(s)
            if sx:
                all_charts.extend(_extract_charts_for_sheet(zf, sx))
        if not all_charts:
            for sx in sheet_xml_map.values():
                all_charts.extend(_extract_charts_for_sheet(zf, sx))
        return _match_chart_spec(all_charts, spec)

    if ctype == "chartsheet_exists":
        name = spec["name"]
        sx = sheet_xml_map.get(name)
        if not sx or "chartsheet" not in sx.lower():
            return False, f"Chart Sheet named '{name}' was not found."
        if "alt_text" in spec:
            charts = _extract_charts_for_sheet(zf, sx)
            ok, msg = _match_chart_spec(charts, {"alt_text": spec["alt_text"]})
            if not ok:
                return False, f"Chart Sheet '{name}' exists, but {msg}"
        return True, f"Chart Sheet '{name}' verified."

    return False, f"Unknown check type: {ctype}"


def _evaluate_task(
    wb_f: openpyxl.Workbook,
    wb_v: openpyxl.Workbook,
    zf: zipfile.ZipFile,
    sheet_xml_map: Dict[str, str],
    task: dict,
) -> Dict[str, Any]:
    """Evaluate all checks for a single task dictionary."""
    all_ok = True
    details: List[str] = []
    for check in task["checks"]:
        try:
            ok, msg = _check_single(wb_f, wb_v, zf, sheet_xml_map, check)
        except Exception as exc:
            ok, msg = False, f"Evaluation error: {exc}"
        if not ok:
            all_ok = False
        prefix = "[PASS]" if ok else "[FAIL]"
        details.append(f"{prefix} {check['desc']} -> {msg}")
    return {
        "task_id": task["id"],
        "domain": task["domain"],
        "prompt": task["prompt"],
        "help_steps": task["help_steps"],
        "passed": all_ok,
        "details": details,
    }


def grade_single_task(project: dict, task_idx: int, xlsx_path: Path) -> Dict[str, Any]:
    """Grade one specific task inside a project workbook."""
    task = project["tasks"][task_idx]
    if not xlsx_path.exists():
        return {
            "task_id": task["id"],
            "domain": task["domain"],
            "prompt": task["prompt"],
            "help_steps": task["help_steps"],
            "passed": False,
            "details": ["Workbook file does not exist."],
        }

    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            sheet_xml_map = _get_sheet_xml_map(zf)
            return _evaluate_task(wb_f, wb_v, zf, sheet_xml_map, task)
    finally:
        wb_f.close()
        wb_v.close()


def grade_project(project: dict, xlsx_path: Path) -> Dict[str, Any]:
    """Grade all tasks in a single project workbook."""
    results: List[Dict[str, Any]] = []
    if not xlsx_path.exists():
        for t in project["tasks"]:
            results.append(
                {
                    "task_id": t["id"],
                    "domain": t["domain"],
                    "prompt": t["prompt"],
                    "help_steps": t["help_steps"],
                    "passed": False,
                    "details": ["Workbook file does not exist."],
                }
            )
        return {"project_id": project["id"], "title": project["title"], "tasks": results}

    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            sheet_xml_map = _get_sheet_xml_map(zf)
            for task in project["tasks"]:
                results.append(_evaluate_task(wb_f, wb_v, zf, sheet_xml_map, task))
    finally:
        wb_f.close()
        wb_v.close()

    return {
        "project_id": project["id"],
        "title": project["title"],
        "tasks": results,
    }


def compute_exam_summary(exam: dict, project_results: List[Dict[str, Any]], elapsed_sec: int, mode: str) -> Dict[str, Any]:
    total_tasks = 0
    passed_tasks = 0
    domain_stats: Dict[str, Dict[str, int]] = {
        code: {"passed": 0, "total": 0} for code in DOMAINS
    }

    for pr in project_results:
        for t in pr["tasks"]:
            total_tasks += 1
            dom = t["domain"]
            domain_stats[dom]["total"] += 1
            if t["passed"]:
                passed_tasks += 1
                domain_stats[dom]["passed"] += 1

    scaled_score = round((passed_tasks / total_tasks) * 1000) if total_tasks else 0
    passed_exam = scaled_score >= exam["passing_score"]

    return {
        "exam_id": exam["id"],
        "exam_title": exam["title"],
        "mode": mode,
        "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "elapsed_seconds": elapsed_sec,
        "total_tasks": total_tasks,
        "passed_tasks": passed_tasks,
        "scaled_score": scaled_score,
        "passing_score": exam["passing_score"],
        "passed_exam": passed_exam,
        "domain_stats": domain_stats,
        "projects": project_results,
    }


def export_html_report(summary: Dict[str, Any], reports_dir: Path) -> Path:
    """Export a clean, standalone English HTML Score Report."""
    reports_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = reports_dir / f"ScoreReport_{summary['exam_id']}_{ts}.html"

    status_color = "#15803d" if summary["passed_exam"] else "#b91c1c"
    status_bg = "#dcfce7" if summary["passed_exam"] else "#fee2e2"
    status_label = "PASSED" if summary["passed_exam"] else "NOT PASSED"
    mins, secs = divmod(summary["elapsed_seconds"], 60)

    domain_rows = []
    for code, name in DOMAINS.items():
        st = summary["domain_stats"].get(code, {"passed": 0, "total": 0})
        pct = int(round((st["passed"] / st["total"]) * 100)) if st["total"] else 0
        bar_col = "#16a34a" if pct >= 70 else ("#d97706" if pct >= 50 else "#dc2626")
        domain_rows.append(
            f"""
            <tr>
              <td><strong>{html.escape(code)}</strong> — {html.escape(name)}</td>
              <td style="text-align:center">{st['passed']} / {st['total']}</td>
              <td style="width:220px">
                <div style="background:#e5e7eb;border-radius:6px;height:12px;overflow:hidden">
                  <div style="background:{bar_col};width:{pct}%;height:12px"></div>
                </div>
              </td>
              <td style="text-align:right;font-weight:600">{pct}%</td>
            </tr>
            """
        )

    project_blocks = []
    for pr in summary["projects"]:
        p_pass = sum(1 for t in pr["tasks"] if t["passed"])
        p_tot = len(pr["tasks"])
        task_items = []
        for t in pr["tasks"]:
            badge_bg = "#dcfce7" if t["passed"] else "#fee2e2"
            badge_fg = "#166534" if t["passed"] else "#991b1b"
            badge_txt = "PASS" if t["passed"] else "FAIL"
            diag_html = "".join(f"<li>{html.escape(d)}</li>" for d in t["details"])
            help_html = "".join(f"<li>{html.escape(h)}</li>" for h in t["help_steps"])
            solution_section = (
                f"<details><summary>Step-by-Step Solution</summary><ol>{help_html}</ol></details>"
                if not t["passed"]
                else ""
            )
            task_items.append(
                f"""
                <div class="task-card">
                  <div class="task-head">
                    <span class="badge" style="background:{badge_bg};color:{badge_fg}">{badge_txt}</span>
                    <strong>{html.escape(t['task_id'])}</strong>
                    <span class="dom-tag">{html.escape(t['domain'])}</span>
                  </div>
                  <p class="prompt">{html.escape(t['prompt'])}</p>
                  <ul class="diag">{diag_html}</ul>
                  {solution_section}
                </div>
                """
            )
        project_blocks.append(
            f"""
            <section class="project-block">
              <h3>{html.escape(pr['title'])} <span>({p_pass}/{p_tot} Passed)</span></h3>
              {''.join(task_items)}
            </section>
            """
        )

    doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Score Report — {html.escape(summary['exam_title'])}</title>
<style>
  body {{ font-family: "Segoe UI Variable", "Segoe UI", Arial, sans-serif; background:#f7f7f8; color:#09090b; margin:0; padding:32px; -webkit-font-smoothing:antialiased; }}
  .container {{ max-width:980px; margin:0 auto; background:#ffffff; border:1px solid #e4e4e7; border-radius:12px; box-shadow:0 1px 2px rgba(9,9,11,.04), 0 6px 20px rgba(9,9,11,.03); overflow:hidden; }}
  .header {{ background:#ffffff; color:#09090b; padding:24px 32px; border-bottom:1px solid #e4e4e7; display:flex; justify-content:space-between; align-items:center; gap:20px; }}
  .header h1 {{ margin:0 0 6px; font-size:20px; font-weight:800; letter-spacing:-0.02em; }}
  .header p {{ margin:0; color:#71717a; font-size:13px; }}
  .score-box {{ text-align:right; font-variant-numeric:tabular-nums; }}
  .score-num {{ font-size:34px; font-weight:800; line-height:1; letter-spacing:-0.025em; }}
  .status-pill {{ display:inline-block; margin-top:6px; padding:4px 12px; border-radius:999px; font-size:12px; font-weight:700; background:{status_bg}; color:{status_color}; }}
  .body {{ padding:26px 32px; }}
  table {{ width:100%; border-collapse:collapse; margin-bottom:28px; font-variant-numeric:tabular-nums; }}
  th, td {{ padding:10px 8px; border-bottom:1px solid #e4e4e7; font-size:14px; }}
  th {{ text-align:left; color:#71717a; font-size:11.5px; text-transform:uppercase; letter-spacing:0.05em; }}
  .project-block {{ margin-bottom:24px; }}
  .project-block h3 {{ margin:0 0 12px; padding-bottom:6px; border-bottom:1px solid #e4e4e7; font-size:15.5px; color:#09090b; font-weight:700; }}
  .project-block h3 span {{ font-weight:500; color:#71717a; font-size:13px; font-variant-numeric:tabular-nums; }}
  .task-card {{ border:1px solid #e4e4e7; border-radius:9px; padding:12px 16px; margin-bottom:10px; background:#fafafa; }}
  .task-head {{ display:flex; align-items:center; gap:8px; margin-bottom:6px; }}
  .badge {{ padding:2px 9px; border-radius:999px; font-size:11px; font-weight:700; }}
  .dom-tag {{ font-size:11px; font-weight:600; color:#047857; background:#ecfdf5; border:1px solid #a7f3d0; padding:2px 7px; border-radius:5px; }}
  .prompt {{ margin:4px 0 8px; font-size:14px; line-height:1.55; color:#09090b; }}
  .diag {{ margin:0; padding-left:18px; font-size:12.5px; color:#52525b; }}
  details {{ margin-top:8px; font-size:13px; color:#047857; }}
  summary {{ cursor:pointer; font-weight:700; }}
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <div>
      <h1>SheetDrill Score Report — Practice for Excel 365 Associate (MO-210)</h1>
      <p>{html.escape(summary['exam_title'])} &bull; Mode: {html.escape(summary['mode'].upper())} &bull; Completed: {html.escape(summary['timestamp'])} &bull; Time: {mins:02d}:{secs:02d}</p>
    </div>
    <div class="score-box">
      <div class="score-num">{summary['scaled_score']} <span style="font-size:16px;font-weight:400">/ 1000</span></div>
      <div class="status-pill">{status_label} ({summary['passed_tasks']}/{summary['total_tasks']} Tasks)</div>
    </div>
  </div>
  <div class="body">
    <h2 style="margin-top:0;font-size:17px">Domain Performance Breakdown</h2>
    <table>
      <thead><tr><th>MO-210 Domain</th><th style="text-align:center">Tasks</th><th>Mastery</th><th style="text-align:right">Score</th></tr></thead>
      <tbody>{''.join(domain_rows)}</tbody>
    </table>
    <h2 style="font-size:17px">Detailed Project &amp; Task Review</h2>
    {''.join(project_blocks)}
  </div>
<p style="text-align:center;font-size:11.5px;color:#64748b;margin-top:20px">Generated by SheetDrill (Open-Source Practice Simulator). Independent study tool; not affiliated with or endorsed by Microsoft Corporation, Certiport, or GMetrix.</p>
</div>
</body>
</html>
"""
    out_path.write_text(doc, encoding="utf-8")
    return out_path


def save_history(summary: Dict[str, Any], reports_dir: Path, html_path: Path) -> None:
    reports_dir.mkdir(parents=True, exist_ok=True)
    hist_file = reports_dir / "history.json"
    history: List[dict] = []
    if hist_file.exists():
        try:
            history = json.loads(hist_file.read_text(encoding="utf-8"))
        except Exception:
            history = []
    history.append(
        {
            "exam_id": summary["exam_id"],
            "exam_title": summary["exam_title"],
            "mode": summary["mode"],
            "timestamp": summary["timestamp"],
            "scaled_score": summary["scaled_score"],
            "passed_tasks": summary["passed_tasks"],
            "total_tasks": summary["total_tasks"],
            "passed_exam": summary["passed_exam"],
            "domain_stats": summary["domain_stats"],
            "html_report": str(html_path),
        }
    )
    hist_file.write_text(json.dumps(history, indent=2), encoding="utf-8")

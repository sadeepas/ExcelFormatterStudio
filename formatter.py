"""Core Excel formatting engine.

Transforms a raw Singer/SFA service report workbook (e.g., Sheet0 with 49 columns)
into a 3-sheet formatted workbook (IO, WO, PM) with front summary columns,
yellow header highlights, hidden columns, freeze panes, and AutoFilters
without modifying any original data values.
"""

from __future__ import annotations

from copy import copy
from pathlib import Path
from typing import Callable

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import FilterColumn, Filters

# Exact header order expected in the input sheet (matched by name)
EXPECTED_FRONT_HEADERS = [
    "SR or WO",
    None,  # Blank 'SFA' column for manual notes
    "Other Comment",
    "Field Repair Status",
    "WO Status",
    "Configurable Status",
    "Contact No 1",
    "Contact No 2",
    "City",
    "Service Number",
]

# Remaining 45 original columns (K..BC) in exact template order
EXPECTED_TAIL_HEADERS = [
    "SR/WO Created Date",
    "SR/WO Site",
    "Product Family",
    "Product Family Description",
    "Model",
    "Pending Part",
    "Part Requisition Number",
    "Part Requisition Status",
    "Serial No",
    "Order No",
    "Date of Sale",
    "Service Center",
    "SFA",
    "Defect",
    "Reg Date",
    "Plan Start",
    "Plan Completion",
    "Customer Preferred Date",
    "Customer Preferred Time",
    "Field Repair completion date",
    "Work Type",
    "Reported By",
    "Customer No",
    "Customer Name",
    "Customer Address",
    "Contact No 1",
    "Contact No 2",
    "Pickup Location",
    "Transport Type - Collection",
    "Collection/Delivery Status",
    "Warranty Scheme",
    "Warranty Status",
    "Service Request Remark",
    "Customer NIC",
    "Dealer / Shop Code",
    "Service Number",
    "City",
    "Service Type",
    "Customer Type",
    "Assign Technician",
    "Complaint",
    "Comment",
    "Other Comment",
    "Sub Status",
    "User Inserted",
]

DEFAULT_PM_CITIES = [
    "Battaramulla",
    "Colombo 06",
    "Colombo 07",
    "Colombo 09",
    "Colombo 12",
    "Colombo 13",
    "Colombo 15",
    "Kelaniya",
    "Malabe",
    "Rajagiriya",
]

SHEET_LAYOUTS = {
    "IO": {
        "freeze": "K1",
        "widths": {
            "A": 18.71, "C": 24.86, "D": 20.57, "E": 10.86, "F": 10.86,
            "G": 13.43, "H": 12.43, "J": 4.0, "K": 13.0, "L": 10.86,
            "M": 13.71, "O": 10.71, "P": 10.71, "S": 15.14, "T": 16.57,
            "U": 20.57, "V": 23.14, "W": 21.71, "X": 28.29, "Y": 9.14,
            "Z": 23.0, "AA": 28.29, "AD": 10.0, "AE": 26.0, "AF": 15.71,
            "AG": 17.29, "AH": 14.71, "AI": 21.71, "AJ": 13.43, "AK": 12.43,
            "AL": 39.71, "AM": 18.86, "AO": 21.29, "AP": 20.71, "AQ": 20.71,
            "AR": 12.43, "AS": 24.86, "AT": 4.0, "AU": 12.43, "AV": 24.86,
        },
        "hidden": [
            "AA", "AD", "AE", "AF", "AJ", "AK", "AL", "AM", "AO", "AQ",
            "AR", "AS", "AT", "AU", "AV", "F", "K", "L", "M", "P", "U", "V", "W", "X", "Y", "Z",
        ],
    },
    "WO": {
        "freeze": "K1",
        "widths": {
            "A": 18.71, "B": 12.71, "C": 24.86, "D": 16.0, "E": 10.86,
            "F": 10.86, "G": 13.43, "H": 12.43, "I": 6.29, "J": 4.0,
            "K": 13.0, "L": 10.86, "M": 13.71, "O": 10.71, "P": 10.71,
            "S": 15.14, "T": 12.14, "U": 20.57, "V": 23.14, "W": 21.71,
            "X": 28.29, "Y": 9.14, "Z": 23.0, "AA": 28.29, "AD": 10.0,
            "AE": 26.0, "AF": 15.71, "AG": 13.0, "AH": 14.71, "AI": 21.71,
            "AJ": 13.43, "AK": 12.43, "AL": 39.71, "AM": 18.86, "AO": 21.29,
            "AP": 14.29, "AQ": 20.71, "AR": 12.43, "AS": 24.86, "AT": 4.0,
            "AU": 12.43, "AV": 24.86,
        },
        "hidden": [
            "AA", "AD", "AE", "AF", "AJ", "AK", "AL", "AM", "AO", "AQ",
            "AR", "AS", "AT", "AU", "AV", "F", "K", "L", "M", "P", "U", "V", "W", "X", "Y", "Z",
        ],
    },
    "PM": {
        "freeze": "O1",
        "widths": {
            "A": 18.71, "B": 16.71, "C": 24.86, "D": 16.14, "E": 10.86,
            "F": 10.86, "G": 12.14, "H": 10.71, "I": 12.43, "J": 4.0,
            "K": 13.0, "L": 10.86, "M": 13.71, "O": 10.71, "P": 10.71,
            "S": 15.14, "T": 16.57, "U": 20.57, "V": 23.14, "W": 21.71,
            "X": 28.29, "Y": 9.14, "Z": 23.0, "AA": 28.29, "AD": 10.0,
            "AE": 26.0, "AF": 15.71, "AG": 13.86, "AH": 14.71, "AI": 21.71,
            "AJ": 13.43, "AK": 12.43, "AL": 39.71, "AM": 18.86, "AO": 21.29,
            "AP": 13.29, "AQ": 20.71, "AR": 12.43, "AS": 24.86, "AT": 4.0,
            "AU": 12.43, "AV": 24.86,
        },
        "hidden": [
            "AA", "AD", "AE", "AF", "AJ", "AK", "AL", "AM", "AO", "AQ",
            "AR", "AS", "AT", "AU", "AV", "F", "K", "L", "M", "P", "U", "V", "W", "X", "Y", "Z",
        ],
    },
}

YELLOW_HEADER_COLS = {1, 2, 3, 4, 5, 7, 8, 9, 10}  # A1:E1, G1:J1

# Additional columns to hide on all sheets (matched by header name)
EXTRA_HIDDEN_HEADERS = {
    "Sub Status",
    "User Inserted",
    "Complaint",
    "Assign Technician",
    "Collection/Delivery Status",
    "Customer Preferred Date",
    "Customer Preferred Time",
    "Part Requisition Status",
    "Part Requisition Number",
}


def _build_header_index(ws) -> dict[str, int]:
    """Map stripped header text -> 1-based column index."""
    idx: dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(1, c).value
        if val is not None:
            key = str(val).strip()
            if key not in idx:
                idx[key] = c
    return idx


def _norm_text(val) -> str:
    return "" if val is None else str(val).strip()


def format_excel(
    input_path: str | Path,
    output_path: str | Path,
    apply_pm_city_filter: bool = False,
    pm_cities: list[str] | None = None,
    apply_borders: bool = True,
    apply_wrap_text: bool = True,
    row_height: float = 30.0,
    log: Callable[[str], None] | None = None,
) -> dict:
    """Format input_path Excel file and save formatted workbook to output_path."""
    inp = Path(input_path)
    out = Path(output_path)

    if not inp.exists():
        raise FileNotFoundError(f"Input file not found: {inp}")

    if log:
        log(f"Loading workbook: {inp.name} ...")

    wb_in = openpyxl.load_workbook(str(inp), data_only=False)
    src_sheet_name = "Sheet0" if "Sheet0" in wb_in.sheetnames else wb_in.sheetnames[0]
    ws_in = wb_in[src_sheet_name]

    if log:
        log(f"Using sheet '{src_sheet_name}' ({ws_in.max_row - 1} data rows, {ws_in.max_column} columns).")

    header_idx = _build_header_index(ws_in)

    # Resolve source column indices for all 55 output columns
    dest_spec: list[tuple[str, int | None]] = []
    missing_headers: list[str] = []

    for h in EXPECTED_FRONT_HEADERS:
        if h is None:
            dest_spec.append(("SFA", None))
        elif h in header_idx:
            dest_spec.append((h, header_idx[h]))
        else:
            missing_headers.append(h)

    for h in EXPECTED_TAIL_HEADERS:
        if h in header_idx:
            dest_spec.append((h, header_idx[h]))
        else:
            missing_headers.append(h)

    if missing_headers:
        raise ValueError(
            "Required column(s) missing in input Excel:\n- " + "\n- ".join(missing_headers)
        )

    max_row = ws_in.max_row
    total_cols = len(dest_spec)
    last_col_letter = get_column_letter(total_cols)

    # Collect unique IDs by prefix
    sr_col = header_idx["SR or WO"]
    all_srs = [ws_in.cell(r, sr_col).value for r in range(2, max_row + 1)]
    io_ids = sorted(set(str(v) for v in all_srs if v is not None and str(v).startswith("IO")))
    wo_ids = sorted(set(str(v) for v in all_srs if v is not None and str(v).startswith("WO")))
    pm_ids = sorted(set(str(v) for v in all_srs if v is not None and str(v).startswith("PM")))

    active_pm_cities = pm_cities if pm_cities is not None else DEFAULT_PM_CITIES
    pm_city_set = set(active_pm_cities)

    def match_io(vals: list) -> bool:
        return _norm_text(vals[0]).startswith("IO")

    def match_wo(vals: list) -> bool:
        return (
            _norm_text(vals[0]).startswith("WO")
            and _norm_text(vals[3]) == "OPEN FIELD REPAIR STATUS"
            and _norm_text(vals[4]) == "OPEN SERVICE REQUEST"
        )

    def match_pm(vals: list) -> bool:
        ok = (
            _norm_text(vals[0]).startswith("PM")
            and _norm_text(vals[3]) == "OPEN FIELD REPAIR STATUS"
            and _norm_text(vals[4]) in ("OPEN SERVICE REQUEST", "POSTPONE")
        )
        if ok and apply_pm_city_filter:
            return _norm_text(vals[8]) in pm_city_set
        return ok

    pm_filters: list[tuple[int, list[str]]] = [
        (0, pm_ids),
        (3, ["OPEN FIELD REPAIR STATUS"]),
        (4, ["OPEN SERVICE REQUEST", "POSTPONE"]),
    ]
    if apply_pm_city_filter:
        pm_filters.append((8, list(active_pm_cities)))

    sheet_defs = [
        ("IO", [(0, io_ids)], match_io),
        (
            "WO",
            [
                (0, wo_ids),
                (3, ["OPEN FIELD REPAIR STATUS"]),
                (4, ["OPEN SERVICE REQUEST"]),
            ],
            match_wo,
        ),
        ("PM", pm_filters, match_pm),
    ]

    # Cache all source rows once for speed
    src_rows: list[list[tuple[object, str]]] = []
    for r in range(2, max_row + 1):
        row_data: list[tuple[object, str]] = []
        for _, src_c in dest_spec:
            if src_c is None:
                row_data.append((None, ""))
            else:
                cell = ws_in.cell(r, src_c)
                row_data.append((cell.value, cell.number_format or ""))
        src_rows.append(row_data)

    wb_out = openpyxl.Workbook()
    default_ws = wb_out.active

    yellow_fill = PatternFill(fill_type="solid", start_color="FFFFFF00", end_color="FFFFFF00")
    header_font = Font(name="Arial", size=10, bold=True, color="FF000000")
    data_font = Font(name="Arial", size=10, bold=False, color="FF000000")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=apply_wrap_text)
    data_align = Alignment(horizontal="center", vertical="center", wrap_text=apply_wrap_text)
    thin_side = Side(style="thin", color="FF000000")
    all_borders = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    summary = {
        "input_file": str(inp),
        "output_file": str(out),
        "source_sheet": src_sheet_name,
        "total_data_rows": max(0, max_row - 1),
        "io_total": len(io_ids),
        "wo_total": len(wo_ids),
        "pm_total": len(pm_ids),
        "visible": {},
    }

    for sheet_name, filter_specs, row_match in sheet_defs:
        if log:
            log(f"Building sheet '{sheet_name}' ...")

        ws = wb_out.create_sheet(title=sheet_name)
        layout = SHEET_LAYOUTS[sheet_name]
        hidden_set = set(layout["hidden"])

        for c in range(1, total_cols + 1):
            col_l = get_column_letter(c)
            hdr_name = dest_spec[c - 1][0]
            if col_l in layout["widths"]:
                ws.column_dimensions[col_l].width = layout["widths"][col_l]
            if col_l in hidden_set or hdr_name in EXTRA_HIDDEN_HEADERS:
                ws.column_dimensions[col_l].hidden = True

        # Header row
        ws.row_dimensions[1].height = row_height
        for dst_c, (hdr_name, _) in enumerate(dest_spec, start=1):
            cell = ws.cell(1, dst_c, value=hdr_name)
            cell.font = copy(header_font)
            cell.alignment = copy(header_align)
            if apply_borders:
                cell.border = copy(all_borders)
            if dst_c in YELLOW_HEADER_COLS:
                cell.fill = copy(yellow_fill)

        # Data rows
        vis_count = 0
        for idx_row, row_data in enumerate(src_rows, start=2):
            row_vals = []
            for dst_c, (val, num_fmt) in enumerate(row_data, start=1):
                cell = ws.cell(idx_row, dst_c, value=val)
                if num_fmt:
                    cell.number_format = num_fmt
                cell.font = copy(data_font)
                cell.alignment = copy(data_align)
                if apply_borders:
                    cell.border = copy(all_borders)
                row_vals.append(val)
            ws.row_dimensions[idx_row].height = row_height
            if row_match(row_vals):
                ws.row_dimensions[idx_row].hidden = False
                vis_count += 1
            else:
                ws.row_dimensions[idx_row].hidden = True

        ws.freeze_panes = layout["freeze"]

        # AutoFilter
        ws.auto_filter.ref = f"A1:{last_col_letter}{max_row}"
        for col_id, values in filter_specs:
            if values:
                fc = FilterColumn(colId=col_id)
                fc.filters = Filters(filter=values)
                ws.auto_filter.filterColumn.append(fc)

        summary["visible"][sheet_name] = vis_count
        if log:
            log(f"  '{sheet_name}' ready: {vis_count} visible row(s).")

    wb_out.remove(default_ws)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb_out.save(str(out))

    if log:
        log(f"Done! Saved: {out}")

    return summary


def inspect_template(template_path: str | Path) -> dict:
    """Return a concise summary of sheets, columns, hidden cols, freeze panes, and filters."""
    tpl = Path(template_path)
    if not tpl.exists():
        raise FileNotFoundError(f"Template file not found: {tpl}")
    wb = openpyxl.load_workbook(str(tpl), data_only=False)
    sheets_info = []
    for name in wb.sheetnames:
        ws = wb[name]
        hidden_cols = [c for c, d in ws.column_dimensions.items() if d.hidden]
        filter_count = len(ws.auto_filter.filterColumn) if ws.auto_filter else 0
        sheets_info.append({
            "name": name,
            "cols": ws.max_column,
            "hidden_cols": len(hidden_cols),
            "freeze": ws.freeze_panes or "None",
            "filter_cols": filter_count,
        })
    return {"file": tpl.name, "sheets": sheets_info}


def _detect_id_prefix(values: list[str]) -> str | None:
    """If filter values look like a large list of prefixed IDs (e.g. IO..., WO..., PM...), return the prefix."""
    if not values or len(values) < 5:
        return None
    prefixes = {v[:2] for v in values if len(v) >= 6 and v[:2].isalpha() and v[2:].replace("_", "").isdigit()}
    if len(prefixes) == 1 and len(values) == sum(1 for v in values if v.startswith(next(iter(prefixes)))):
        return next(iter(prefixes))
    return None


def format_with_template(
    input_path: str | Path,
    template_path: str | Path,
    output_path: str | Path,
    apply_borders: bool = True,
    apply_wrap_text: bool = True,
    row_height: float = 30.0,
    log: Callable[[str], None] | None = None,
) -> dict:
    """Format ANY input Excel file to match ANY reference template Excel file.

    Copies per sheet from template:
    - Sheet names
    - Column order & header labels (matched by header name against input file; unmatched cols stay blank)
    - Header fill/font/alignment colors
    - Column widths & hidden columns
    - Freeze panes
    - AutoFilter criteria (ID-prefix lists are refreshed dynamically from the input file!)
    - Applies borders, wrap text, and row height without modifying any input data values.
    """
    inp = Path(input_path)
    tpl = Path(template_path)
    out = Path(output_path)

    if not inp.exists():
        raise FileNotFoundError(f"Input file not found: {inp}")
    if not tpl.exists():
        raise FileNotFoundError(f"Template file not found: {tpl}")

    if log:
        log(f"Loading input: {inp.name} ...")
    wb_in = openpyxl.load_workbook(str(inp), data_only=False)
    src_sheet_name = "Sheet0" if "Sheet0" in wb_in.sheetnames else wb_in.sheetnames[0]
    ws_in = wb_in[src_sheet_name]
    header_idx = _build_header_index(ws_in)
    max_row = ws_in.max_row

    if log:
        log(f"Using source sheet '{src_sheet_name}' ({max_row - 1} data rows, {ws_in.max_column} columns).")
        log(f"Loading template: {tpl.name} ...")

    wb_tpl = openpyxl.load_workbook(str(tpl), data_only=False)
    wb_out = openpyxl.Workbook()
    default_ws = wb_out.active

    thin_side = Side(style="thin", color="FF000000")
    all_borders = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    data_font = Font(name="Arial", size=10, bold=False, color="FF000000")
    data_align = Alignment(horizontal="center", vertical="center", wrap_text=apply_wrap_text)

    summary = {
        "input_file": str(inp),
        "template_file": str(tpl),
        "output_file": str(out),
        "source_sheet": src_sheet_name,
        "total_data_rows": max(0, max_row - 1),
        "visible": {},
    }

    for sheet_name in wb_tpl.sheetnames:
        if log:
            log(f"Applying template sheet '{sheet_name}' ...")
        ws_tpl = wb_tpl[sheet_name]
        ws_out = wb_out.create_sheet(title=sheet_name)
        total_cols = ws_tpl.max_column
        last_col_letter = get_column_letter(total_cols)

        # Resolve headers: template col (1-based) -> (header_label, input_col or None)
        dest_spec: list[tuple[str | None, int | None]] = []
        matched = 0
        for c in range(1, total_cols + 1):
            raw_h = ws_tpl.cell(1, c).value
            key = _norm_text(raw_h)
            if key and key in header_idx:
                dest_spec.append((raw_h, header_idx[key]))
                matched += 1
            else:
                dest_spec.append((raw_h, None))

        if log:
            log(f"  Matched {matched}/{total_cols} column(s) by header name.")

        # Copy column widths & hidden state
        for c in range(1, total_cols + 1):
            col_l = get_column_letter(c)
            tpl_dim = ws_tpl.column_dimensions.get(col_l)
            if tpl_dim:
                if tpl_dim.width is not None:
                    ws_out.column_dimensions[col_l].width = tpl_dim.width
                if tpl_dim.hidden:
                    ws_out.column_dimensions[col_l].hidden = True

        # Copy header row with template styles
        ws_out.row_dimensions[1].height = row_height
        for c in range(1, total_cols + 1):
            src_hdr = ws_tpl.cell(1, c)
            dst_hdr = ws_out.cell(1, c, value=src_hdr.value)
            if src_hdr.has_style:
                dst_hdr.font = copy(src_hdr.font)
                dst_hdr.fill = copy(src_hdr.fill)
                dst_hdr.alignment = Alignment(
                    horizontal=src_hdr.alignment.horizontal or "center",
                    vertical=src_hdr.alignment.vertical or "center",
                    wrap_text=apply_wrap_text,
                )
            else:
                dst_hdr.font = Font(name="Arial", size=10, bold=True)
                dst_hdr.alignment = Alignment(horizontal="center", vertical="center", wrap_text=apply_wrap_text)
            if apply_borders:
                dst_hdr.border = copy(all_borders)

        # Build dynamic filter specs from template autoFilter
        resolved_filters: list[tuple[int, list[str]]] = []
        if ws_tpl.auto_filter and ws_tpl.auto_filter.filterColumn:
            for fc in ws_tpl.auto_filter.filterColumn:
                if not fc.filters or not fc.filters.filter:
                    continue
                col_id = fc.colId
                if col_id < 0 or col_id >= total_cols:
                    continue
                tpl_vals = [str(v) for v in fc.filters.filter]
                pfx = _detect_id_prefix(tpl_vals)
                src_col_for_filter = dest_spec[col_id][1]
                if pfx and src_col_for_filter is not None:
                    # Refresh ID list dynamically from the NEW input data!
                    new_vals = sorted(
                        set(
                            str(ws_in.cell(r, src_col_for_filter).value)
                            for r in range(2, max_row + 1)
                            if ws_in.cell(r, src_col_for_filter).value is not None
                            and str(ws_in.cell(r, src_col_for_filter).value).startswith(pfx)
                        )
                    )
                    if new_vals:
                        resolved_filters.append((col_id, new_vals))
                else:
                    resolved_filters.append((col_id, tpl_vals))

        # Write data rows and evaluate filter visibility
        vis_count = 0
        for r in range(2, max_row + 1):
            row_vals: list[object] = []
            for dst_c, (_, src_c) in enumerate(dest_spec, start=1):
                dst_cell = ws_out.cell(r, dst_c)
                if src_c is not None:
                    src_cell = ws_in.cell(r, src_c)
                    dst_cell.value = src_cell.value
                    if src_cell.number_format:
                        dst_cell.number_format = src_cell.number_format
                    row_vals.append(src_cell.value)
                else:
                    dst_cell.value = None
                    row_vals.append(None)
                dst_cell.font = copy(data_font)
                dst_cell.alignment = copy(data_align)
                if apply_borders:
                    dst_cell.border = copy(all_borders)
            ws_out.row_dimensions[r].height = row_height

            visible = True
            for col_id, allowed in resolved_filters:
                allowed_set = set(allowed)
                if _norm_text(row_vals[col_id]) not in allowed_set:
                    visible = False
                    break
            ws_out.row_dimensions[r].hidden = not visible
            if visible:
                vis_count += 1

        if ws_tpl.freeze_panes:
            ws_out.freeze_panes = ws_tpl.freeze_panes

        if ws_tpl.auto_filter and ws_tpl.auto_filter.ref:
            ws_out.auto_filter.ref = f"A1:{last_col_letter}{max_row}"
            for col_id, values in resolved_filters:
                if values:
                    fc = FilterColumn(colId=col_id)
                    fc.filters = Filters(filter=values)
                    ws_out.auto_filter.filterColumn.append(fc)

        summary["visible"][sheet_name] = vis_count
        if log:
            log(f"  '{sheet_name}' ready: {vis_count} visible row(s).")

    wb_out.remove(default_ws)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb_out.save(str(out))

    if log:
        log(f"Done! Saved: {out}")

    return summary

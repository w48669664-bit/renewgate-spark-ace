"""Polished 5-sheet Excel writer with OOXML <v> formula cache injection."""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

EXCEL_EPOCH = dt.date(1899, 12, 30)

# Dark-pine editorial palette.
_PINE = "14362B"
_PINE_MID = "1F5140"
_SLATE = "334155"
_ZEBRA = "F2F7F4"
_WHITE = "FFFFFF"
_BORDER_COLOR = "CBD5E1"

_TIER_STYLES = {
    "ACTION_NOW": ("FEF3C7", "92400E"),
    "WINDOW_SOON": ("DBEAFE", "1E40AF"),
    "NO_AUTO_RENEW": ("F1F5F9", "334155"),
    "TERMINATED": ("DCFCE7", "166534"),
    "CONFLICT_HOLD": ("FEE2E2", "991B1B"),
}

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_X14AC_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"

ET.register_namespace("", _MAIN_NS)
ET.register_namespace("r", _REL_NS)
ET.register_namespace("mc", _MC_NS)
ET.register_namespace("x14ac", _X14AC_NS)


def _clean_xml_text(value: Any) -> str:
    if value is None:
        return ""
    return _ILLEGAL_XML_RE.sub("", str(value))


def _excel_serial(d: dt.date) -> int:
    return (d - EXCEL_EPOCH).days


def _thin_border() -> Border:
    side = Side(style="thin", color=_BORDER_COLOR)
    return Border(left=side, right=side, top=side, bottom=side)


def _style_header_row(ws, row: int, num_cols: int, fill_hex: str = _PINE, height: int = 28) -> None:
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", size=10, bold=True, color=_WHITE)
    border = _thin_border()
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill
        cell.font = font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height


def _set_formula_cached(
    ws,
    cache_map: dict[str, dict[str, Any]],
    sheet_name: str,
    coord: str,
    formula: str,
    cached_value: Any,
    num_fmt: str | None = None,
) -> Any:
    cell = ws[coord]
    cell.value = formula
    if num_fmt:
        cell.number_format = num_fmt
    cache_map.setdefault(sheet_name, {})[coord] = cached_value
    return cell


def _inject_cached_values_into_xlsx(xlsx_path: Path, cache_map: dict[str, dict[str, Any]]) -> None:
    """Post-process worksheet XML so every <f> formula cell carries its exact precomputed <v>."""
    tmp_path = xlsx_path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))

        rid_to_target: dict[str, str] = {}
        for rel in rels_xml:
            rid = rel.attrib.get("Id")
            target = (rel.attrib.get("Target") or "").lstrip("/")
            if not target.startswith("xl/"):
                target = f"xl/{target}"
            if rid:
                rid_to_target[rid] = target

        target_to_sheet: dict[str, str] = {}
        for sheet in wb_xml.findall(f".//{{{_MAIN_NS}}}sheet"):
            name = sheet.attrib.get("name", "")
            rid = sheet.attrib.get(f"{{{_REL_NS}}}id", "")
            if rid in rid_to_target:
                target_to_sheet[rid_to_target[rid]] = name

        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                sheet_name = target_to_sheet.get(item.filename)
                sheet_cache = cache_map.get(sheet_name) if sheet_name else None
                if sheet_cache:
                    root = ET.fromstring(raw)
                    for c_el in root.findall(f".//{{{_MAIN_NS}}}c"):
                        ref = c_el.attrib.get("r", "")
                        if ref not in sheet_cache:
                            continue
                        f_el = c_el.find(f"{{{_MAIN_NS}}}f")
                        if f_el is None:
                            continue
                        cached = sheet_cache[ref]
                        existing_v = c_el.find(f"{{{_MAIN_NS}}}v")
                        if existing_v is not None:
                            c_el.remove(existing_v)
                        v_el = ET.SubElement(c_el, f"{{{_MAIN_NS}}}v")
                        if isinstance(cached, bool):
                            c_el.attrib["t"] = "b"
                            v_el.text = "1" if cached else "0"
                        elif isinstance(cached, (dt.date, dt.datetime)):
                            d_val = cached.date() if isinstance(cached, dt.datetime) else cached
                            if "t" in c_el.attrib:
                                del c_el.attrib["t"]
                            v_el.text = str(_excel_serial(d_val))
                        elif isinstance(cached, (int, float)):
                            if "t" in c_el.attrib:
                                del c_el.attrib["t"]
                            v_el.text = str(int(cached)) if isinstance(cached, int) else f"{cached:.2f}".rstrip("0").rstrip(".") if cached != int(cached) else str(int(cached))
                        else:
                            c_el.attrib["t"] = "str"
                            v_el.text = _clean_xml_text(cached)
                    raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, raw)

    tmp_path.replace(xlsx_path)


def build_renewal_workbook(audit_result: dict[str, Any], output_path: Path) -> dict[str, Any]:
    """Generate the 5-sheet Renewal Audit workbook with live formulas and <v> cached values."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    cache_map: dict[str, dict[str, Any]] = {}
    records: list[dict[str, Any]] = audit_result["records"]
    n_rows = len(records)
    last_row = 1 + n_rows  # Row 1 = headers, rows 2..last_row = contracts.
    as_of_date = dt.date.fromisoformat(audit_result["as_of_date"])

    border = _thin_border()
    zebra_fill = PatternFill("solid", fgColor=_ZEBRA)
    title_fill = PatternFill("solid", fgColor=_PINE)
    section_fill = PatternFill("solid", fgColor=_PINE_MID)
    kpi_bg = PatternFill("solid", fgColor="F8FAFC")

    # ------------------------------------------------------------------
    # Sheet 1: Executive_Summary
    # ------------------------------------------------------------------
    ws_sum = wb.active
    ws_sum.title = "Executive_Summary"
    ws_sum.views.sheetView[0].showGridLines = False

    ws_sum.merge_cells("A1:F1")
    ws_sum["A1"] = "RenewGate · Contract Renewal Audit Executive Summary"
    ws_sum["A1"].fill = title_fill
    ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color=_WHITE)
    ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 34

    # Metadata block (B3 is referenced by Renewal_Audit_Queue Days_To_Notice formulas).
    meta_rows = [
        (3, "As-Of Date", as_of_date, "yyyy-mm-dd"),
        (4, "Portfolio Contracts", n_rows, "#,##0"),
        (5, "Extraction Mode", audit_result.get("extraction_mode", "unknown"), None),
        (6, "LLM Called", "YES" if audit_result.get("llm_called") else "NO", None),
        (7, "Currency Policy", "USD & CNY Strictly Isolated (Never Combined)", None),
    ]
    for r, label, val, fmt in meta_rows:
        ws_sum[f"A{r}"] = label
        ws_sum[f"A{r}"].font = Font(name="Calibri", size=10, bold=True, color=_SLATE)
        ws_sum[f"A{r}"].fill = kpi_bg
        ws_sum[f"A{r}"].border = border
        ws_sum[f"B{r}"] = val
        ws_sum[f"B{r}"].font = Font(name="Calibri", size=10, bold=(r == 3), color=_PINE)
        ws_sum[f"B{r}"].border = border
        ws_sum[f"B{r}"].alignment = Alignment(horizontal="left" if isinstance(val, str) else "right", vertical="center")
        if fmt:
            ws_sum[f"B{r}"].number_format = fmt
        ws_sum.row_dimensions[r].height = 20

    # Right-side Governance & Hygiene block.
    ws_sum["D3"] = "Governance & Audit Check"
    ws_sum["E3"] = "Count"
    _style_header_row(ws_sum, 3, 5, fill_hex=_PINE_MID, height=22)
    # Restore A3:B3 meta styling after header helper touched A3:E3.
    ws_sum["A3"].fill = kpi_bg
    ws_sum["A3"].font = Font(name="Calibri", size=10, bold=True, color=_SLATE)
    ws_sum["A3"].alignment = Alignment(horizontal="left", vertical="center")
    ws_sum["B3"].fill = PatternFill("solid", fgColor=_WHITE)
    ws_sum["B3"].font = Font(name="Calibri", size=10, bold=True, color=_PINE)
    ws_sum["B3"].alignment = Alignment(horizontal="right", vertical="center")
    ws_sum["C3"].fill = PatternFill(fill_type=None)
    ws_sum["C3"].border = Border()

    hr_count = len(audit_result["human_review_queue"])
    add_count = len(audit_result["addendum_diff_log"])
    red_count = len(audit_result["redaction_audit"])
    pii_leaks = int(audit_result["pii_leaks_found"])
    gov_rows = [
        (4, "Mandatory Human Review Items", f"=COUNTIF(Renewal_Audit_Queue!U2:U{last_row},\"YES\")", hr_count, "#,##0"),
        (5, "Addendum / Draft / Drift Entries", f"=COUNTA(Addendum_Diff_Log!A2:A{max(2, 1 + add_count)})", add_count, "#,##0"),
        (6, "PII Entities Redacted", f"=COUNTA(Redaction_Audit!A2:A{max(2, 1 + red_count)})", red_count, "#,##0"),
        (7, "PII Leaks Detected in Handoff", f"=COUNTIF(Redaction_Audit!J2:J{max(2, 1 + red_count)},\"FAIL\")", pii_leaks, "#,##0"),
    ]
    for r, label, formula, cached, fmt in gov_rows:
        ws_sum[f"D{r}"] = label
        ws_sum[f"D{r}"].font = Font(name="Calibri", size=10, color=_SLATE)
        ws_sum[f"D{r}"].fill = kpi_bg
        ws_sum[f"D{r}"].border = border
        c = _set_formula_cached(ws_sum, cache_map, "Executive_Summary", f"E{r}", formula, cached, fmt)
        c.font = Font(name="Calibri", size=10, bold=True, color=_PINE if r != 7 or cached == 0 else "991B1B")
        c.border = border
        c.alignment = Alignment(horizontal="right", vertical="center")

    # Portfolio Tier Breakdown Table (Rows 9..15)
    ws_sum.merge_cells("A9:F9")
    ws_sum["A9"] = "Portfolio Tier Breakdown (Counts — Currency Agnostic)"
    ws_sum["A9"].fill = section_fill
    ws_sum["A9"].font = Font(name="Calibri", size=11, bold=True, color=_WHITE)
    ws_sum["A9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[9].height = 24

    tier_headers = ["Tier", "Contract Count", "USD Count", "CNY Count", "Needs Human Review", "Policy Action"]
    for idx, h in enumerate(tier_headers, start=1):
        ws_sum.cell(row=10, column=idx, value=h)
    _style_header_row(ws_sum, 10, 6, fill_hex=_PINE, height=22)

    tier_notes = {
        "ACTION_NOW": "Deadline <= 14d; mandatory sign-off",
        "WINDOW_SOON": "Deadline 15-45d; monitor & schedule review",
        "NO_AUTO_RENEW": "Explicit opt-in or revoked; verify expiry",
        "TERMINATED": "Validly terminated; $0/¥0 renewal liability",
        "CONFLICT_HOLD": "Fail-closed hold; legal/finance escalation",
    }
    tier_order = ["ACTION_NOW", "WINDOW_SOON", "NO_AUTO_RENEW", "TERMINATED", "CONFLICT_HOLD"]
    for offset, tier in enumerate(tier_order):
        r = 11 + offset
        bg_hex, fg_hex = _TIER_STYLES[tier]
        t_cell = ws_sum.cell(row=r, column=1, value=tier)
        t_cell.fill = PatternFill("solid", fgColor=bg_hex)
        t_cell.font = Font(name="Calibri", size=10, bold=True, color=fg_hex)
        t_cell.border = border
        t_cell.alignment = Alignment(horizontal="center", vertical="center")

        cnt = sum(1 for x in records if x["tier"] == tier)
        usd_cnt = sum(1 for x in records if x["tier"] == tier and x["currency"] == "USD")
        cny_cnt = sum(1 for x in records if x["tier"] == tier and x["currency"] == "CNY")
        rev_cnt = sum(1 for x in records if x["tier"] == tier and x["needs_human_review"])

        for col_letter, formula, cached in (
            ("B", f'=COUNTIF(Renewal_Audit_Queue!D2:D{last_row},"{tier}")', cnt),
            ("C", f'=COUNTIFS(Renewal_Audit_Queue!D2:D{last_row},"{tier}",Renewal_Audit_Queue!H2:H{last_row},"USD")', usd_cnt),
            ("D", f'=COUNTIFS(Renewal_Audit_Queue!D2:D{last_row},"{tier}",Renewal_Audit_Queue!H2:H{last_row},"CNY")', cny_cnt),
            ("E", f'=COUNTIFS(Renewal_Audit_Queue!D2:D{last_row},"{tier}",Renewal_Audit_Queue!U2:U{last_row},"YES")', rev_cnt),
        ):
            cell = _set_formula_cached(ws_sum, cache_map, "Executive_Summary", f"{col_letter}{r}", formula, cached, "#,##0")
            cell.border = border
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = Alignment(horizontal="right", vertical="center")

        note_cell = ws_sum.cell(row=r, column=6, value=tier_notes[tier])
        note_cell.border = border
        note_cell.font = Font(name="Calibri", size=9.5, color=_SLATE)
        note_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws_sum.row_dimensions[r].height = 20

    # Total row for COUNTS ONLY (never sums USD + CNY).
    ws_sum["A16"] = "Total Contracts"
    ws_sum["A16"].font = Font(name="Calibri", size=10, bold=True, color=_PINE)
    ws_sum["A16"].fill = zebra_fill
    ws_sum["A16"].border = border
    for col_letter, cached in (
        ("B", n_rows),
        ("C", sum(1 for x in records if x["currency"] == "USD")),
        ("D", sum(1 for x in records if x["currency"] == "CNY")),
        ("E", hr_count),
    ):
        cell = _set_formula_cached(ws_sum, cache_map, "Executive_Summary", f"{col_letter}16", f"=SUM({col_letter}11:{col_letter}15)", cached, "#,##0")
        cell.font = Font(name="Calibri", size=10, bold=True, color=_PINE)
        cell.fill = zebra_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="right", vertical="center")
    ws_sum["F16"] = "Counts only — no currency mixing"
    ws_sum["F16"].font = Font(name="Calibri", size=9, italic=True, color=_SLATE)
    ws_sum["F16"].fill = zebra_fill
    ws_sum["F16"].border = border
    ws_sum.row_dimensions[16].height = 21

    # Strictly Separated USD Financial Summary (Rows 18..22)
    ws_sum.merge_cells("A18:F18")
    ws_sum["A18"] = "USD Financial Exposure (Strictly Isolated — USD Only)"
    ws_sum["A18"].fill = section_fill
    ws_sum["A18"].font = Font(name="Calibri", size=11, bold=True, color=_WHITE)
    ws_sum["A18"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[18].height = 24

    fin_headers = ["Metric", "All USD Contracts", "ACTION_NOW (USD)", "WINDOW_SOON (USD)", "CONFLICT_HOLD (USD)", "Unit"]
    for idx, h in enumerate(fin_headers, start=1):
        ws_sum.cell(row=19, column=idx, value=h)
    _style_header_row(ws_sum, 19, 6, fill_hex=_PINE, height=22)

    usd_fmt = '"$"#,##0.00'
    for offset, (label, col_src, field) in enumerate(
        (
            ("Annualized Amount (USD)", "K", "annualized_amount"),
            ("Post-Renewal Annual Cost (USD)", "P", "post_renewal_annual_cost"),
            ("Multi-Year Lock-in Exposure (USD)", "R", "multiyear_lockin_exposure"),
        )
    ):
        r = 20 + offset
        ws_sum.cell(row=r, column=1, value=label).font = Font(name="Calibri", size=10, bold=True, color=_SLATE)
        ws_sum.cell(row=r, column=1).border = border
        all_v = round(sum(x[field] for x in records if x["currency"] == "USD"), 2)
        act_v = round(sum(x[field] for x in records if x["currency"] == "USD" and x["tier"] == "ACTION_NOW"), 2)
        win_v = round(sum(x[field] for x in records if x["currency"] == "USD" and x["tier"] == "WINDOW_SOON"), 2)
        hld_v = round(sum(x[field] for x in records if x["currency"] == "USD" and x["tier"] == "CONFLICT_HOLD"), 2)
        specs = [
            ("B", f'=SUMIFS(Renewal_Audit_Queue!{col_src}2:{col_src}{last_row},Renewal_Audit_Queue!H2:H{last_row},"USD")', all_v),
            ("C", f'=SUMIFS(Renewal_Audit_Queue!{col_src}2:{col_src}{last_row},Renewal_Audit_Queue!H2:H{last_row},"USD",Renewal_Audit_Queue!D2:D{last_row},"ACTION_NOW")', act_v),
            ("D", f'=SUMIFS(Renewal_Audit_Queue!{col_src}2:{col_src}{last_row},Renewal_Audit_Queue!H2:H{last_row},"USD",Renewal_Audit_Queue!D2:D{last_row},"WINDOW_SOON")', win_v),
            ("E", f'=SUMIFS(Renewal_Audit_Queue!{col_src}2:{col_src}{last_row},Renewal_Audit_Queue!H2:H{last_row},"USD",Renewal_Audit_Queue!D2:D{last_row},"CONFLICT_HOLD")', hld_v),
        ]
        for col_letter, formula, cached in specs:
            c = _set_formula_cached(ws_sum, cache_map, "Executive_Summary", f"{col_letter}{r}", formula, cached, usd_fmt)
            c.border = border
            c.font = Font(name="Calibri", size=10)
            c.alignment = Alignment(horizontal="right", vertical="center")
        u = ws_sum.cell(row=r, column=6, value="USD")
        u.border = border
        u.alignment = Alignment(horizontal="center", vertical="center")
        u.font = Font(name="Calibri", size=9.5, bold=True, color=_PINE)
        ws_sum.row_dimensions[r].height = 20

    # Strictly Separated CNY Financial Summary (Rows 24..28)
    ws_sum.merge_cells("A24:F24")
    ws_sum["A24"] = "CNY Financial Exposure (Strictly Isolated — CNY Only)"
    ws_sum["A24"].fill = section_fill
    ws_sum["A24"].font = Font(name="Calibri", size=11, bold=True, color=_WHITE)
    ws_sum["A24"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[24].height = 24

    fin_headers_cny = ["Metric", "All CNY Contracts", "ACTION_NOW (CNY)", "WINDOW_SOON (CNY)", "CONFLICT_HOLD (CNY)", "Unit"]
    for idx, h in enumerate(fin_headers_cny, start=1):
        ws_sum.cell(row=25, column=idx, value=h)
    _style_header_row(ws_sum, 25, 6, fill_hex=_PINE, height=22)

    cny_fmt = '"¥"#,##0.00'
    for offset, (label, col_src, field) in enumerate(
        (
            ("Annualized Amount (CNY)", "K", "annualized_amount"),
            ("Post-Renewal Annual Cost (CNY)", "P", "post_renewal_annual_cost"),
            ("Multi-Year Lock-in Exposure (CNY)", "R", "multiyear_lockin_exposure"),
        )
    ):
        r = 26 + offset
        ws_sum.cell(row=r, column=1, value=label).font = Font(name="Calibri", size=10, bold=True, color=_SLATE)
        ws_sum.cell(row=r, column=1).border = border
        all_v = round(sum(x[field] for x in records if x["currency"] == "CNY"), 2)
        act_v = round(sum(x[field] for x in records if x["currency"] == "CNY" and x["tier"] == "ACTION_NOW"), 2)
        win_v = round(sum(x[field] for x in records if x["currency"] == "CNY" and x["tier"] == "WINDOW_SOON"), 2)
        hld_v = round(sum(x[field] for x in records if x["currency"] == "CNY" and x["tier"] == "CONFLICT_HOLD"), 2)
        specs = [
            ("B", f'=SUMIFS(Renewal_Audit_Queue!{col_src}2:{col_src}{last_row},Renewal_Audit_Queue!H2:H{last_row},"CNY")', all_v),
            ("C", f'=SUMIFS(Renewal_Audit_Queue!{col_src}2:{col_src}{last_row},Renewal_Audit_Queue!H2:H{last_row},"CNY",Renewal_Audit_Queue!D2:D{last_row},"ACTION_NOW")', act_v),
            ("D", f'=SUMIFS(Renewal_Audit_Queue!{col_src}2:{col_src}{last_row},Renewal_Audit_Queue!H2:H{last_row},"CNY",Renewal_Audit_Queue!D2:D{last_row},"WINDOW_SOON")', win_v),
            ("E", f'=SUMIFS(Renewal_Audit_Queue!{col_src}2:{col_src}{last_row},Renewal_Audit_Queue!H2:H{last_row},"CNY",Renewal_Audit_Queue!D2:D{last_row},"CONFLICT_HOLD")', hld_v),
        ]
        for col_letter, formula, cached in specs:
            c = _set_formula_cached(ws_sum, cache_map, "Executive_Summary", f"{col_letter}{r}", formula, cached, cny_fmt)
            c.border = border
            c.font = Font(name="Calibri", size=10)
            c.alignment = Alignment(horizontal="right", vertical="center")
        u = ws_sum.cell(row=r, column=6, value="CNY")
        u.border = border
        u.alignment = Alignment(horizontal="center", vertical="center")
        u.font = Font(name="Calibri", size=9.5, bold=True, color=_PINE)
        ws_sum.row_dimensions[r].height = 20

    sum_widths = {"A": 34, "B": 22, "C": 20, "D": 22, "E": 22, "F": 38}
    for col_letter, width in sum_widths.items():
        ws_sum.column_dimensions[col_letter].width = width
    ws_sum.page_setup.orientation = ws_sum.ORIENTATION_LANDSCAPE
    ws_sum.page_setup.fitToWidth = 1

    # ------------------------------------------------------------------
    # Sheet 2: Renewal_Audit_Queue (24 rows, 8 live formulas per row = 192)
    # ------------------------------------------------------------------
    ws_q = wb.create_sheet("Renewal_Audit_Queue")
    q_headers = [
        "Contract_ID",              # A
        "Vendor_Name",              # B
        "Language",                 # C
        "Tier",                     # D
        "Auto_Renew_Type",          # E
        "Term_End_Date",            # F
        "Notice_Days",              # G
        "Currency",                 # H
        "Notice_Deadline",          # I (formula)
        "Days_To_Notice",           # J (formula)
        "Annualized_Amount",        # K (formula)
        "Billing_Amount",           # L
        "Periods_Per_Year",         # M
        "Uplift_Pct",               # N
        "Uplift_Amount",            # O (formula)
        "Post_Renewal_Annual_Cost", # P (formula)
        "Lockin_Months",            # Q
        "MultiYear_Lockin_Exposure",# R (formula)
        "Fee_Schedule_Amount",      # S
        "Fee_Delta",                # T (formula)
        "Needs_Human_Review",       # U (formula)
        "Risk_Flags",               # V
        "Verbatim_Quote",           # W
        "Source_File",              # X
        "Human_Signoff",            # Y (blank)
        "Reviewer_Note",            # Z (blank)
    ]
    for idx, h in enumerate(q_headers, start=1):
        ws_q.cell(row=1, column=idx, value=h)
    _style_header_row(ws_q, 1, len(q_headers), fill_hex=_PINE, height=30)

    for i, rec in enumerate(records):
        r = 2 + i
        fill = zebra_fill if i % 2 == 1 else PatternFill("solid", fgColor=_WHITE)
        money_fmt = usd_fmt if rec["currency"] == "USD" else cny_fmt
        term_end_obj = dt.date.fromisoformat(rec["term_end_date"]) if rec["term_end_date"] else "TBD"
        deadline_obj = dt.date.fromisoformat(rec["notice_deadline"]) if rec["notice_deadline"] else "TBD"
        days_cached = rec["days_to_notice"] if rec["days_to_notice"] is not None else "N/A"
        notice_days_val = rec["notice_days"] if rec["notice_days"] is not None else "TBD"

        ws_q.cell(row=r, column=1, value=rec["contract_id"])
        ws_q.cell(row=r, column=2, value=rec["vendor_name"])
        ws_q.cell(row=r, column=3, value=rec["language"].upper())
        ws_q.cell(row=r, column=4, value=rec["tier"])
        ws_q.cell(row=r, column=5, value=rec["auto_renew_type"])
        f_cell = ws_q.cell(row=r, column=6, value=term_end_obj)
        if isinstance(term_end_obj, dt.date):
            f_cell.number_format = "yyyy-mm-dd"
        ws_q.cell(row=r, column=7, value=notice_days_val)
        ws_q.cell(row=r, column=8, value=rec["currency"])

        # Formulas
        _set_formula_cached(
            ws_q, cache_map, "Renewal_Audit_Queue", f"I{r}",
            f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(G{r})),F{r}-G{r},"TBD")',
            deadline_obj, "yyyy-mm-dd",
        )
        _set_formula_cached(
            ws_q, cache_map, "Renewal_Audit_Queue", f"J{r}",
            f'=IF(ISNUMBER(I{r}),I{r}-Executive_Summary!$B$3,"N/A")',
            days_cached, "#,##0",
        )
        _set_formula_cached(
            ws_q, cache_map, "Renewal_Audit_Queue", f"K{r}",
            f'=IF(D{r}="TERMINATED",0,ROUND(L{r}*M{r},2))',
            rec["annualized_amount"], money_fmt,
        )
        l_cell = ws_q.cell(row=r, column=12, value=rec["billing_amount"])
        l_cell.number_format = money_fmt
        ws_q.cell(row=r, column=13, value=rec["periods_per_year"]).number_format = "#,##0"
        ws_q.cell(row=r, column=14, value=rec["uplift_decimal"]).number_format = "0.0%"

        _set_formula_cached(
            ws_q, cache_map, "Renewal_Audit_Queue", f"O{r}",
            f'=IF(OR(D{r}="TERMINATED",D{r}="NO_AUTO_RENEW",E{r}="AMBIGUOUS"),0,IF(AND(ISNUMBER(K{r}),ISNUMBER(N{r})),ROUND(K{r}*N{r},2),0))',
            rec["uplift_amount"], money_fmt,
        )
        _set_formula_cached(
            ws_q, cache_map, "Renewal_Audit_Queue", f"P{r}",
            f'=IF(OR(D{r}="TERMINATED",D{r}="NO_AUTO_RENEW",E{r}="AMBIGUOUS"),0,ROUND(K{r}+O{r},2))',
            rec["post_renewal_annual_cost"], money_fmt,
        )
        ws_q.cell(row=r, column=17, value=rec["lockin_months"]).number_format = "#,##0"
        _set_formula_cached(
            ws_q, cache_map, "Renewal_Audit_Queue", f"R{r}",
            f'=IF(OR(D{r}="TERMINATED",D{r}="NO_AUTO_RENEW",E{r}="AMBIGUOUS"),0,ROUND(P{r}*Q{r}/12,2))',
            rec["multiyear_lockin_exposure"], money_fmt,
        )
        s_cell = ws_q.cell(row=r, column=19, value=rec["fee_schedule_amount"])
        s_cell.number_format = money_fmt
        _set_formula_cached(
            ws_q, cache_map, "Renewal_Audit_Queue", f"T{r}",
            f"=IF(AND(ISNUMBER(K{r}),ISNUMBER(S{r})),ROUND(K{r}-S{r},2),0)",
            rec["fee_delta"], money_fmt,
        )
        _set_formula_cached(
            ws_q, cache_map, "Renewal_Audit_Queue", f"U{r}",
            f'=IF(OR(D{r}="CONFLICT_HOLD",D{r}="ACTION_NOW"),"YES","NO")',
            "YES" if rec["needs_human_review"] else "NO",
        )
        ws_q.cell(row=r, column=22, value=", ".join(rec["risk_flags"]) if rec["risk_flags"] else "NONE")
        ws_q.cell(row=r, column=23, value=_clean_xml_text(rec["verbatim_quote"]))
        ws_q.cell(row=r, column=24, value=rec["source_file"])
        ws_q.cell(row=r, column=25, value=None)  # Human_Signoff (blank)
        ws_q.cell(row=r, column=26, value=None)  # Reviewer_Note (blank)

        bg_hex, fg_hex = _TIER_STYLES.get(rec["tier"], (_WHITE, _SLATE))
        for col in range(1, len(q_headers) + 1):
            c = ws_q.cell(row=r, column=col)
            c.border = border
            c.font = Font(name="Calibri", size=9.5)
            c.fill = fill
            if col in (1, 3, 5, 6, 7, 8, 9, 10, 13, 17, 21):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col in (11, 12, 14, 15, 16, 18, 19, 20):
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(col in (22, 23)))
        tier_cell = ws_q.cell(row=r, column=4)
        tier_cell.fill = PatternFill("solid", fgColor=bg_hex)
        tier_cell.font = Font(name="Calibri", size=9.5, bold=True, color=fg_hex)
        tier_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws_q.row_dimensions[r].height = 34

    q_widths = {
        "A": 12, "B": 24, "C": 10, "D": 15, "E": 15, "F": 13, "G": 11, "H": 9,
        "I": 14, "J": 13, "K": 16, "L": 15, "M": 12, "N": 10, "O": 14, "P": 17,
        "Q": 12, "R": 18, "S": 16, "T": 14, "U": 13, "V": 26, "W": 46, "X": 26,
        "Y": 16, "Z": 26,
    }
    for col_letter, width in q_widths.items():
        ws_q.column_dimensions[col_letter].width = width
    ws_q.freeze_panes = "E2"
    ws_q.auto_filter.ref = f"A1:Z{last_row}"
    ws_q.page_setup.orientation = ws_q.ORIENTATION_LANDSCAPE

    # ------------------------------------------------------------------
    # Sheet 3: Human_Review_Queue
    # ------------------------------------------------------------------
    ws_hr = wb.create_sheet("Human_Review_Queue")
    hr_headers = [
        "Priority", "Contract_ID", "Vendor_Name", "Tier", "Currency",
        "Annualized_Amount", "Notice_Deadline", "Days_To_Notice",
        "Hold_Or_Risk_Reason", "Required_Action", "Verbatim_Quote",
        "Source_File", "Human_Signoff", "Reviewer_Note",
    ]
    for idx, h in enumerate(hr_headers, start=1):
        ws_hr.cell(row=1, column=idx, value=h)
    _style_header_row(ws_hr, 1, len(hr_headers), fill_hex="7F1D1D", height=28)

    hr_rows = audit_result["human_review_queue"]
    for i, rec in enumerate(hr_rows):
        r = 2 + i
        priority = "P0_LEGAL_HOLD" if rec["tier"] == "CONFLICT_HOLD" else "P1_ACTION_NOW"
        req_action = (
            "Resolve conflict / verify signed document before any renewal action."
            if rec["tier"] == "CONFLICT_HOLD"
            else "Issue written non-renewal or renewal approval prior to notice deadline."
        )
        money_fmt = usd_fmt if rec["currency"] == "USD" else cny_fmt
        deadline_val = dt.date.fromisoformat(rec["notice_deadline"]) if rec["notice_deadline"] else "TBD"
        days_val = rec["days_to_notice"] if rec["days_to_notice"] is not None else "N/A"
        vals = [
            priority, rec["contract_id"], rec["vendor_name"], rec["tier"], rec["currency"],
            rec["annualized_amount"], deadline_val, days_val,
            " | ".join(rec["hold_reasons"]), req_action, _clean_xml_text(rec["verbatim_quote"]),
            rec["source_file"], None, None,
        ]
        fill = zebra_fill if i % 2 == 1 else PatternFill("solid", fgColor=_WHITE)
        for col, v in enumerate(vals, start=1):
            c = ws_hr.cell(row=r, column=col, value=v)
            c.border = border
            c.fill = fill
            c.font = Font(name="Calibri", size=9.5)
            if col == 6:
                c.number_format = money_fmt
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col == 7 and isinstance(v, dt.date):
                c.number_format = "yyyy-mm-dd"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col in (1, 2, 4, 5, 7, 8):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(col in (9, 10, 11)))
        bg_hex, fg_hex = _TIER_STYLES[rec["tier"]]
        ws_hr.cell(row=r, column=4).fill = PatternFill("solid", fgColor=bg_hex)
        ws_hr.cell(row=r, column=4).font = Font(name="Calibri", size=9.5, bold=True, color=fg_hex)
        ws_hr.row_dimensions[r].height = 42

    hr_widths = {
        "A": 16, "B": 12, "C": 24, "D": 15, "E": 9, "F": 16, "G": 14,
        "H": 13, "I": 44, "J": 34, "K": 44, "L": 26, "M": 16, "N": 26,
    }
    for col_letter, width in hr_widths.items():
        ws_hr.column_dimensions[col_letter].width = width
    ws_hr.freeze_panes = "D2"
    ws_hr.auto_filter.ref = f"A1:N{max(2, 1 + len(hr_rows))}"

    # ------------------------------------------------------------------
    # Sheet 4: Addendum_Diff_Log
    # ------------------------------------------------------------------
    ws_ad = wb.create_sheet("Addendum_Diff_Log")
    ad_headers = [
        "Contract_ID", "Vendor_Name", "Doc_Type", "Doc_Date", "Signed_Status",
        "Base_Terms", "Addendum_Or_Notice_Terms", "Effective_Change",
        "Supersedes_Base", "Impact_Tier", "Source_File",
    ]
    for idx, h in enumerate(ad_headers, start=1):
        ws_ad.cell(row=1, column=idx, value=h)
    _style_header_row(ws_ad, 1, len(ad_headers), fill_hex=_PINE_MID, height=28)

    ad_rows = audit_result["addendum_diff_log"]
    for i, row in enumerate(ad_rows):
        r = 2 + i
        fill = zebra_fill if i % 2 == 1 else PatternFill("solid", fgColor=_WHITE)
        vals = [
            row["contract_id"], row["vendor_name"], row["doc_type"], row["doc_date"],
            row["signed_status"], _clean_xml_text(row["base_terms"]),
            _clean_xml_text(row["addendum_or_notice_terms"]),
            _clean_xml_text(row["effective_change"]), row["supersedes_base"],
            row["impact_tier"], row["source_file"],
        ]
        for col, v in enumerate(vals, start=1):
            c = ws_ad.cell(row=r, column=col, value=v)
            c.border = border
            c.fill = fill
            c.font = Font(name="Calibri", size=9.5)
            if col in (1, 3, 4, 5, 9, 10):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=(col == 3))
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_ad.row_dimensions[r].height = 46

    ad_widths = {
        "A": 12, "B": 24, "C": 25, "D": 13, "E": 18, "F": 38,
        "G": 38, "H": 36, "I": 14, "J": 15, "K": 26,
    }
    for col_letter, width in ad_widths.items():
        ws_ad.column_dimensions[col_letter].width = width
    ws_ad.freeze_panes = "C2"
    ws_ad.auto_filter.ref = f"A1:K{max(2, 1 + len(ad_rows))}"

    # ------------------------------------------------------------------
    # Sheet 5: Redaction_Audit
    # ------------------------------------------------------------------
    ws_red = wb.create_sheet("Redaction_Audit")
    red_headers = [
        "Audit_ID", "Contract_ID", "Source_Doc", "Entity_Type",
        "Placeholder_Token", "Masked_Preview", "SHA256_Prefix",
        "Char_Len", "Removed_From_Handoff", "Zero_Leak_Verified",
    ]
    for idx, h in enumerate(red_headers, start=1):
        ws_red.cell(row=1, column=idx, value=h)
    _style_header_row(ws_red, 1, len(red_headers), fill_hex=_SLATE, height=28)

    red_rows = audit_result["redaction_audit"]
    for i, row in enumerate(red_rows):
        r = 2 + i
        fill = zebra_fill if i % 2 == 1 else PatternFill("solid", fgColor=_WHITE)
        vals = [
            row["audit_id"], row["contract_id"], row["source_doc"], row["entity_type"],
            row["placeholder_token"], row["masked_preview"], row["sha256_prefix"],
            row["char_len"], row["removed_from_handoff"], row["zero_leak_verified"],
        ]
        for col, v in enumerate(vals, start=1):
            c = ws_red.cell(row=r, column=col, value=v)
            c.border = border
            c.fill = fill
            c.font = Font(name="Calibri", size=9.5)
            c.alignment = Alignment(horizontal="center" if col != 3 else "left", vertical="center")
        ws_red.row_dimensions[r].height = 20

    red_widths = {
        "A": 12, "B": 12, "C": 22, "D": 15, "E": 26,
        "F": 24, "G": 16, "H": 10, "I": 20, "J": 18,
    }
    for col_letter, width in red_widths.items():
        ws_red.column_dimensions[col_letter].width = width
    ws_red.freeze_panes = "C2"
    ws_red.auto_filter.ref = f"A1:J{max(2, 1 + len(red_rows))}"

    wb.save(output_path)
    _inject_cached_values_into_xlsx(output_path, cache_map)

    formula_total = sum(len(v) for v in cache_map.values())
    return {
        "workbook_path": str(output_path),
        "sheet_count": len(wb.sheetnames),
        "sheets": wb.sheetnames,
        "queue_rows": n_rows,
        "human_review_rows": len(hr_rows),
        "addendum_diff_rows": len(ad_rows),
        "redaction_audit_rows": len(red_rows),
        "formula_count": formula_total,
    }


def write_redacted_handoff(audit_result: dict[str, Any], output_md_path: Path) -> dict[str, Any]:
    """Write output/redacted_handoff.md and return metadata."""
    output_md_path = Path(output_md_path)
    output_md_path.parent.mkdir(parents=True, exist_ok=True)
    text = audit_result["redacted_handoff_md"]
    output_md_path.write_text(text, encoding="utf-8")
    return {
        "redacted_md_path": str(output_md_path),
        "bytes": len(text.encode("utf-8")),
        "redaction_count": len(audit_result["redaction_audit"]),
        "pii_leaks_found": audit_result["pii_leaks_found"],
    }

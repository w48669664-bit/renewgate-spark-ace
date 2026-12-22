"""Independent 12-assertion disk-level verifier for RenewGate deliverables."""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

import openpyxl

from .engine import extract_all_dates, parse_iso_date
from .pii_redactor import verify_zero_leaks

REQUIRED_SHEETS = (
    "Executive_Summary",
    "Renewal_Audit_Queue",
    "Human_Review_Queue",
    "Addendum_Diff_Log",
    "Redaction_Audit",
)

TEMPLATE_RE = re.compile(r"\{(?:[a-z][a-z0-9]*(?:_[a-z0-9]+)+|[a-z_]\w*:[^{}\n]+|[a-z_]\w*\([^{}\n]*\))\}")
ERROR_TOKEN_RE = re.compile(r"^(?:#REF!|#DIV/0!|#VALUE!|#NAME\?|#N/A|#NUM!|#NULL!)$")
_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
EXCEL_EPOCH = dt.date(1899, 12, 30)


def _norm_num(val: Any) -> float | None:
    if isinstance(val, bool) or val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).strip())
    except ValueError:
        return None


def _as_date(val: Any) -> dt.date | None:
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    return parse_iso_date(val)


def _recompute_expected_values(wb_val, wb_fml, as_of_date: dt.date) -> list[str]:
    """Independently recompute Renewal_Audit_Queue & Executive_Summary cached values and return mismatches."""
    mismatches: list[str] = []
    ws_q = wb_val["Renewal_Audit_Queue"]
    ws_sum = wb_val["Executive_Summary"]

    rows: list[dict[str, Any]] = []
    for r in range(2, ws_q.max_row + 1):
        cid = ws_q.cell(r, 1).value
        if not cid:
            continue
        tier = str(ws_q.cell(r, 4).value or "")
        auto_type = str(ws_q.cell(r, 5).value or "")
        term_end = _as_date(ws_q.cell(r, 6).value)
        notice_days_raw = ws_q.cell(r, 7).value
        notice_days = int(notice_days_raw) if isinstance(notice_days_raw, (int, float)) else None
        currency = str(ws_q.cell(r, 8).value or "")
        billing_amt = float(ws_q.cell(r, 12).value or 0.0)
        periods = int(ws_q.cell(r, 13).value or 1)
        uplift_dec = float(ws_q.cell(r, 14).value or 0.0)
        lockin_m = int(ws_q.cell(r, 17).value or 0)
        fee_amt = float(ws_q.cell(r, 19).value or 0.0)

        exp_deadline: Any = term_end - dt.timedelta(days=notice_days) if (term_end and notice_days is not None) else "TBD"
        exp_days: Any = (exp_deadline - as_of_date).days if isinstance(exp_deadline, dt.date) else "N/A"
        exp_annual = 0.0 if tier == "TERMINATED" else round(billing_amt * periods, 2)
        non_accruing = tier in ("TERMINATED", "NO_AUTO_RENEW") or auto_type == "AMBIGUOUS"
        exp_uplift = 0.0 if non_accruing else round(exp_annual * uplift_dec, 2)
        exp_post = 0.0 if non_accruing else round(exp_annual + exp_uplift, 2)
        exp_lockin = 0.0 if non_accruing else round(exp_post * lockin_m / 12.0, 2)
        exp_delta = round(exp_annual - fee_amt, 2)
        exp_review = "YES" if tier in ("CONFLICT_HOLD", "ACTION_NOW") else "NO"

        got_deadline = ws_q.cell(r, 9).value
        if isinstance(exp_deadline, dt.date):
            if _as_date(got_deadline) != exp_deadline:
                mismatches.append(f"Q!I{r} expected {exp_deadline} got {got_deadline!r}")
        elif str(got_deadline) != exp_deadline:
            mismatches.append(f"Q!I{r} expected {exp_deadline!r} got {got_deadline!r}")

        got_days = ws_q.cell(r, 10).value
        if isinstance(exp_days, int):
            if _norm_num(got_days) != float(exp_days):
                mismatches.append(f"Q!J{r} expected {exp_days} got {got_days!r}")
        elif str(got_days) != exp_days:
            mismatches.append(f"Q!J{r} expected {exp_days!r} got {got_days!r}")

        for col_idx, col_name, expected in (
            (11, "K", exp_annual),
            (15, "O", exp_uplift),
            (16, "P", exp_post),
            (18, "R", exp_lockin),
            (20, "T", exp_delta),
        ):
            got = _norm_num(ws_q.cell(r, col_idx).value)
            if got is None or abs(got - expected) > 0.02:
                mismatches.append(f"Q!{col_name}{r} expected {expected} got {ws_q.cell(r, col_idx).value!r}")

        got_rev = str(ws_q.cell(r, 21).value or "")
        if got_rev != exp_review:
            mismatches.append(f"Q!U{r} expected {exp_review!r} got {got_rev!r}")

        rows.append(
            {
                "cid": cid,
                "tier": tier,
                "currency": currency,
                "annualized_amount": exp_annual,
                "post_renewal_annual_cost": exp_post,
                "multiyear_lockin_exposure": exp_lockin,
                "needs_review": exp_review == "YES",
            }
        )

    # Check Executive_Summary formulas match independent sums/counts.
    tier_order = ["ACTION_NOW", "WINDOW_SOON", "NO_AUTO_RENEW", "TERMINATED", "CONFLICT_HOLD"]
    for idx, tier in enumerate(tier_order):
        r = 11 + idx
        checks = [
            ("B", sum(1 for x in rows if x["tier"] == tier)),
            ("C", sum(1 for x in rows if x["tier"] == tier and x["currency"] == "USD")),
            ("D", sum(1 for x in rows if x["tier"] == tier and x["currency"] == "CNY")),
            ("E", sum(1 for x in rows if x["tier"] == tier and x["needs_review"])),
        ]
        for col, exp in checks:
            got = _norm_num(ws_sum[f"{col}{r}"].value)
            if got is None or abs(got - exp) > 0.01:
                mismatches.append(f"Sum!{col}{r} expected {exp} got {ws_sum[f'{col}{r}'].value!r}")

    for base_row, currency in ((20, "USD"), (26, "CNY")):
        for offset, field in enumerate(("annualized_amount", "post_renewal_annual_cost", "multiyear_lockin_exposure")):
            r = base_row + offset
            for col, flt_tier in (("B", None), ("C", "ACTION_NOW"), ("D", "WINDOW_SOON"), ("E", "CONFLICT_HOLD")):
                exp = round(
                    sum(
                        x[field]
                        for x in rows
                        if x["currency"] == currency and (flt_tier is None or x["tier"] == flt_tier)
                    ),
                    2,
                )
                got = _norm_num(ws_sum[f"{col}{r}"].value)
                if got is None or abs(got - exp) > 0.05:
                    mismatches.append(f"Sum!{col}{r} expected {exp} got {ws_sum[f'{col}{r}'].value!r}")

    return mismatches


def verify_delivery(
    workbook_path: Path,
    redacted_md_path: Path,
    contracts_dir: Path,
    as_of_date: str = "2026-12-22",
    expected_rows: int = 24,
    min_formulas: int = 90,
) -> dict[str, Any]:
    """Run all 12 independent disk-level verification assertions."""
    workbook_path = Path(workbook_path)
    redacted_md_path = Path(redacted_md_path)
    contracts_dir = Path(contracts_dir)
    as_of = parse_iso_date(as_of_date) or dt.date(2026, 12, 22)

    checks: list[dict[str, Any]] = []

    def record(name: str, passed: bool, detail: str) -> None:
        checks.append({"check": name, "passed": bool(passed), "detail": detail})

    # 1. ZIP & XML integrity
    zip_ok = False
    zip_detail = ""
    sheet_xml_blobs: dict[str, str] = {}
    all_xml_text_parts: list[str] = []
    if workbook_path.exists() and workbook_path.stat().st_size > 0:
        try:
            with zipfile.ZipFile(workbook_path, "r") as zf:
                bad = zf.testzip()
                if bad is not None:
                    zip_detail = f"corrupt zip member: {bad}"
                else:
                    for member in zf.namelist():
                        if member.endswith(".xml") or member.endswith(".rels"):
                            raw = zf.read(member).decode("utf-8")
                            ET.fromstring(raw)
                            if member.startswith("xl/worksheets/sheet") and member.endswith(".xml"):
                                sheet_xml_blobs[member] = raw
                            if member.startswith("xl/worksheets/") or member == "xl/sharedStrings.xml":
                                all_xml_text_parts.append(raw)
                    zip_ok = "xl/workbook.xml" in zf.namelist() and bool(sheet_xml_blobs)
                    zip_detail = f"valid zip, {len(sheet_xml_blobs)} worksheet XML parts parsed"
        except Exception as exc:
            zip_detail = f"zip/xml error: {exc}"
    else:
        zip_detail = "workbook missing or empty"
    record("1_zip_and_xml_integrity", zip_ok, zip_detail)

    if not zip_ok:
        # Short-circuit cleanly while returning all 12 slots.
        for idx, cname in enumerate(
            (
                "2_required_5_sheets", "3_queue_row_count", "4_live_formula_count",
                "5_formula_cached_v_values", "6_zero_excel_error_tokens",
                "7_zero_template_placeholders", "8_currency_isolation",
                "9_human_review_queue_coverage", "10_source_date_grounding",
                "11_redacted_handoff_zero_leaks", "12_redaction_audit_count",
            ),
            start=2,
        ):
            record(cname, False, "skipped due to failed zip/xml integrity")
        return {
            "passed": False,
            "passed_count": sum(1 for c in checks if c["passed"]),
            "total_checks": 12,
            "checks": checks,
            "errors": [f"{c['check']}: {c['detail']}" for c in checks if not c["passed"]],
        }

    # Pre-scan raw XML for Excel error tokens BEFORE openpyxl parses numeric <v> tags
    # (openpyxl crashes with ValueError if a numeric cell holds '#REF!').
    xml_error_hits: list[str] = []
    for member, xml_str in sheet_xml_blobs.items():
        root = ET.fromstring(xml_str)
        for c_el in root.findall(f".//{{{_MAIN_NS}}}c"):
            if c_el.attrib.get("t") == "e":
                xml_error_hits.append(f"{member}:{c_el.attrib.get('r')}(t=e)")
            v_el = c_el.find(f"{{{_MAIN_NS}}}v")
            if v_el is not None and v_el.text and ERROR_TOKEN_RE.match(v_el.text.strip()):
                xml_error_hits.append(f"{member}:{c_el.attrib.get('r')}({v_el.text.strip()})")

    wb_fml = None
    wb_val = None
    load_error: str | None = None
    try:
        wb_fml = openpyxl.load_workbook(workbook_path, data_only=False)
        wb_val = openpyxl.load_workbook(workbook_path, data_only=True)
    except Exception as exc:
        load_error = str(exc)

    if load_error is not None:
        sheetnames = wb_fml.sheetnames if wb_fml is not None else []
        record("2_required_5_sheets", False, f"openpyxl load failed: {load_error}")
        record("3_queue_row_count", False, "skipped due to openpyxl load failure")
        record("4_live_formula_count", False, "skipped due to openpyxl load failure")
        record("5_formula_cached_v_values", False, "skipped due to openpyxl load failure")
        record(
            "6_zero_excel_error_tokens",
            not xml_error_hits,
            f"error_tokens={len(xml_error_hits)}" + (f" ({xml_error_hits[:5]})" if xml_error_hits else ""),
        )
        md_text = redacted_md_path.read_text(encoding="utf-8") if redacted_md_path.exists() else ""
        tpl_hits = sorted(set(TEMPLATE_RE.findall("\n".join(all_xml_text_parts + ([md_text] if md_text else [])))))
        record("7_zero_template_placeholders", not tpl_hits, f"templates_found={len(tpl_hits)}")
        record("8_currency_isolation", False, f"skipped due to openpyxl load failure ({sheetnames})")
        record("9_human_review_queue_coverage", False, "skipped due to openpyxl load failure")
        record("10_source_date_grounding", False, "skipped due to openpyxl load failure")
        if redacted_md_path.exists() and redacted_md_path.stat().st_size > 0:
            leak_res = verify_zero_leaks(md_text)
            record("11_redacted_handoff_zero_leaks", leak_res["zero_leaks"], f"leaks_found={leak_res['leaks_found']}")
        else:
            record("11_redacted_handoff_zero_leaks", False, "redacted_handoff.md missing or empty")
        record("12_redaction_audit_count", False, "skipped due to openpyxl load failure")
        passed_count = sum(1 for c in checks if c["passed"])
        return {
            "passed": False,
            "passed_count": passed_count,
            "total_checks": 12,
            "checks": checks,
            "errors": [f"{c['check']}: {c['detail']}" for c in checks if not c["passed"]],
        }

    # 2. Required 5 sheets
    missing_sheets = [s for s in REQUIRED_SHEETS if s not in wb_fml.sheetnames]
    record(
        "2_required_5_sheets",
        len(wb_fml.sheetnames) == 5 and not missing_sheets,
        f"sheets={wb_fml.sheetnames}, missing={missing_sheets}",
    )

    # 3. Queue row count (24 data rows)
    q_rows = 0
    if "Renewal_Audit_Queue" in wb_fml.sheetnames:
        ws_q = wb_fml["Renewal_Audit_Queue"]
        q_rows = sum(1 for r in range(2, ws_q.max_row + 1) if ws_q.cell(r, 1).value)
    record(
        "3_queue_row_count",
        q_rows == expected_rows,
        f"Renewal_Audit_Queue data rows={q_rows}, expected={expected_rows}",
    )

    # 4. Live formula count >= min_formulas
    formula_cells = 0
    missing_v_cells: list[str] = []
    for member, xml_str in sheet_xml_blobs.items():
        root = ET.fromstring(xml_str)
        for c_el in root.findall(f".//{{{_MAIN_NS}}}c"):
            f_el = c_el.find(f"{{{_MAIN_NS}}}f")
            if f_el is not None:
                formula_cells += 1
                v_el = c_el.find(f"{{{_MAIN_NS}}}v")
                if v_el is None or v_el.text is None or v_el.text == "":
                    missing_v_cells.append(f"{member}:{c_el.attrib.get('r')}")
    record(
        "4_live_formula_count",
        formula_cells >= min_formulas,
        f"live formulas={formula_cells}, minimum={min_formulas}",
    )

    # 5. 100% formulas have exact cached <v> matching independent Python recomputation
    recompute_mismatches: list[str] = []
    if not missing_sheets and q_rows > 0:
        recompute_mismatches = _recompute_expected_values(wb_val, wb_fml, as_of)
    record(
        "5_formula_cached_v_values",
        formula_cells > 0 and not missing_v_cells and not recompute_mismatches,
        (
            f"missing_v={len(missing_v_cells)}, recompute_mismatches={len(recompute_mismatches)}"
            + (f" ({missing_v_cells[:3] + recompute_mismatches[:3]})" if (missing_v_cells or recompute_mismatches) else "")
        ),
    )

    # 6. Zero Excel error tokens (t="e" or #REF!/#DIV/0!/#VALUE!/#NAME?/#N/A)
    error_hits: list[str] = list(xml_error_hits)
    for sname in wb_val.sheetnames:
        ws = wb_val[sname]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and ERROR_TOKEN_RE.match(cell.value.strip()):
                    error_hits.append(f"{sname}!{cell.coordinate}({cell.value.strip()})")
    record(
        "6_zero_excel_error_tokens",
        not error_hits,
        f"error_tokens={len(error_hits)}" + (f" ({error_hits[:5]})" if error_hits else ""),
    )

    # 7. Zero {template_placeholder} strings in workbook or redacted handoff
    tpl_hits: list[str] = []
    for blob in all_xml_text_parts:
        tpl_hits.extend(TEMPLATE_RE.findall(blob))
    md_text = redacted_md_path.read_text(encoding="utf-8") if redacted_md_path.exists() else ""
    if md_text:
        tpl_hits.extend(TEMPLATE_RE.findall(md_text))
    tpl_hits = sorted(set(tpl_hits))
    record(
        "7_zero_template_placeholders",
        not tpl_hits,
        f"templates_found={len(tpl_hits)}" + (f" ({tpl_hits[:5]})" if tpl_hits else ""),
    )

    # 8. Currency isolation: no formula in Executive_Summary sums Renewal_Audit_Queue money cols without USD/CNY filter
    mixed_hits: list[str] = []
    if "Executive_Summary" in wb_fml.sheetnames:
        ws_sum = wb_fml["Executive_Summary"]
        for row in ws_sum.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str) and val.startswith("="):
                    upper = val.upper()
                    # Money columns K, L, O, P, R, S, T in Renewal_Audit_Queue
                    if "RENEWAL_AUDIT_QUEUE!" in upper and re.search(r"!(?:[KLOPRST])\$?\d+", upper):
                        if '"USD"' not in upper and '"CNY"' not in upper:
                            mixed_hits.append(f"{cell.coordinate}:{val}")
                        if '"USD"' in upper and '"CNY"' in upper:
                            mixed_hits.append(f"{cell.coordinate}:{val}")
    record(
        "8_currency_isolation",
        not mixed_hits,
        f"mixed_currency_formulas={len(mixed_hits)}" + (f" ({mixed_hits[:3]})" if mixed_hits else ""),
    )

    # 9. Human_Review_Queue non-empty and covers 100% of CONFLICT_HOLD + ACTION_NOW
    expected_hr: set[str] = set()
    actual_hr: set[str] = set()
    if not missing_sheets:
        ws_q_v = wb_val["Renewal_Audit_Queue"]
        for r in range(2, ws_q_v.max_row + 1):
            cid = ws_q_v.cell(r, 1).value
            tier = ws_q_v.cell(r, 4).value
            if cid and tier in ("CONFLICT_HOLD", "ACTION_NOW"):
                expected_hr.add(str(cid))
        ws_hr = wb_val["Human_Review_Queue"]
        for r in range(2, ws_hr.max_row + 1):
            cid = ws_hr.cell(r, 2).value
            if cid:
                actual_hr.add(str(cid))
    missing_hr = sorted(expected_hr - actual_hr)
    record(
        "9_human_review_queue_coverage",
        bool(actual_hr) and not missing_hr,
        f"human_review_rows={len(actual_hr)}, expected_holds_plus_action_now={len(expected_hr)}, missing={missing_hr}",
    )

    # 10. Source date grounding: every Term_End_Date in Renewal_Audit_Queue appears verbatim in its source contract
    ungrounded_dates: list[str] = []
    if "Renewal_Audit_Queue" in wb_val.sheetnames and contracts_dir.exists():
        ws_q_v = wb_val["Renewal_Audit_Queue"]
        for r in range(2, ws_q_v.max_row + 1):
            cid = ws_q_v.cell(r, 1).value
            if not cid:
                continue
            d_val = _as_date(ws_q_v.cell(r, 6).value)
            if d_val is None:
                continue
            src_file = contracts_dir / f"{cid}.md"
            if not src_file.exists():
                src_file = contracts_dir / f"{cid}.txt"
            if not src_file.exists():
                ungrounded_dates.append(f"{cid}:missing_source")
                continue
            src_dates = extract_all_dates(src_file.read_text(encoding="utf-8"))
            if d_val.isoformat() not in src_dates:
                ungrounded_dates.append(f"{cid}:{d_val.isoformat()}")
    record(
        "10_source_date_grounding",
        not ungrounded_dates,
        f"ungrounded_term_end_dates={len(ungrounded_dates)}" + (f" ({ungrounded_dates[:5]})" if ungrounded_dates else ""),
    )

    # 11. Zero PII leaks in output/redacted_handoff.md
    if redacted_md_path.exists() and redacted_md_path.stat().st_size > 0:
        leak_res = verify_zero_leaks(md_text)
        record(
            "11_redacted_handoff_zero_leaks",
            leak_res["zero_leaks"],
            f"leaks_found={leak_res['leaks_found']}" + (f" ({leak_res['details'][:3]})" if not leak_res["zero_leaks"] else ""),
        )
    else:
        record("11_redacted_handoff_zero_leaks", False, "redacted_handoff.md missing or empty")

    # 12. Valid Redaction_Audit count (> 0 and matches Executive_Summary E6)
    red_rows = 0
    sum_red = None
    if not missing_sheets:
        ws_red = wb_val["Redaction_Audit"]
        red_rows = sum(1 for r in range(2, ws_red.max_row + 1) if ws_red.cell(r, 1).value)
        sum_red = _norm_num(wb_val["Executive_Summary"]["E6"].value)
    record(
        "12_redaction_audit_count",
        red_rows > 0 and sum_red is not None and int(sum_red) == red_rows,
        f"Redaction_Audit rows={red_rows}, Executive_Summary!E6={sum_red}",
    )

    passed_count = sum(1 for c in checks if c["passed"])
    return {
        "passed": passed_count == 12,
        "passed_count": passed_count,
        "total_checks": 12,
        "checks": checks,
        "errors": [f"{c['check']}: {c['detail']}" for c in checks if not c["passed"]],
    }

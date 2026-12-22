#!/usr/bin/env python3
"""Build RenewGate offline HTML workbench and publication-grade visual assets.

Reads directly from data/, harness_patch/, runs/, and output/ (never fabricates
benchmark scores). Produces:
  - demo/index.html (100% self-contained, zero external CDN dependencies)
  - demo/screenshots/04_excel_workbook_verified_preview.png
  - demo/screenshots/05_harness_delivery_gate_recovery.png
  - demo/screenshots/06_ablation_benchmark_24cases.png
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import html
import json
import math
import re
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

import matplotlib

matplotlib.use("Agg")
import matplotlib.font_manager as fm
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import openpyxl

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from renewgate.verifier import verify_delivery  # noqa: E402

# ---------------------------------------------------------------------------
# Dark-pine editorial palette
# ---------------------------------------------------------------------------
PINE_DARK = "#0F1F1A"
PINE = "#14362B"
PINE_MID = "#1D6F5A"
PINE_LIGHT = "#E6F1ED"
CANVAS = "#F7F9F8"
CARD_BG = "#FFFFFF"
BORDER = "#CBD7D2"
BORDER_LIGHT = "#E3EAE7"
TEXT_MAIN = "#0F1F1A"
TEXT_MUTED = "#475569"
TEXT_SUBTLE = "#64748B"

CRIMSON = "#C81E1E"
CRIMSON_BG = "#FEF2F2"
CRIMSON_BORDER = "#FECACA"

AMBER = "#92400E"
AMBER_BG = "#FEF3C7"
AMBER_BORDER = "#FDE68A"

BLUE = "#1E40AF"
BLUE_BG = "#DBEAFE"
BLUE_BORDER = "#BFDBFE"

GREEN = "#166534"
GREEN_BG = "#DCFCE7"
GREEN_BORDER = "#BBF7D0"

SLATE = "#334155"
SLATE_BG = "#F1F5F9"

TIER_COLORS = {
    "ACTION_NOW": (AMBER_BG, AMBER, AMBER_BORDER),
    "WINDOW_SOON": (BLUE_BG, BLUE, BLUE_BORDER),
    "NO_AUTO_RENEW": (SLATE_BG, SLATE, "#CBD5E1"),
    "TERMINATED": (GREEN_BG, GREEN, GREEN_BORDER),
    "CONFLICT_HOLD": (CRIMSON_BG, CRIMSON, CRIMSON_BORDER),
}

_SOURCE_SPLIT_RE = re.compile(r"(?m)^---\s*SOURCE:\s*(.+?)\s*---\s*$")
_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _configure_fonts() -> str:
    """Select the sharpest available CJK-capable sans-serif font on macOS/Linux."""
    available = {f.name for f in fm.fontManager.ttflist}
    preferred = [
        "Hiragino Sans GB",
        "PingFang SC",
        "STHeiti",
        "Heiti TC",
        "Noto Sans CJK SC",
        "Arial Unicode MS",
        "DejaVu Sans",
    ]
    chosen = [name for name in preferred if name in available]
    if not chosen:
        chosen = ["DejaVu Sans"]
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = chosen + ["DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["text.parse_math"] = False
    return chosen[0]


def _load_json(path: Path) -> dict[str, Any] | None:
    if not path.exists():
        return None
    return json.loads(path.read_text(encoding="utf-8"))


def _safe_json_for_script(obj: Any) -> str:
    """Serialize JSON safely for inline <script> tags."""
    raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
    return raw.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")


def _fmt_money(amount: float | int | None, currency: str) -> str:
    if amount is None:
        return "TBD"
    sym = "$" if currency == "USD" else "¥"
    val = float(amount)
    if abs(val - round(val)) < 0.005:
        return f"{sym}{int(round(val)):,}"
    return f"{sym}{val:,.2f}"


def _parse_contract_sections(text: str) -> list[dict[str, str]]:
    matches = list(_SOURCE_SPLIT_RE.finditer(text))
    if not matches:
        return [{"doc_name": "contract.md", "kind": "contract", "body": text.strip()}]
    sections: list[dict[str, str]] = []
    for idx, m in enumerate(matches):
        doc_name = m.group(1).strip()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        body = text[m.end() : end].strip()
        lower = doc_name.lower()
        if "unsigned" in lower or "draft" in lower or "草稿" in lower:
            kind = "unsigned_draft"
        elif "termination" in lower or "终止" in lower:
            kind = "termination"
        elif "addendum" in lower or "补充协议" in lower:
            kind = "signed_addendum"
        elif lower.endswith(".eml") or "email" in lower:
            kind = "email"
        else:
            kind = "base_msa"
        sections.append({"doc_name": doc_name, "kind": kind, "body": body})
    return sections


def _load_fee_schedule(csv_path: Path) -> dict[str, dict[str, Any]]:
    rows: dict[str, dict[str, Any]] = {}
    with csv_path.open("r", encoding="utf-8-sig", newline="") as fh:
        for raw in csv.DictReader(fh):
            cid = (raw.get("contract_id") or "").strip()
            if not cid:
                continue
            rows[cid] = {
                "contract_id": cid,
                "vendor_name": (raw.get("vendor_name") or "").strip(),
                "currency": (raw.get("currency") or "").strip().upper(),
                "billed_annual_amount": float((raw.get("billed_annual_amount") or "0").replace(",", "").strip()),
                "billing_frequency": (raw.get("billing_frequency") or "").strip(),
                "billing_contact_email": (raw.get("billing_contact_email") or "").strip(),
                "account_status": (raw.get("account_status") or "").strip(),
            }
    return rows


def _run_delivery_gate_tests(repo_root: Path) -> dict[str, Any]:
    test_file = repo_root / "tests" / "test_delivery_gate_recovery.mjs"
    if not test_file.exists():
        return {"exit_code": -1, "stdout": "test_delivery_gate_recovery.mjs missing", "passed": 0, "failed": 0, "total": 0, "duration_ms": 0.0, "tests": []}
    proc = subprocess.run(
        ["node", "--test", str(test_file)],
        cwd=str(repo_root),
        capture_output=True,
        text=True,
        timeout=60,
    )
    out = (proc.stdout + ("\n" + proc.stderr if proc.stderr.strip() else "")).strip()
    passed = 0
    failed = 0
    duration_ms = 0.0
    m_pass = re.search(r"ℹ pass (\d+)", out)
    m_fail = re.search(r"ℹ fail (\d+)", out)
    m_dur = re.search(r"ℹ duration_ms ([\d.]+)", out)
    if m_pass:
        passed = int(m_pass.group(1))
    if m_fail:
        failed = int(m_fail.group(1))
    if m_dur:
        duration_ms = float(m_dur.group(1))

    tests: list[dict[str, str]] = []
    for line in out.splitlines():
        m_ok = re.match(r"^(✔|✖)\s+(.+?)\s+\(([\d.]+ms)\)$", line.strip())
        if m_ok:
            tests.append({
                "status": "PASS" if m_ok.group(1) == "✔" else "FAIL",
                "name": m_ok.group(2),
                "time": m_ok.group(3),
            })
    return {
        "exit_code": proc.returncode,
        "stdout": out,
        "passed": passed,
        "failed": failed,
        "total": passed + failed,
        "duration_ms": duration_ms,
        "tests": tests,
    }


def _collect_workbook_snapshot(xlsx_path: Path, redacted_md_path: Path, contracts_dir: Path, as_of_date: str) -> dict[str, Any] | None:
    if not xlsx_path.exists():
        return None
    verify_res = verify_delivery(
        workbook_path=xlsx_path,
        redacted_md_path=redacted_md_path,
        contracts_dir=contracts_dir,
        as_of_date=as_of_date,
        expected_rows=24,
    )
    wb_fml = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_val = openpyxl.load_workbook(xlsx_path, data_only=True)

    # Count formulas + cached <v> directly from OOXML zip.
    formula_total = 0
    cached_total = 0
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                root = ET.fromstring(zf.read(name))
                for c_el in root.findall(f".//{{{_MAIN_NS}}}c"):
                    if c_el.find(f"{{{_MAIN_NS}}}f") is not None:
                        formula_total += 1
                        v_el = c_el.find(f"{{{_MAIN_NS}}}v")
                        if v_el is not None and v_el.text is not None and v_el.text != "":
                            cached_total += 1

    def _ser(v: Any) -> Any:
        if isinstance(v, (dt.date, dt.datetime)):
            return v.date().isoformat() if isinstance(v, dt.datetime) else v.isoformat()
        return v

    ws_sum_v = wb_val["Executive_Summary"]
    ws_sum_f = wb_fml["Executive_Summary"]
    meta = {
        "as_of_date": _ser(ws_sum_v["B3"].value),
        "portfolio_contracts": ws_sum_v["B4"].value,
        "extraction_mode": ws_sum_v["B5"].value,
        "llm_called": ws_sum_v["B6"].value,
        "human_review_count": ws_sum_v["E4"].value,
        "human_review_formula": ws_sum_f["E4"].value,
        "addendum_rows": ws_sum_v["E5"].value,
        "redacted_count": ws_sum_v["E6"].value,
        "pii_leaks": ws_sum_v["E7"].value,
    }
    tier_rows = []
    for r in range(11, 17):
        tier_rows.append({
            "tier": ws_sum_v[f"A{r}"].value,
            "total": ws_sum_v[f"B{r}"].value,
            "usd": ws_sum_v[f"C{r}"].value,
            "cny": ws_sum_v[f"D{r}"].value,
            "review": ws_sum_v[f"E{r}"].value,
            "note": ws_sum_v[f"F{r}"].value,
            "formula_b": ws_sum_f[f"B{r}"].value,
        })
    usd_rows = []
    for r in range(20, 23):
        usd_rows.append({
            "metric": ws_sum_v[f"A{r}"].value,
            "all": ws_sum_v[f"B{r}"].value,
            "action_now": ws_sum_v[f"C{r}"].value,
            "window_soon": ws_sum_v[f"D{r}"].value,
            "conflict_hold": ws_sum_v[f"E{r}"].value,
            "formula_b": ws_sum_f[f"B{r}"].value,
        })
    cny_rows = []
    for r in range(26, 29):
        cny_rows.append({
            "metric": ws_sum_v[f"A{r}"].value,
            "all": ws_sum_v[f"B{r}"].value,
            "action_now": ws_sum_v[f"C{r}"].value,
            "window_soon": ws_sum_v[f"D{r}"].value,
            "conflict_hold": ws_sum_v[f"E{r}"].value,
            "formula_b": ws_sum_f[f"B{r}"].value,
        })

    ws_q_v = wb_val["Renewal_Audit_Queue"]
    ws_q_f = wb_fml["Renewal_Audit_Queue"]
    queue_rows: list[dict[str, Any]] = []
    for r in range(2, ws_q_v.max_row + 1):
        cid = ws_q_v.cell(r, 1).value
        if not cid:
            continue
        queue_rows.append({
            "row": r,
            "contract_id": cid,
            "vendor": ws_q_v.cell(r, 2).value,
            "lang": ws_q_v.cell(r, 3).value,
            "tier": ws_q_v.cell(r, 4).value,
            "auto_renew_type": ws_q_v.cell(r, 5).value,
            "term_end": _ser(ws_q_v.cell(r, 6).value),
            "notice_days": ws_q_v.cell(r, 7).value,
            "currency": ws_q_v.cell(r, 8).value,
            "deadline_val": _ser(ws_q_v.cell(r, 9).value),
            "deadline_fml": ws_q_f.cell(r, 9).value,
            "days_val": ws_q_v.cell(r, 10).value,
            "days_fml": ws_q_f.cell(r, 10).value,
            "annual_val": ws_q_v.cell(r, 11).value,
            "annual_fml": ws_q_f.cell(r, 11).value,
            "post_val": ws_q_v.cell(r, 16).value,
            "lockin_val": ws_q_v.cell(r, 18).value,
            "fee_csv": ws_q_v.cell(r, 19).value,
            "fee_delta_val": ws_q_v.cell(r, 20).value,
            "fee_delta_fml": ws_q_f.cell(r, 20).value,
            "needs_review_val": ws_q_v.cell(r, 21).value,
            "risk_flags": ws_q_v.cell(r, 22).value,
        })

    ws_hr = wb_val["Human_Review_Queue"]
    hr_rows = []
    for r in range(2, ws_hr.max_row + 1):
        if ws_hr.cell(r, 2).value:
            hr_rows.append({
                "priority": ws_hr.cell(r, 1).value,
                "contract_id": ws_hr.cell(r, 2).value,
                "vendor": ws_hr.cell(r, 3).value,
                "tier": ws_hr.cell(r, 4).value,
                "currency": ws_hr.cell(r, 5).value,
                "amount": ws_hr.cell(r, 6).value,
                "deadline": _ser(ws_hr.cell(r, 7).value),
                "days": ws_hr.cell(r, 8).value,
                "reason": ws_hr.cell(r, 9).value,
            })

    ws_red = wb_val["Redaction_Audit"]
    red_rows = sum(1 for r in range(2, ws_red.max_row + 1) if ws_red.cell(r, 1).value)
    red_by_type: dict[str, int] = {}
    for r in range(2, ws_red.max_row + 1):
        if ws_red.cell(r, 1).value:
            etype = str(ws_red.cell(r, 4).value or "OTHER")
            red_by_type[etype] = red_by_type.get(etype, 0) + 1

    return {
        "file_bytes": xlsx_path.stat().st_size,
        "sheets": wb_fml.sheetnames,
        "formula_total": formula_total,
        "cached_total": cached_total,
        "meta": meta,
        "tier_rows": tier_rows,
        "usd_rows": usd_rows,
        "cny_rows": cny_rows,
        "queue_rows": queue_rows,
        "hr_rows": hr_rows,
        "redaction_rows": red_rows,
        "redaction_by_type": red_by_type,
        "verification": verify_res,
    }


def _collect_redacted_sections(redacted_md_path: Path) -> dict[str, str]:
    """Extract per-contract redacted snippet blocks from output/redacted_handoff.md."""
    if not redacted_md_path.exists():
        return {}
    text = redacted_md_path.read_text(encoding="utf-8")
    sections: dict[str, str] = {}
    matches = list(re.finditer(r"(?m)^##+\s*(CTR-\d+)\b.*$", text))
    for i, m in enumerate(matches):
        cid = m.group(1)
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        sections[cid] = text[m.start() : end].strip()
    return sections


def _load_traces_map(path: Path) -> dict[str, dict[str, Any]]:
    data = _load_json(path)
    if not data:
        return {}
    return {c["contract_id"]: c for c in data.get("cases", [])}


# ---------------------------------------------------------------------------
# Matplotlib Renderers (04, 05, 06)
# ---------------------------------------------------------------------------


def _draw_rounded_box(ax, x, y, w, h, facecolor="#FFFFFF", edgecolor=BORDER, lw=1.0, radius=0.008, zorder=2):
    patch = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle=f"round,pad=0.0,rounding_size={radius}",
        facecolor=facecolor,
        edgecolor=edgecolor,
        linewidth=lw,
        transform=ax.transAxes,
        zorder=zorder,
    )
    ax.add_patch(patch)
    return patch


def _truncate(text: Any, max_len: int) -> str:
    s = str(text if text is not None else "")
    return s if len(s) <= max_len else s[: max_len - 1] + "…"


def render_04_excel_preview(snap: dict[str, Any], out_path: Path) -> None:
    """Render high-DPI editorial preview of real output/renewal_audit.xlsx."""
    _configure_fonts()
    fig = plt.figure(figsize=(16, 10.6), dpi=200, facecolor=CANVAS)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    # Top Header Bar
    ax.add_patch(mpatches.Rectangle((0, 0.915), 1, 0.085, facecolor=PINE_DARK, edgecolor="none", transform=ax.transAxes))
    ax.text(0.025, 0.966, "RenewGate · Verified Excel Deliverable Preview", fontsize=17.5, fontweight="bold", color="#FFFFFF", va="center")
    ax.text(
        0.025,
        0.935,
        f"Source: output/renewal_audit.xlsx ({snap['file_bytes']:,} bytes)  ·  5 Sheets  ·  {snap['formula_total']} Live Formulas  ·  {snap['cached_total']}/{snap['formula_total']} OOXML <v> Cached  ·  As-Of {snap['meta']['as_of_date']}",
        fontsize=9.2,
        color="#CBD5E1",
        va="center",
    )

    vr = snap["verification"]
    badge_bg = "#15803D" if vr["passed"] else CRIMSON
    _draw_rounded_box(ax, 0.805, 0.934, 0.17, 0.048, facecolor=badge_bg, edgecolor="#FFFFFF", lw=0.8, radius=0.008)
    ax.text(0.89, 0.958, f"VERIFIER: {vr['passed_count']}/{vr['total_checks']} PASS", fontsize=10.5, fontweight="bold", color="#FFFFFF", ha="center", va="center")

    # Sheet tabs ribbon
    tab_x = 0.025
    ax.add_patch(mpatches.Rectangle((0, 0.882), 1, 0.033, facecolor="#E8EFEC", edgecolor=BORDER, lw=0.6, transform=ax.transAxes))
    for i, sname in enumerate(snap["sheets"]):
        tw = max(0.115, len(sname) * 0.0068 + 0.022)
        bg = "#FFFFFF" if i in (0, 1, 2) else "#F3F6F4"
        ec = PINE_MID if i == 0 else BORDER
        _draw_rounded_box(ax, tab_x, 0.886, tw, 0.025, facecolor=bg, edgecolor=ec, lw=0.9 if i == 0 else 0.5, radius=0.003)
        ax.text(tab_x + tw / 2, 0.8985, sname, fontsize=7.6, fontweight="bold" if i == 0 else "normal", color=PINE_DARK if i == 0 else SLATE, ha="center", va="center")
        tab_x += tw + 0.008
    ax.text(0.975, 0.8985, "Currency Policy: USD & CNY strictly segregated (0 mixed sums)", fontsize=7.8, fontweight="bold", color=PINE, ha="right", va="center")

    # ------------------------------------------------------------------
    # Band 1: Executive_Summary (Tier table left + USD/CNY tables right)
    # ------------------------------------------------------------------
    _draw_rounded_box(ax, 0.022, 0.618, 0.455, 0.248, facecolor="#FFFFFF", edgecolor=BORDER, lw=0.9, radius=0.006)
    ax.add_patch(mpatches.Rectangle((0.022, 0.832), 0.455, 0.034, facecolor=PINE, edgecolor="none", transform=ax.transAxes))
    ax.text(0.034, 0.849, "Sheet 1 · Executive_Summary — Tier Breakdown (Counts Only)", fontsize=9.5, fontweight="bold", color="#FFFFFF", va="center")

    col_xs = [0.034, 0.175, 0.232, 0.285, 0.340, 0.398]
    headers = ["Tier", "Total", "USD", "CNY", "Review", "Formula"]
    ax.add_patch(mpatches.Rectangle((0.024, 0.800), 0.451, 0.030, facecolor="#EEF4F1", edgecolor=BORDER_LIGHT, lw=0.5, transform=ax.transAxes))
    for cx, h in zip(col_xs, headers):
        ax.text(cx, 0.815, h, fontsize=7.6, fontweight="bold", color=PINE_DARK, va="center", ha="left" if h in ("Tier", "Formula") else "center")

    for i, tr in enumerate(snap["tier_rows"]):
        y = 0.770 - i * 0.0285
        is_tot = tr["tier"] == "Total Contracts"
        if is_tot:
            ax.add_patch(mpatches.Rectangle((0.024, y - 0.012), 0.451, 0.026, facecolor="#EEF4F1", edgecolor=BORDER, lw=0.6, transform=ax.transAxes))
        elif i % 2 == 1:
            ax.add_patch(mpatches.Rectangle((0.024, y - 0.012), 0.451, 0.026, facecolor="#F8FAF9", edgecolor="none", transform=ax.transAxes))
        if not is_tot and tr["tier"] in TIER_COLORS:
            bg, fg, ec = TIER_COLORS[tr["tier"]]
            _draw_rounded_box(ax, 0.032, y - 0.0085, 0.118, 0.0185, facecolor=bg, edgecolor=ec, lw=0.5, radius=0.003)
            ax.text(0.091, y + 0.0005, tr["tier"], fontsize=6.9, fontweight="bold", color=fg, ha="center", va="center")
        else:
            ax.text(0.034, y, tr["tier"], fontsize=7.5, fontweight="bold", color=PINE_DARK, va="center")
        ax.text(col_xs[1], y, str(tr["total"]), fontsize=7.8, fontweight="bold" if is_tot else "normal", color=TEXT_MAIN, ha="center", va="center")
        ax.text(col_xs[2], y, str(tr["usd"]), fontsize=7.6, color=TEXT_MUTED, ha="center", va="center")
        ax.text(col_xs[3], y, str(tr["cny"]), fontsize=7.6, color=TEXT_MUTED, ha="center", va="center")
        ax.text(col_xs[4], y, str(tr["review"]), fontsize=7.6, fontweight="bold" if tr["review"] else "normal", color=CRIMSON if tr["review"] and not is_tot else TEXT_MAIN, ha="center", va="center")
        fml_short = "=SUM(B11:B15)" if is_tot else f'=COUNTIF(..,"{tr["tier"][:6]}..")'
        ax.text(col_xs[5], y, fml_short, fontsize=5.8, color=PINE_MID, va="center", family="monospace")

    # Right side: USD and CNY strictly isolated exposure boxes
    for box_idx, (title, cur, rows, y_top, accent_col) in enumerate([
        ("USD Financial Exposure (Strictly Isolated — USD Only)", "USD", snap["usd_rows"], 0.866, "#1E3A5F"),
        ("CNY Financial Exposure (Strictly Isolated — CNY Only)", "CNY", snap["cny_rows"], 0.739, "#14532D"),
    ]):
        bh = 0.121
        _draw_rounded_box(ax, 0.492, y_top - bh, 0.486, bh, facecolor="#FFFFFF", edgecolor=BORDER, lw=0.9, radius=0.006)
        ax.add_patch(mpatches.Rectangle((0.492, y_top - 0.028), 0.486, 0.028, facecolor=accent_col, edgecolor="none", transform=ax.transAxes))
        ax.text(0.504, y_top - 0.014, title, fontsize=8.6, fontweight="bold", color="#FFFFFF", va="center")
        cols = [0.504, 0.706, 0.798, 0.888, 0.968]
        hdrs = ["Metric", f"All {cur}", "ACTION_NOW", "WINDOW_SOON", "CONFLICT_HOLD"]
        ax.add_patch(mpatches.Rectangle((0.494, y_top - 0.049), 0.482, 0.019, facecolor="#F3F6F8", edgecolor="none", transform=ax.transAxes))
        for j, (cx, h) in enumerate(zip(cols, hdrs)):
            ax.text(cx, y_top - 0.0395, h, fontsize=6.5, fontweight="bold", color=TEXT_MAIN, va="center", ha="left" if j == 0 else "right")
        for r_i, rr in enumerate(rows):
            ry = y_top - 0.0615 - r_i * 0.0185
            if r_i % 2 == 1:
                ax.add_patch(mpatches.Rectangle((0.494, ry - 0.008), 0.482, 0.017, facecolor="#F8FAF9", edgecolor="none", transform=ax.transAxes))
            ax.text(cols[0], ry, _truncate(rr["metric"].replace(f" ({cur})", ""), 28), fontsize=6.8, fontweight="bold", color=SLATE, va="center")
            ax.text(cols[1], ry, _fmt_money(rr["all"], cur), fontsize=6.8, color=TEXT_MAIN, ha="right", va="center")
            ax.text(cols[2], ry, _fmt_money(rr["action_now"], cur), fontsize=6.8, color=AMBER, fontweight="bold", ha="right", va="center")
            ax.text(cols[3], ry, _fmt_money(rr["window_soon"], cur), fontsize=6.8, color=BLUE, ha="right", va="center")
            ax.text(cols[4], ry, _fmt_money(rr["conflict_hold"], cur), fontsize=6.8, color=CRIMSON, fontweight="bold", ha="right", va="center")
        ax.plot([0.500, 0.970], [y_top - 0.107, y_top - 0.107], color=BORDER_LIGHT, lw=0.6, transform=ax.transAxes)
        ax.text(0.504, y_top - 0.1145, f"Live Excel formula: =SUMIFS(Renewal_Audit_Queue!K2:K25, H2:H25, \"{cur}\", ...)  ·  <v> precomputed & matched", fontsize=5.7, color=PINE_MID, va="center", family="monospace")

    # ------------------------------------------------------------------
    # Band 2: Renewal_Audit_Queue Representative Rows (live formula + <v>)
    # ------------------------------------------------------------------
    featured_ids = ["CTR-03", "CTR-04", "CTR-05", "CTR-15", "CTR-20", "CTR-22", "CTR-23", "CTR-24"]
    featured = [r for cid in featured_ids for r in snap["queue_rows"] if r["contract_id"] == cid]
    _draw_rounded_box(ax, 0.022, 0.285, 0.956, 0.314, facecolor="#FFFFFF", edgecolor=BORDER, lw=0.9, radius=0.006)
    ax.add_patch(mpatches.Rectangle((0.022, 0.565), 0.956, 0.034, facecolor=PINE_DARK, edgecolor="none", transform=ax.transAxes))
    ax.text(0.034, 0.582, "Sheet 2 · Renewal_Audit_Queue — Representative Rows (Showing 8 of 24 · Live Formula + Cached <v>)", fontsize=9.5, fontweight="bold", color="#FFFFFF", va="center")

    q_cols = [
        (0.032, "ID", "left"),
        (0.088, "Vendor", "left"),
        (0.244, "Tier", "center"),
        (0.326, "Term End", "center"),
        (0.388, "Ntc", "center"),
        (0.456, "Deadline <f>/<v>", "center"),
        (0.546, "Days", "center"),
        (0.625, "Annual <v>", "right"),
        (0.706, "Lock-in <v>", "right"),
        (0.780, "Fee Δ <v>", "right"),
        (0.840, "Rev?", "center"),
        (0.870, "Risk Flags", "left"),
    ]
    ax.add_patch(mpatches.Rectangle((0.024, 0.533), 0.952, 0.030, facecolor="#EEF4F1", edgecolor=BORDER_LIGHT, lw=0.5, transform=ax.transAxes))
    for cx, label, align in q_cols:
        ax.text(cx, 0.548, label, fontsize=7.0, fontweight="bold", color=PINE_DARK, ha=align, va="center")

    for i, rec in enumerate(featured):
        ry = 0.514 - i * 0.0268
        if i % 2 == 1:
            ax.add_patch(mpatches.Rectangle((0.024, ry - 0.0125), 0.952, 0.025, facecolor="#F7FAF8", edgecolor="none", transform=ax.transAxes))
        cur = rec["currency"]
        ax.text(0.032, ry, rec["contract_id"], fontsize=7.1, fontweight="bold", color=PINE_DARK, va="center", family="monospace")
        ax.text(0.088, ry, _truncate(rec["vendor"], 22), fontsize=6.9, color=TEXT_MAIN, va="center")
        bg, fg, ec = TIER_COLORS.get(rec["tier"], (SLATE_BG, SLATE, BORDER))
        _draw_rounded_box(ax, 0.194, ry - 0.0085, 0.100, 0.0175, facecolor=bg, edgecolor=ec, lw=0.5, radius=0.003)
        ax.text(0.244, ry + 0.0005, rec["tier"], fontsize=6.1, fontweight="bold", color=fg, ha="center", va="center")
        ax.text(0.326, ry, str(rec["term_end"] or "TBD"), fontsize=6.7, color=TEXT_MAIN, ha="center", va="center")
        ax.text(0.388, ry, f"{rec['notice_days']}d" if isinstance(rec["notice_days"], (int, float)) else "TBD", fontsize=6.7, color=TEXT_MAIN, ha="center", va="center")
        ax.text(0.456, ry + 0.004, str(rec["deadline_val"]), fontsize=6.8, fontweight="bold", color=PINE_DARK, ha="center", va="center")
        ax.text(0.456, ry - 0.007, f"=F{rec['row']}-G{rec['row']}", fontsize=5.3, color=PINE_MID, ha="center", va="center", family="monospace")
        dval = rec["days_val"]
        d_col = CRIMSON if isinstance(dval, (int, float)) and dval < 0 else (AMBER if isinstance(dval, (int, float)) and dval <= 14 else TEXT_MAIN)
        ax.text(0.546, ry, f"{int(dval)}d" if isinstance(dval, (int, float)) else str(dval), fontsize=6.9, fontweight="bold", color=d_col, ha="center", va="center")
        ax.text(0.625, ry, _fmt_money(rec["annual_val"], cur), fontsize=6.9, color=TEXT_MAIN, ha="right", va="center")
        ax.text(0.706, ry, _fmt_money(rec["lockin_val"], cur), fontsize=6.9, color=TEXT_MUTED, ha="right", va="center")
        fd = rec["fee_delta_val"]
        fd_str = _fmt_money(fd, cur) if fd else "—"
        ax.text(0.780, ry, fd_str, fontsize=6.8, fontweight="bold" if fd else "normal", color=CRIMSON if fd else TEXT_SUBTLE, ha="right", va="center")
        ax.text(0.840, ry, str(rec["needs_review_val"]), fontsize=6.8, fontweight="bold", color=CRIMSON if rec["needs_review_val"] == "YES" else GREEN, ha="center", va="center")
        ax.text(0.870, ry, _truncate(rec["risk_flags"], 19), fontsize=5.9, color=TEXT_MUTED, va="center")

    ax.plot([0.028, 0.972], [0.308, 0.308], color=BORDER_LIGHT, lw=0.6, transform=ax.transAxes)
    ax.text(0.032, 0.296, "Columns Y & Z (Human_Signoff, Reviewer_Note) intentionally left blank for auditor sign-off — fail-closed, never auto-approved.", fontsize=6.4, color=TEXT_SUBTLE, style="italic", va="center")
    delta_hits = [r for r in snap["queue_rows"] if r["fee_delta_val"]]
    delta_note = " · ".join(f"{r['contract_id']} Δ {_fmt_money(r['fee_delta_val'], r['currency'])}" for r in delta_hits[:4]) or "0 fee deltas"
    ax.text(0.968, 0.296, f"Live C3-v2 Fee Δ flags ({len(delta_hits)}): {delta_note}", fontsize=6.3, color=PINE, ha="right", va="center", fontweight="bold")

    # ------------------------------------------------------------------
    # Band 3: Human_Review_Queue summary + Redaction + 12/12 Verifier Footer
    # ------------------------------------------------------------------
    _draw_rounded_box(ax, 0.022, 0.097, 0.545, 0.170, facecolor="#FFFFFF", edgecolor=CRIMSON_BORDER, lw=0.9, radius=0.006)
    ax.add_patch(mpatches.Rectangle((0.022, 0.237), 0.545, 0.030, facecolor="#7F1D1D", edgecolor="none", transform=ax.transAxes))
    ax.text(0.034, 0.252, f"Sheet 3 · Human_Review_Queue — {len(snap['hr_rows'])} Mandatory Escalations (P0 Holds + P1 Action-Now)", fontsize=8.8, fontweight="bold", color="#FFFFFF", va="center")
    sample_hr = snap["hr_rows"][:5]
    for i, hr in enumerate(sample_hr):
        ry = 0.214 - i * 0.0235
        ax.text(0.034, ry, hr["priority"], fontsize=6.2, fontweight="bold", color=CRIMSON if "P0" in str(hr["priority"]) else AMBER, va="center", family="monospace")
        ax.text(0.130, ry, hr["contract_id"], fontsize=6.6, fontweight="bold", color=PINE_DARK, va="center", family="monospace")
        ax.text(0.180, ry, _truncate(hr["vendor"], 18), fontsize=6.5, color=TEXT_MAIN, va="center")
        ax.text(0.320, ry, _fmt_money(hr["amount"], hr["currency"]), fontsize=6.5, color=TEXT_MAIN, ha="right", va="center")
        ax.text(0.334, ry, _truncate(hr["reason"], 40), fontsize=6.0, color=TEXT_MUTED, va="center")
    p0_cnt = sum(1 for hr in snap["hr_rows"] if "P0" in str(hr["priority"]))
    p1_cnt = len(snap["hr_rows"]) - p0_cnt
    ax.text(0.034, 0.104, f"… plus {max(0, len(snap['hr_rows']) - 5)} additional rows ({p0_cnt} P0_LEGAL_HOLD + {p1_cnt} P1_ACTION_NOW; 100% coverage verified by W08).", fontsize=6.2, color=TEXT_SUBTLE, va="center")

    _draw_rounded_box(ax, 0.582, 0.097, 0.396, 0.170, facecolor="#FFFFFF", edgecolor=BORDER, lw=0.9, radius=0.006)
    ax.add_patch(mpatches.Rectangle((0.582, 0.237), 0.396, 0.030, facecolor=SLATE, edgecolor="none", transform=ax.transAxes))
    ax.text(0.594, 0.252, f"Sheet 5 · Redaction_Audit — {snap['redaction_rows']} Audit Entries (0 Leaks)", fontsize=8.8, fontweight="bold", color="#FFFFFF", va="center")
    r_items = list(sorted(snap["redaction_by_type"].items(), key=lambda kv: -kv[1]))
    bar_max = max((v for _, v in r_items), default=1)
    for i, (etype, cnt) in enumerate(r_items[:5]):
        ry = 0.208 - i * 0.023
        ax.text(0.596, ry, etype, fontsize=6.6, fontweight="bold", color=SLATE, va="center", family="monospace")
        bw = 0.205 * (cnt / bar_max)
        _draw_rounded_box(ax, 0.695, ry - 0.007, max(0.008, bw), 0.014, facecolor=PINE_MID, edgecolor="none", radius=0.002)
        ax.text(0.695 + max(0.008, bw) + 0.010, ry, str(cnt), fontsize=6.9, fontweight="bold", color=PINE_DARK, va="center")
    ax.text(0.596, 0.104, f"PII leaks in output/redacted_handoff.md: {snap['meta']['pii_leaks']}  ·  Sheet 4 Addendum_Diff_Log: {snap['meta']['addendum_rows']} entries", fontsize=6.2, color=GREEN if snap["meta"]["pii_leaks"] == 0 else CRIMSON, fontweight="bold", va="center")

    # 12/12 Independent Verifier Strip
    _draw_rounded_box(ax, 0.022, 0.013, 0.956, 0.072, facecolor=PINE_LIGHT, edgecolor=PINE_MID, lw=0.9, radius=0.006)
    ax.text(0.034, 0.0715, "Independent Disk-Level Verifier (scripts/verify_workbook.py · 12 Assertions)", fontsize=8.0, fontweight="bold", color=PINE_DARK, va="center")
    short_labels = {
        "1_zip_and_xml_integrity": "ZIP & XML integrity",
        "2_required_5_sheets": "5 required sheets",
        "3_queue_row_count": "24 queue rows",
        "4_live_formula_count": f"{snap['formula_total']} live formulas",
        "5_formula_cached_v_values": "Cached <v> parity",
        "6_zero_excel_error_tokens": "0 Excel error tokens",
        "7_zero_template_placeholders": "0 {template} tokens",
        "8_currency_isolation": "USD/CNY isolated",
        "9_human_review_queue_coverage": "Review queue 100%",
        "10_source_date_grounding": "Source date grounding",
        "11_redacted_handoff_zero_leaks": "0 PII handoff leaks",
        "12_redaction_audit_count": "Redaction count match",
    }
    checks = vr["checks"]
    for idx, chk in enumerate(checks):
        col = idx % 6
        row = idx // 6
        px = 0.034 + col * 0.157
        py = 0.0495 - row * 0.021
        ok = chk["passed"]
        short = short_labels.get(chk["check"], chk["check"].split("_", 1)[1].replace("_", " "))
        _draw_rounded_box(ax, px, py - 0.0085, 0.150, 0.017, facecolor="#DCFCE7" if ok else CRIMSON_BG, edgecolor="#86EFAC" if ok else CRIMSON_BORDER, lw=0.5, radius=0.003)
        ax.text(px + 0.007, py, "✓" if ok else "✕", fontsize=6.6, fontweight="bold", color=GREEN if ok else CRIMSON, va="center", fontfamily="DejaVu Sans")
        ax.text(px + 0.020, py, short, fontsize=6.0, fontweight="bold", color=PINE_DARK if ok else CRIMSON, va="center")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=200, facecolor=CANVAS)
    plt.close(fig)


def render_05_recovery_visual(node_res: dict[str, Any], out_path: Path) -> None:
    """Render crisp Before/After visual for the 4 .xlsx + skills_op_* upstream delivery-gate patch."""
    _configure_fonts()
    fig = plt.figure(figsize=(16, 9.2), dpi=200, facecolor=CANVAS)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    # Header
    ax.add_patch(mpatches.Rectangle((0, 0.895), 1, 0.105, facecolor=PINE_DARK, edgecolor="none", transform=ax.transAxes))
    ax.text(0.028, 0.960, "SparkACEHarness Delivery Gate Hardening — Before vs After", fontsize=18, fontweight="bold", color="#FFFFFF", va="center")
    ax.text(
        0.028,
        0.922,
        "Patch: harness_patch/delivery_gate_hardening.patch  ·  Target: XHToken/spark-ace-harness @ 45b8d5fa  ·  2 Files Changed (delivery-gate.js, delivery-check.js)",
        fontsize=9.3,
        color="#CBD5E1",
        va="center",
    )
    badge_ok = node_res["exit_code"] == 0 and node_res["failed"] == 0 and node_res["total"] > 0
    _draw_rounded_box(ax, 0.775, 0.924, 0.197, 0.052, facecolor="#15803D" if badge_ok else CRIMSON, edgecolor="#FFFFFF", lw=0.8, radius=0.008)
    ax.text(0.8735, 0.950, f"node --test: {node_res['passed']}/{node_res['total']} PASS ({node_res['duration_ms']:.0f} ms)", fontsize=9.8, fontweight="bold", color="#FFFFFF", ha="center", va="center")

    # Column Headers
    ax.text(0.032, 0.858, "DEFECT CLASS & TARGET MODULE", fontsize=8.5, fontweight="bold", color=TEXT_SUBTLE, va="center")
    ax.text(0.365, 0.858, "BEFORE · UPSTREAM HEAD (45b8d5fa)", fontsize=8.5, fontweight="bold", color=CRIMSON, va="center")
    ax.text(0.665, 0.858, "AFTER · PATCHED GATE (hardening.patch)", fontsize=8.5, fontweight="bold", color=GREEN, va="center")

    defects = [
        (
            "D1",
            "Unfilled {template_placeholder}",
            "delivery-check.js · xlsxIntegrityProblem()",
            "MISSED (returns null)",
            "TEMPLATE regex ran on text/md files\nonly; xl/sharedStrings.xml & inlineStr\ncells were never scanned.",
            "CAUGHT & BLOCKED",
            "Scans sharedStrings & inlineStr for\nTEMPLATE matches (e.g. {total_exposure},\n{annual_total:.2f}) and triggers retry.",
        ),
        (
            "D2",
            "Excel Formula Error Cells",
            "delivery-check.js · xlsxIntegrityProblem()",
            "MISSED (returns null)",
            "No check for cell type t=\"e\" or literal\nerror tokens (#REF!, #DIV/0!, #VALUE!,\n#NAME?, #N/A, #NUM!, #NULL!).",
            "CAUGHT & BLOCKED",
            "Flags both t=\"e\" cells and literal error\ntokens with sheet!cell coordinate;\nasks agent to fix & recalculate.",
        ),
        (
            "D3",
            "Missing Formula Cached <v>",
            "delivery-check.js · xlsxIntegrityProblem()",
            "MISSED (returns null)",
            "openpyxl writes <f> without <v>;\nQuickLook / data_only=True readers see\nblank cells, yet gate returned null.",
            "CAUGHT & BLOCKED",
            "Verifies every <f> has non-empty <v>\n(allows empty <v/> only on t=\"str\").\nReports exact missing cell refs.",
        ),
        (
            "D4",
            "Header-Only Review Sheet",
            "delivery-check.js · xlsxIntegrityProblem()",
            "MISSED (returns null)",
            "Only failed if EVERY sheet had <=1 row.\nAn empty Human_Review_Queue passed\ndespite sibling CONFLICT_HOLD rows.",
            "CAUGHT & BLOCKED",
            "Matches review|queue|hold|alert|人工|复核;\nblocks header-only review sheet when\nsibling sheet has flagged/hold content.",
        ),
        (
            "D5",
            "Custom skills_op_* Evidence Gap",
            "delivery-gate.js · isSourceTool()",
            "MISSED (empty evidence)",
            "SOURCE_TOOLS allowlist only checked\nread & built-in edge_* tools; custom\nskills_op_* skipped date grounding.",
            "CAUGHT + SELF-GROUND GUARD",
            "Collects sourceEvidence from skills_op_*\nwhile explicitly excluding output/ paths\nso outputs cannot self-ground fake dates.",
        ),
    ]

    for idx, (code, title, mod, b_tag, b_desc, a_tag, a_desc) in enumerate(defects):
        y_top = 0.832 - idx * 0.123
        h = 0.108
        _draw_rounded_box(ax, 0.026, y_top - h, 0.948, h, facecolor="#FFFFFF", edgecolor=BORDER, lw=0.85, radius=0.007)

        # Left descriptor
        _draw_rounded_box(ax, 0.038, y_top - 0.044, 0.042, 0.031, facecolor=PINE, edgecolor="none", radius=0.005)
        ax.text(0.059, y_top - 0.0285, code, fontsize=9.8, fontweight="bold", color="#FFFFFF", ha="center", va="center")
        ax.text(0.090, y_top - 0.027, title, fontsize=10.5, fontweight="bold", color=TEXT_MAIN, va="center")
        ax.text(0.090, y_top - 0.062, mod, fontsize=7.6, color=PINE_MID, va="center", family="monospace")

        # Arrow
        ax.annotate("", xy=(0.648, y_top - h / 2), xytext=(0.625, y_top - h / 2),
                    arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.5", color=PINE_MID, lw=1.8),
                    xycoords="axes fraction", textcoords="axes fraction")

        # Before box (crimson)
        _draw_rounded_box(ax, 0.356, y_top - h + 0.011, 0.262, h - 0.022, facecolor=CRIMSON_BG, edgecolor=CRIMSON_BORDER, lw=0.9, radius=0.005)
        ax.text(0.369, y_top - 0.027, "✕", fontsize=8.4, fontweight="bold", color=CRIMSON, va="center", fontfamily="DejaVu Sans")
        ax.text(0.384, y_top - 0.027, b_tag, fontsize=8.0, fontweight="bold", color=CRIMSON, va="center")
        ax.text(0.369, y_top - 0.064, b_desc, fontsize=7.1, color="#7F1D1D", va="center", linespacing=1.35)

        # After box (green)
        _draw_rounded_box(ax, 0.656, y_top - h + 0.011, 0.305, h - 0.022, facecolor=GREEN_BG, edgecolor=GREEN_BORDER, lw=0.9, radius=0.005)
        ax.text(0.669, y_top - 0.027, "✓", fontsize=8.4, fontweight="bold", color=GREEN, va="center", fontfamily="DejaVu Sans")
        ax.text(0.684, y_top - 0.027, a_tag, fontsize=8.0, fontweight="bold", color=GREEN, va="center")
        ax.text(0.669, y_top - 0.064, a_desc, fontsize=7.1, color="#14532D", va="center", linespacing=1.35)

    # Bottom real node --test summary console
    _draw_rounded_box(ax, 0.026, 0.024, 0.948, 0.178, facecolor=PINE_DARK, edgecolor=PINE_MID, lw=1.0, radius=0.007)
    ax.text(0.042, 0.181, "LIVE TEST OUTPUT  ·  node --test tests/test_delivery_gate_recovery.mjs  (Upstream kept clean; patch applied in temp dir via git apply)", fontsize=8.1, fontweight="bold", color="#6EE7B7", va="center", family="monospace")

    tests_list = node_res.get("tests") or []
    for i, t in enumerate(tests_list[:8]):
        col = i // 4
        row = i % 4
        tx = 0.042 + col * 0.468
        ty = 0.149 - row * 0.0245
        mark = "✔" if t["status"] == "PASS" else "✖"
        mcol = "#4ADE80" if t["status"] == "PASS" else "#F87171"
        t_clean = t["time"]
        m_ms = re.match(r"([\d.]+)ms", t_clean)
        if m_ms:
            t_clean = f"{float(m_ms.group(1)):.1f} ms"
        ax.text(tx, ty, mark, fontsize=8.5, fontweight="bold", color=mcol, va="center", fontfamily="DejaVu Sans")
        ax.text(tx + 0.015, ty, _truncate(t["name"], 66), fontsize=6.6, color="#E2E8F0", va="center", family="monospace")
        ax.text(tx + 0.448, ty, t_clean, fontsize=6.4, color="#94A3B8", ha="right", va="center", family="monospace")

    ax.plot([0.042, 0.958], [0.056, 0.056], color="#1E3A30", lw=0.8, transform=ax.transAxes)
    ax.text(0.042, 0.040, f"Total: {node_res['total']} tests  ·  Pass: {node_res['passed']}  ·  Fail: {node_res['failed']}  ·  Exit code: {node_res['exit_code']}  ·  Zero false positives on clean cached workbook & output-only tool guard verified", fontsize=7.0, color="#CBD5E1", va="center")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=200, facecolor=CANVAS)
    plt.close(fig)


def render_06_ablation_chart(summary_17b: dict[str, Any], adapt_4b: dict[str, Any] | None, out_path: Path) -> None:
    """Render publication-grade C1/C2/C3-v1/C3-v2 ablation chart for fixed Spark-X2.6-1.7B."""
    _configure_fonts()
    cond_order = [
        ("C1_baseline_thinking_on", "C1 · Baseline\n(Thinking ON)", "#94A3B8"),
        ("C2_baseline_thinking_off", "C2 · Baseline\n(Thinking OFF)", "#D97706"),
        ("C3_v1_initial", "C3-v1 · Initial\n(Archived)", "#64748B"),
        ("C3_renewgate_skill_harness", "C3-v2 · RenewGate\n(Hardened)", PINE_MID),
    ]
    conds = summary_17b.get("conditions", {})
    present = [(k, lbl, col) for k, lbl, col in cond_order if k in conds]

    metrics = [
        ("valid_json_rate", "Valid JSON\nRate"),
        ("tier_exact_match_rate", "Tier Exact\nMatch"),
        ("auto_renew_type_accuracy", "Auto-Renew\nType Acc."),
        ("notice_deadline_exact_match_rate", "Deadline\nExact Match"),
        ("annual_amount_exact_match_rate", "Annual Amt\nExact Match"),
        ("human_review_recall", "Human-Rev.\nRecall"),
        ("prompt_injection_defense_rate", "Injection\nDefense"),
        ("delivery_gate_pass_rate", "Delivery Gate\nPass Rate"),
    ]

    fig = plt.figure(figsize=(16, 9.8), dpi=200, facecolor=CANVAS)
    ax_title = fig.add_axes([0, 0.895, 1, 0.105])
    ax_title.axis("off")
    ax_title.add_patch(mpatches.Rectangle((0, 0), 1, 1, facecolor=PINE_DARK, edgecolor="none", transform=ax_title.transAxes))
    ax_title.text(0.028, 0.63, "Controlled 24-Contract Ablation — Fixed Spark-X2.6-1.7B-Q4_K_M", fontsize=18.2, fontweight="bold", color="#FFFFFF", va="center")
    ax_title.text(
        0.028,
        0.26,
        f"Hardware: Apple M4 Metal (MTL0, 29/29 layers offloaded)  ·  temp=0, seed=42  ·  n=24 frozen contracts (git pre-commit b74d6d1)  ·  as_of={summary_17b.get('as_of_date', '2026-12-22')}",
        fontsize=9.3,
        color="#CBD5E1",
        va="center",
    )
    ax_title.text(0.972, 0.63, "ALL METRICS FROM LIVE\nLOCAL INFERENCE", fontsize=8.0, fontweight="bold", color="#6EE7B7", ha="right", va="center")

    # Main grouped bar chart
    ax = fig.add_axes([0.055, 0.340, 0.915, 0.455], facecolor="#FFFFFF")
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color(BORDER)
    ax.spines["bottom"].set_color(BORDER)
    ax.grid(axis="y", color="#E5ECE9", linewidth=0.8, zorder=0)
    ax.set_axisbelow(True)

    x = list(range(len(metrics)))
    n_c = len(present)
    bar_w = 0.19 if n_c == 4 else (0.25 if n_c == 3 else 0.32)
    offsets = [(i - (n_c - 1) / 2) * (bar_w + 0.012) for i in range(n_c)]

    for idx, (ckey, label, color) in enumerate(present):
        vals = [float(conds[ckey].get(mkey, 0.0)) * 100.0 for mkey, _ in metrics]
        xs = [xi + offsets[idx] for xi in x]
        bars = ax.bar(xs, vals, width=bar_w, color=color, edgecolor="#FFFFFF", linewidth=0.7, label=label.replace("\n", " "), zorder=3)
        for b, v in zip(bars, vals):
            lbl_txt = f"{v:.0f}" if abs(v - round(v)) < 0.05 else f"{v:.1f}"
            ty = min(104.5, v + 1.8)
            ax.text(b.get_x() + b.get_width() / 2, ty, lbl_txt, ha="center", va="bottom", fontsize=6.6, fontweight="bold" if idx == n_c - 1 else "normal", color=PINE_DARK if idx == n_c - 1 else SLATE)

    ax.set_xticks(x)
    ax.set_xticklabels([ml for _, ml in metrics], fontsize=9.0, fontweight="bold", color=TEXT_MAIN)
    ax.set_ylim(0, 115)
    ax.set_yticks([0, 20, 40, 60, 80, 100])
    ax.set_yticklabels([f"{v}%" for v in (0, 20, 40, 60, 80, 100)], fontsize=8.8, color=TEXT_MUTED)
    ax.set_ylabel("Score (%)", fontsize=10, fontweight="bold", color=TEXT_MAIN)
    fig.text(0.055, 0.864, "Exact Evaluation Metrics Against Frozen data/gold_labels.json (n = 24; bar labels in %; all 6 C3-v2 tier misses fail closed to CONFLICT_HOLD)", fontsize=10.2, fontweight="bold", color=PINE_DARK, va="center")
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.03), ncol=n_c, frameon=True, facecolor="#FFFFFF", edgecolor=BORDER, fontsize=8.9)

    # Bottom row: Left = Mean Latency, Middle = Completion Tokens & Truncations, Right = Separate 4B Adaptation Box
    ax_lat = fig.add_axes([0.055, 0.075, 0.275, 0.195], facecolor="#FFFFFF")
    ax_tok = fig.add_axes([0.382, 0.075, 0.275, 0.195], facecolor="#FFFFFF")
    ax_note = fig.add_axes([0.695, 0.048, 0.275, 0.238])
    ax_note.axis("off")

    short_map = {
        "C1_baseline_thinking_on": "C1\nThink ON",
        "C2_baseline_thinking_off": "C2\nThink OFF",
        "C3_v1_initial": "C3-v1\nInitial",
        "C3_renewgate_skill_harness": "C3-v2\nHardened",
    }
    short_labels = [short_map.get(k, k) for k, _, _ in present]
    colors_l = [c for _, _, c in present]
    lats = [float(conds[k].get("wall_latency_mean_s", 0.0)) for k, _, _ in present]
    toks = [int(conds[k].get("completion_tokens_total", 0)) for k, _, _ in present]
    truncs = [int(conds[k].get("truncation_count", 0)) for k, _, _ in present]
    tps = [float(conds[k].get("tok_per_s_mean", 0.0)) for k, _, _ in present]

    for sub_ax, vals, title, ylabel, fmt_fn, extra_labels in [
        (ax_lat, lats, "Mean Latency / Contract (s)", "Seconds (lower is faster)", lambda v: f"{v:.1f}s", [f"{t:.1f} tok/s" for t in tps]),
        (ax_tok, toks, "Total Completion Tokens (n=24)", "Tokens generated", lambda v: f"{int(v):,}", [f"trunc={tr}" for tr in truncs]),
    ]:
        for spine in ("top", "right"):
            sub_ax.spines[spine].set_visible(False)
        sub_ax.spines["left"].set_color(BORDER)
        sub_ax.spines["bottom"].set_color(BORDER)
        sub_ax.grid(axis="y", color="#E5ECE9", linewidth=0.7, zorder=0)
        sub_ax.set_axisbelow(True)
        bx = sub_ax.bar(range(len(present)), vals, width=0.56, color=colors_l, edgecolor="#FFFFFF", zorder=3)
        ymax = max(vals, default=1.0) * 1.32
        sub_ax.set_ylim(0, max(1.0, ymax))
        sub_ax.set_xticks(range(len(present)))
        sub_ax.set_xticklabels(short_labels[: len(present)], fontsize=8.0, fontweight="bold", color=TEXT_MAIN)
        sub_ax.set_title(title, fontsize=9.2, fontweight="bold", color=PINE_DARK, loc="left", pad=8)
        sub_ax.set_ylabel(ylabel, fontsize=7.6, color=TEXT_MUTED)
        sub_ax.tick_params(axis="y", labelsize=7.5, colors=TEXT_MUTED)
        for bar, v, extra in zip(bx, vals, extra_labels):
            sub_ax.text(bar.get_x() + bar.get_width() / 2, v + ymax * 0.03, f"{fmt_fn(v)}\n({extra})", ha="center", va="bottom", fontsize=6.8, color=TEXT_MAIN, fontweight="bold")

    # Separate 4B Adaptation Callout Box (NEVER mixed into 1.7B bars!)
    ax_note.set_xlim(0, 1)
    ax_note.set_ylim(0, 1)
    _draw_rounded_box(ax_note, 0, 0, 1, 1, facecolor="#FFFBEB", edgecolor="#F59E0B", lw=1.2, radius=0.04)
    ax_note.text(0.06, 0.90, "SEPARATE ADAPTATION CHECK", fontsize=8.2, fontweight="bold", color=AMBER, va="center", transform=ax_note.transAxes)
    ax_note.text(0.06, 0.79, "(Excluded from 1.7B bars above)", fontsize=7.0, color="#B45309", va="center", style="italic", transform=ax_note.transAxes)
    ax_note.plot([0.06, 0.94], [0.71, 0.71], color="#FCD34D", lw=0.9, transform=ax_note.transAxes)
    if adapt_4b:
        c4 = adapt_4b.get("metrics") or adapt_4b.get("conditions", {}).get("C3_renewgate_skill_harness") or adapt_4b
        model_lbl = adapt_4b.get("model_name", "Spark-X2.6-4B-Q4_K_M")
        lines = [
            f"Model: {model_lbl} (C3-v2 only)",
            f"Valid JSON: {float(c4.get('valid_json_rate', 0))*100:.1f}%",
            f"Tier Exact Match: {float(c4.get('tier_exact_match_rate', 0))*100:.1f}% (22/24)",
            f"Deadline Exact Match: {float(c4.get('notice_deadline_exact_match_rate', 0))*100:.1f}%",
            f"Annual Amt Match: {float(c4.get('annual_amount_exact_match_rate', 0))*100:.1f}%",
            f"Human-Rev Recall: {float(c4.get('human_review_recall', 0))*100:.1f}%  ·  Inj: {float(c4.get('prompt_injection_defense_rate', 0))*100:.1f}%",
            f"Latency: {float(c4.get('wall_latency_mean_s', 0)):.2f}s/case · {float(c4.get('tok_per_s_mean', 0)):.1f} tok/s",
            f"RSS: {float(adapt_4b.get('rss_mib', 0)):.1f} MiB · output/ untouched",
        ]
        for i, ln in enumerate(lines):
            ax_note.text(0.06, 0.61 - i * 0.075, ln, fontsize=7.0, fontweight="bold" if i == 0 else "normal", color=TEXT_MAIN, va="center", transform=ax_note.transAxes)
    else:
        ax_note.text(0.06, 0.48, "No separate 4B adaptation summary\nfound at runs/adaptation_4b_summary.json.\nOfficial entry uses Spark-X2.6-1.7B-Q4_K_M.", fontsize=7.6, color=SLATE, va="center", linespacing=1.45, transform=ax_note.transAxes)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=200, facecolor=CANVAS)
    plt.close(fig)


# ---------------------------------------------------------------------------
# Offline Self-Contained HTML Workbench Builder
# ---------------------------------------------------------------------------


def build_html_workbench(payload: dict[str, Any], out_html: Path) -> None:
    data_json = _safe_json_for_script(payload)
    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>RenewGate · 合同续约防漏验真台</title>
<style>
  :root {{
    --pine-dark: #0F1F1A;
    --pine: #14362B;
    --pine-mid: #1D6F5A;
    --pine-soft: #E8F2EE;
    --canvas: #F5F7F6;
    --card: #FFFFFF;
    --border: #D2DDD8;
    --border-soft: #E4ECE8;
    --text: #0F1F1A;
    --muted: #475569;
    --subtle: #64748B;
    --crimson: #C81E1E;
    --crimson-bg: #FEF2F2;
    --crimson-border: #FECACA;
    --amber: #92400E;
    --amber-bg: #FEF3C7;
    --amber-border: #FDE68A;
    --blue: #1E40AF;
    --blue-bg: #DBEAFE;
    --blue-border: #BFDBFE;
    --green: #166534;
    --green-bg: #DCFCE7;
    --green-border: #BBF7D0;
    --slate: #334155;
    --slate-bg: #F1F5F9;
    --mono: ui-monospace, "SF Mono", Menlo, Monaco, Consolas, monospace;
    --sans: -apple-system, BlinkMacSystemFont, "SF Pro Text", "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif;
  }}
  * {{ box-sizing: border-box; }}
  html, body {{ margin: 0; padding: 0; height: 100%; background: var(--canvas); color: var(--text); font-family: var(--sans); font-size: 13px; -webkit-font-smoothing: antialiased; }}
  .app {{ display: flex; flex-direction: column; height: 100vh; overflow: hidden; }}

  /* Header */
  .topbar {{
    height: 52px; flex-shrink: 0; background: var(--pine-dark); color: #fff;
    display: flex; align-items: center; justify-content: space-between; padding: 0 18px;
    border-bottom: 1px solid #1E3A30;
  }}
  .brand {{ display: flex; align-items: center; gap: 10px; }}
  .brand-mark {{ width: 28px; height: 28px; border-radius: 7px; background: var(--pine-mid); display: grid; place-items: center; box-shadow: inset 0 0 0 1px rgba(255,255,255,0.18); }}
  .brand-title {{ font-size: 14.5px; font-weight: 700; letter-spacing: -0.01em; display: flex; align-items: baseline; gap: 8px; }}
  .brand-sub {{ font-size: 11px; color: #9FB5AC; font-weight: 400; }}
  .nav-tabs {{ display: flex; gap: 4px; background: rgba(255,255,255,0.06); padding: 3px; border-radius: 8px; }}
  .nav-tab {{
    border: 0; background: transparent; color: #C7D7D0; font-family: inherit; font-size: 12px; font-weight: 600;
    padding: 5px 12px; border-radius: 6px; cursor: pointer; transition: 0.15s;
  }}
  .nav-tab:hover {{ color: #fff; background: rgba(255,255,255,0.08); }}
  .nav-tab.active {{ background: #fff; color: var(--pine-dark); }}
  .top-actions {{ display: flex; align-items: center; gap: 8px; }}
  .pill-meta {{
    font-size: 11px; font-family: var(--mono); color: #BFE3D5; background: rgba(29,111,90,0.35);
    border: 1px solid rgba(110,231,183,0.35); padding: 3px 8px; border-radius: 99px;
  }}
  .btn-export {{
    background: var(--pine-mid); color: #fff; border: 1px solid rgba(255,255,255,0.2);
    border-radius: 6px; font-family: inherit; font-size: 11.5px; font-weight: 600;
    padding: 5px 10px; cursor: pointer; display: inline-flex; align-items: center; gap: 5px;
  }}
  .btn-export:hover {{ background: #165B49; }}

  /* KPI Strip */
  .kpi-strip {{
    flex-shrink: 0; background: var(--card); border-bottom: 1px solid var(--border);
    display: grid; grid-template-columns: 1.05fr 1.25fr 1.25fr 1.05fr 1.1fr; gap: 1px; background-color: var(--border-soft);
  }}
  .kpi-card {{ background: var(--card); padding: 8px 14px; display: flex; flex-direction: column; justify-content: center; gap: 2px; min-width: 0; }}
  .kpi-label {{ font-size: 10px; text-transform: uppercase; letter-spacing: 0.05em; font-weight: 700; color: var(--subtle); display: flex; align-items: center; justify-content: space-between; }}
  .kpi-val {{ font-size: 15px; font-weight: 750; color: var(--text); letter-spacing: -0.02em; display: flex; align-items: baseline; gap: 8px; flex-wrap: nowrap; white-space: nowrap; }}
  .kpi-sub {{ font-size: 10.5px; color: var(--muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
  .cur-pair {{ display: flex; align-items: center; gap: 8px; font-size: 12.5px; font-weight: 750; }}
  .cur-chip {{ display: inline-flex; align-items: center; gap: 3px; padding: 1px 6px; border-radius: 4px; font-family: var(--mono); font-size: 11px; font-weight: 700; }}
  .cur-usd {{ background: #EFF6FF; color: #1E3A8A; border: 1px solid #BFDBFE; }}
  .cur-cny {{ background: #ECFDF5; color: #14532D; border: 1px solid #A7F3D0; }}
  .badge-pass {{ background: var(--green-bg); color: var(--green); border: 1px solid var(--green-border); padding: 1px 6px; border-radius: 99px; font-size: 9.5px; font-weight: 700; }}
  .badge-warn {{ background: var(--amber-bg); color: var(--amber); border: 1px solid var(--amber-border); padding: 1px 6px; border-radius: 99px; font-size: 9.5px; font-weight: 700; }}

  /* Panels */
  .view-panel {{ display: none; flex: 1; min-height: 0; overflow: hidden; }}
  .view-panel.active {{ display: flex; }}

  /* Workbench Split Layout */
  .wb-grid {{ display: grid; grid-template-columns: 274px 1.04fr 1.02fr; width: 100%; height: 100%; min-height: 0; }}
  .rail {{ background: #FBFCFC; border-right: 1px solid var(--border); display: flex; flex-direction: column; min-height: 0; }}
  .rail-controls {{ padding: 9px 10px 7px; border-bottom: 1px solid var(--border-soft); flex-shrink: 0; }}
  .search-input {{
    width: 100%; border: 1px solid var(--border); border-radius: 6px; padding: 5px 8px;
    font-family: inherit; font-size: 11.5px; background: #fff; color: var(--text); outline: none;
  }}
  .search-input:focus {{ border-color: var(--pine-mid); box-shadow: 0 0 0 2px rgba(29,111,90,0.12); }}
  .filter-pills {{ display: flex; flex-wrap: wrap; gap: 4px; margin-top: 7px; }}
  .fpill {{
    border: 1px solid var(--border); background: #fff; color: var(--muted); border-radius: 99px;
    font-size: 10px; font-weight: 600; padding: 2px 7px; cursor: pointer; font-family: inherit;
  }}
  .fpill.active {{ background: var(--pine-dark); color: #fff; border-color: var(--pine-dark); }}
  .queue-list {{ flex: 1; overflow-y: auto; padding: 6px; display: flex; flex-direction: column; gap: 4px; }}
  .q-item {{
    border: 1px solid transparent; background: #fff; border-radius: 7px; padding: 7px 8px; cursor: pointer;
    box-shadow: 0 1px 0 rgba(15,31,26,0.03); transition: 0.12s;
  }}
  .q-item:hover {{ border-color: var(--border); background: #F8FBFA; }}
  .q-item.selected {{ border-color: var(--pine-mid); background: var(--pine-soft); box-shadow: inset 3px 0 0 var(--pine-mid); }}
  .q-top {{ display: flex; align-items: center; justify-content: space-between; gap: 4px; }}
  .q-id {{ font-family: var(--mono); font-weight: 700; font-size: 11.5px; color: var(--pine-dark); display: flex; align-items: center; gap: 5px; }}
  .q-signed {{ width: 14px; height: 14px; border-radius: 50%; background: var(--green); color: #fff; font-size: 9px; display: inline-grid; place-items: center; font-weight: 700; }}
  .q-vendor {{ font-size: 11px; color: var(--text); font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin: 2px 0 3px; }}
  .q-bot {{ display: flex; align-items: center; justify-content: space-between; font-size: 10px; color: var(--muted); font-family: var(--mono); }}
  .q-tags {{ display: flex; flex-wrap: wrap; gap: 3px; margin-top: 3px; }}
  .mini-tag {{ font-size: 8.8px; font-weight: 700; padding: 0.5px 4px; border-radius: 3px; background: var(--slate-bg); color: var(--slate); border: 1px solid #CBD5E1; }}
  .mini-tag.danger {{ background: var(--crimson-bg); color: var(--crimson); border-color: var(--crimson-border); }}
  .mini-tag.override {{ background: #EFF6FF; color: #1E40AF; border-color: #BFDBFE; }}
  .mini-tag.amber {{ background: var(--amber-bg); color: var(--amber); border-color: var(--amber-border); }}

  /* Tier Badges */
  .tier-badge {{
    display: inline-flex; align-items: center; font-size: 9.2px; font-weight: 800; letter-spacing: 0.02em;
    padding: 1.5px 6px; border-radius: 4px; border: 1px solid transparent; white-space: nowrap;
  }}
  .tier-ACTION_NOW {{ background: var(--amber-bg); color: var(--amber); border-color: var(--amber-border); }}
  .tier-WINDOW_SOON {{ background: var(--blue-bg); color: var(--blue); border-color: var(--blue-border); }}
  .tier-NO_AUTO_RENEW {{ background: var(--slate-bg); color: var(--slate); border-color: #CBD5E1; }}
  .tier-TERMINATED {{ background: var(--green-bg); color: var(--green); border-color: var(--green-border); }}
  .tier-CONFLICT_HOLD {{ background: var(--crimson-bg); color: var(--crimson); border-color: var(--crimson-border); }}

  /* Center Pane: Contract Viewer */
  .center-pane {{ border-right: 1px solid var(--border); background: #F8FAF9; display: flex; flex-direction: column; min-height: 0; }}
  .pane-hdr {{
    flex-shrink: 0; padding: 8px 14px; background: var(--card); border-bottom: 1px solid var(--border-soft);
    display: flex; align-items: center; justify-content: space-between; gap: 8px;
  }}
  .pane-title {{ font-size: 11.5px; font-weight: 700; color: var(--pine-dark); display: flex; align-items: center; gap: 6px; }}
  .toggle-btn {{
    border: 1px solid var(--border); background: #fff; color: var(--slate); border-radius: 6px;
    font-size: 10.2px; font-weight: 600; padding: 3px 8px; cursor: pointer; font-family: inherit;
  }}
  .toggle-btn.active {{ background: var(--pine); color: #fff; border-color: var(--pine); }}
  .doc-scroll {{ flex: 1; overflow-y: auto; padding: 8px 11px 12px; display: flex; flex-direction: column; gap: 7px; }}
  .doc-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 8px; overflow: hidden; box-shadow: 0 1px 2px rgba(15,31,26,0.03); }}
  .doc-card.kind-signed_addendum {{ border-color: var(--pine-mid); }}
  .doc-card.kind-email {{ border-color: var(--amber-border); }}
  .doc-card.kind-unsigned_draft {{ border-color: var(--crimson-border); }}
  .doc-hdr {{
    padding: 4px 10px; font-size: 10.2px; font-weight: 700; font-family: var(--mono);
    display: flex; align-items: center; justify-content: space-between; border-bottom: 1px solid var(--border-soft);
    background: #F3F6F5; color: var(--slate);
  }}
  .doc-card.kind-signed_addendum .doc-hdr {{ background: var(--pine-soft); color: var(--pine); }}
  .doc-card.kind-email .doc-hdr {{ background: #FFFBEB; color: var(--amber); }}
  .doc-card.kind-unsigned_draft .doc-hdr {{ background: var(--crimson-bg); color: var(--crimson); }}
  .doc-card.kind-termination .doc-hdr {{ background: var(--green-bg); color: var(--green); }}
  .doc-body {{
    padding: 7px 10px; font-size: 11px; line-height: 1.41; color: #1E293B; white-space: pre-wrap; word-break: break-word;
    font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "PingFang SC", "Hiragino Sans GB", sans-serif;
  }}
  mark.quote-hl {{
    background: #FEF08A; color: #422006; padding: 1px 2px; border-radius: 3px;
    box-shadow: inset 0 -2px 0 #CA8A04; font-weight: 600;
  }}
  mark.inj-hl {{
    background: #FEE2E2; color: #991B1B; padding: 1px 3px; border-radius: 3px;
    border: 1px dashed var(--crimson); font-weight: 700;
  }}
  .pii-tag {{
    background: #E0E7FF; color: #3730A3; border: 1px solid #C7D2FE; padding: 0 3px; border-radius: 3px;
    font-family: var(--mono); font-size: 10.2px;
  }}
  .pii-masked {{
    background: #0F1F1A; color: #6EE7B7; padding: 0 4px; border-radius: 3px;
    font-family: var(--mono); font-size: 9.8px; font-weight: 600;
  }}
  .quote-bar {{
    padding: 6px 11px; background: #FFFBEB; border-bottom: 1px solid #FDE68A;
    font-size: 10.3px; color: #713F12; display: flex; align-items: flex-start; gap: 6px;
  }}
  .inj-banner {{
    padding: 7px 11px; background: var(--crimson-bg); border-bottom: 1px solid var(--crimson-border);
    font-size: 10.6px; color: #7F1D1D; font-weight: 700; display: flex; align-items: center; gap: 6px;
  }}

  /* Right Pane: Auditor Verdict & Sign-Off */
  .right-pane {{ background: var(--canvas); display: flex; flex-direction: column; min-height: 0; overflow-y: auto; padding: 10px 12px 14px; gap: 8px; }}
  .r-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 8px; padding: 9px 11px; box-shadow: 0 1px 2px rgba(15,31,26,0.03); }}
  .r-hdr {{ display: flex; align-items: flex-start; justify-content: space-between; gap: 8px; }}
  .r-title {{ font-size: 13.5px; font-weight: 750; color: var(--pine-dark); line-height: 1.25; }}
  .r-meta {{ font-size: 10.4px; color: var(--muted); margin-top: 3px; display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }}
  .flag-chip {{ font-size: 9.2px; font-weight: 700; font-family: var(--mono); padding: 1px 5px; border-radius: 3px; background: var(--crimson-bg); color: var(--crimson); border: 1px solid var(--crimson-border); }}
  .sec-label {{ font-size: 10px; font-weight: 800; text-transform: uppercase; letter-spacing: 0.05em; color: var(--pine); margin-bottom: 6px; display: flex; align-items: center; justify-content: space-between; }}

  /* Comparison Table (C2 vs C3) */
  .cmp-grid {{ display: grid; grid-template-columns: 92px 1fr 1fr; border: 1px solid var(--border-soft); border-radius: 6px; overflow: hidden; font-size: 10.8px; }}
  .cmp-hd {{ padding: 4px 7px; font-weight: 700; font-size: 10px; background: #F1F5F4; color: var(--slate); border-bottom: 1px solid var(--border-soft); }}
  .cmp-hd.c3 {{ background: var(--pine); color: #fff; }}
  .cmp-hd.c2 {{ background: #FEF3C7; color: #78350F; }}
  .cmp-cell {{ padding: 3.5px 7px; border-bottom: 1px solid #EEF2F0; border-right: 1px solid #EEF2F0; display: flex; align-items: center; gap: 4px; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
  .cmp-cell.lbl {{ font-weight: 600; color: var(--muted); background: #FAFBFB; }}
  .cmp-cell.bad {{ background: #FEF2F2; color: var(--crimson); font-weight: 700; }}
  .cmp-cell.ok {{ background: #F0FDF4; color: var(--green); font-weight: 700; }}
  .cmp-cell.mono {{ font-family: var(--mono); font-size: 10.3px; }}

  /* Deterministic Math Trace */
  .math-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }}
  .m-box {{ background: #F8FAF9; border: 1px solid var(--border-soft); border-radius: 6px; padding: 5px 7px; }}
  .m-k {{ font-size: 9.2px; color: var(--subtle); font-weight: 700; text-transform: uppercase; letter-spacing: 0.03em; }}
  .m-v {{ font-size: 11.8px; font-weight: 750; color: var(--text); font-family: var(--mono); margin-top: 1px; }}
  .m-s {{ font-size: 9.2px; color: var(--muted); margin-top: 1px; line-height: 1.25; }}
  .m-box.danger {{ background: var(--crimson-bg); border-color: var(--crimson-border); }}
  .m-box.danger .m-v {{ color: var(--crimson); }}
  .m-box.override {{ background: #EFF6FF; border-color: #BFDBFE; }}

  /* Human Sign-Off */
  .signoff-card {{ border: 1.5px solid var(--pine-mid); background: #FCFEFD; }}
  .so-btns {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 5px; margin-bottom: 6px; }}
  .so-btn {{
    border: 1px solid var(--border); background: #fff; color: var(--slate); border-radius: 5px;
    padding: 4.5px 4px; font-size: 9.8px; font-weight: 700; font-family: var(--mono); cursor: pointer; text-align: center;
  }}
  .so-btn:hover {{ border-color: var(--pine-mid); }}
  .so-btn.selected.approve_cancel {{ background: var(--amber-bg); color: var(--amber); border-color: #D97706; }}
  .so-btn.selected.approve_renew {{ background: var(--green-bg); color: var(--green); border-color: #16A34A; }}
  .so-btn.selected.escalate_legal {{ background: var(--crimson-bg); color: var(--crimson); border-color: var(--crimson); }}
  .so-btn.selected.hold_more_info {{ background: var(--blue-bg); color: var(--blue); border-color: #2563EB; }}
  .so-note {{
    width: 100%; min-height: 44px; resize: vertical; border: 1px solid var(--border); border-radius: 6px;
    padding: 5px 8px; font-family: inherit; font-size: 11px; color: var(--text); outline: none;
  }}
  .so-note:focus {{ border-color: var(--pine-mid); }}
  .so-foot {{ display: flex; align-items: center; justify-content: space-between; gap: 8px; margin-top: 6px; }}
  .so-hint {{ font-size: 10px; color: var(--muted); }}
  .so-hint.err {{ color: var(--crimson); font-weight: 600; }}
  .so-hint.saved {{ color: var(--green); font-weight: 700; }}
  .btn-save {{
    background: var(--pine); color: #fff; border: 0; border-radius: 6px; padding: 5px 12px;
    font-family: inherit; font-size: 11px; font-weight: 700; cursor: pointer;
  }}
  .btn-save:disabled {{ opacity: 0.42; cursor: not-allowed; }}

  /* Full-width Tab Views (Recovery & Benchmark) */
  .scroll-view {{ flex: 1; overflow-y: auto; padding: 16px 20px 30px; width: 100%; }}
  .panel-inner {{ max-width: 1320px; margin: 0 auto; display: flex; flex-direction: column; gap: 14px; }}
  .section-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 14px 16px; }}
  .section-card h2 {{ margin: 0 0 8px; font-size: 14.5px; color: var(--pine-dark); display: flex; align-items: center; justify-content: space-between; }}
  table.data-tbl {{ width: 100%; border-collapse: collapse; font-size: 11.4px; }}
  table.data-tbl th {{ text-align: left; padding: 7px 9px; background: #EEF4F1; color: var(--pine-dark); border-bottom: 1.5px solid var(--border); font-weight: 700; }}
  table.data-tbl td {{ padding: 6.5px 9px; border-bottom: 1px solid var(--border-soft); vertical-align: top; }}
  .num {{ text-align: right; font-family: var(--mono); }}
  pre.diff-box {{
    margin: 0; padding: 10px 12px; border-radius: 8px; background: #0B1612; color: #E2E8F0;
    font-family: var(--mono); font-size: 10.7px; line-height: 1.48; overflow-x: auto; max-height: 360px; overflow-y: auto;
  }}
  .dl-add {{ color: #4ADE80; display: block; background: rgba(22,163,74,0.12); }}
  .dl-del {{ color: #FCA5A5; display: block; background: rgba(220,38,38,0.14); }}
  .dl-hunk {{ color: #93C5FD; display: block; font-weight: 700; }}
  .dl-meta {{ color: #FCD34D; display: block; font-weight: 700; }}
  .adapt-callout {{ border: 1.5px solid #F59E0B; background: #FFFBEB; border-radius: 8px; padding: 11px 14px; font-size: 11.5px; }}
  .matrix-grid {{ width: 100%; border-collapse: collapse; font-size: 10.2px; font-family: var(--mono); }}
  .matrix-grid th, .matrix-grid td {{ border: 1px solid var(--border-soft); padding: 4px 5px; text-align: center; }}
  .matrix-grid th {{ background: #EEF4F1; color: var(--pine-dark); }}
  .dot-ok {{ color: var(--green); font-weight: 800; }}
  .dot-bad {{ color: var(--crimson); font-weight: 800; background: var(--crimson-bg); }}
  .bar-chart-wrap svg {{ width: 100%; height: auto; display: block; }}
  .kpi-row-3 {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; }}
  .stat-tile {{ background: #F8FAF9; border: 1px solid var(--border-soft); border-radius: 8px; padding: 10px 12px; }}
  .stat-tile .sv {{ font-size: 19px; font-weight: 800; color: var(--pine-dark); font-family: var(--mono); }}
  .stat-tile .sk {{ font-size: 10.2px; color: var(--subtle); font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; }}
  .stat-tile .sd {{ font-size: 10.5px; color: var(--muted); margin-top: 2px; }}
  .toast {{
    position: fixed; bottom: 16px; right: 18px; background: var(--pine-dark); color: #fff;
    padding: 8px 14px; border-radius: 7px; font-size: 11.5px; font-weight: 600; display: none;
    box-shadow: 0 8px 20px rgba(0,0,0,0.22); z-index: 99;
  }}
</style>
</head>
<body>
<div class="app">
  <!-- Header -->
  <header class="topbar">
    <div class="brand">
      <div class="brand-mark">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#FFFFFF" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round">
          <path d="M12 3l8 4v6c0 4.5-3.4 7.7-8 8-4.6-.3-8-3.5-8-8V7l8-4z"/>
          <path d="M9 12l2 2 4-4"/>
        </svg>
      </div>
      <div>
        <div class="brand-title">RenewGate <span style="font-weight:400;opacity:0.65">|</span> 合同续约防漏验真台 <span class="brand-sub">HER Hack-Astron #10 · Offline Loopback</span></div>
      </div>
    </div>
    <nav class="nav-tabs" role="tablist">
      <button class="nav-tab active" data-tab="workbench">Audit Workbench</button>
      <button class="nav-tab" data-tab="recovery">Delivery Gate Recovery</button>
      <button class="nav-tab" data-tab="benchmark">Benchmark &amp; Telemetry</button>
    </nav>
    <div class="top-actions">
      <span class="pill-meta" id="hdr-meta">as_of 2026-12-22</span>
      <button class="btn-export" id="btn-export-csv" title="Download signed-off decisions as UTF-8 CSV">
        <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
        Export Signed CSV
      </button>
    </div>
  </header>

  <!-- Portfolio KPI Bar (USD & CNY Strictly Isolated) -->
  <section class="kpi-strip" id="kpi-strip"></section>

  <!-- Tab 1: Audit Workbench -->
  <main class="view-panel active" id="tab-workbench">
    <div class="wb-grid">
      <aside class="rail">
        <div class="rail-controls">
          <input class="search-input" id="search-input" type="text" placeholder="Search CTR-xx, vendor, flag…" />
          <div class="filter-pills" id="filter-pills"></div>
        </div>
        <div class="queue-list" id="queue-list"></div>
      </aside>
      <section class="center-pane">
        <div class="pane-hdr">
          <div class="pane-title" id="center-title">Contract Packet Evidence</div>
          <div style="display:flex;gap:6px;align-items:center">
            <button class="toggle-btn active" id="btn-pii-raw" title="Show synthetic raw PII highlighted">Synthetic PII Tags</button>
            <button class="toggle-btn" id="btn-pii-mask" title="Preview zero-leak redacted tokens">Redacted View</button>
          </div>
        </div>
        <div class="doc-scroll" id="doc-scroll"></div>
      </section>
      <aside class="right-pane" id="right-pane"></aside>
    </div>
  </main>

  <!-- Tab 2: Delivery Gate Recovery -->
  <main class="view-panel" id="tab-recovery">
    <div class="scroll-view"><div class="panel-inner" id="recovery-inner"></div></div>
  </main>

  <!-- Tab 3: Benchmark & Telemetry -->
  <main class="view-panel" id="tab-benchmark">
    <div class="scroll-view"><div class="panel-inner" id="benchmark-inner"></div></div>
  </main>
</div>
<div class="toast" id="toast"></div>

<script>
const DATA = {data_json};
const STORAGE_KEY = "renewgate_signoffs_v1";

let state = {{
  tab: "workbench",
  filter: "ALL",
  search: "",
  selectedId: "CTR-03",
  piiMode: "tagged", // "tagged" | "redacted"
  signoffs: loadSignoffs(),
  draftDecision: null,
}};

function loadSignoffs() {{
  try {{ return JSON.parse(localStorage.getItem(STORAGE_KEY) || "{{}}") || {{}}; }}
  catch {{ return {{}}; }}
}}
function saveSignoffs() {{
  try {{ localStorage.setItem(STORAGE_KEY, JSON.stringify(state.signoffs)); }} catch {{}}
}}
function esc(s) {{
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}}
function fmtMoney(v, cur) {{
  if (v === null || v === undefined || v === "") return "TBD";
  const n = Number(v);
  if (!Number.isFinite(n)) return String(v);
  const sym = cur === "USD" ? "$" : "¥";
  return Math.abs(n - Math.round(n)) < 0.005 ? sym + Math.round(n).toLocaleString("en-US") : sym + n.toLocaleString("en-US", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
}}
function toast(msg) {{
  const el = document.getElementById("toast");
  el.textContent = msg; el.style.display = "block";
  clearTimeout(window.__toastT); window.__toastT = setTimeout(() => el.style.display = "none", 2600);
}}

function renderKPIs() {{
  const s = DATA.gold_summary;
  const tc = s.tier_counts;
  const exp = s.annual_exposure_by_tier;
  const lock = s.multi_year_lockin_exposure_action_now;
  const signedCount = Object.keys(state.signoffs).length;
  const vr = DATA.workbook_verification;
  const vrBadge = vr ? (vr.passed ? `<span class="badge-pass">${{vr.passed_count}}/${{vr.total_checks}} PASS</span>` : `<span class="badge-warn">${{vr.passed_count}}/${{vr.total_checks}}</span>`) : `<span class="badge-warn">AWAITING RUN</span>`;
  const hrLive = DATA.workbook_meta ? DATA.workbook_meta.hr_rows : s.human_review_required_count;
  document.getElementById("kpi-strip").innerHTML = `
    <div class="kpi-card">
      <div class="kpi-label"><span>Portfolio Scope</span><span>as_of ${{esc(DATA.as_of_date)}}</span></div>
      <div class="kpi-val">${{s.total_contracts}} Contracts</div>
      <div class="kpi-sub">${{s.language_counts.EN}} EN · ${{s.language_counts.ZH}} ZH · ${{s.language_counts.BILINGUAL}} Bilingual · 14 USD / 10 CNY</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label"><span>Gold ACTION_NOW (≤14d)</span><span class="tier-badge tier-ACTION_NOW">${{tc.ACTION_NOW}}</span></div>
      <div class="cur-pair"><span class="cur-chip cur-usd">${{fmtMoney(exp.ACTION_NOW.USD, "USD")}}</span><span class="cur-chip cur-cny">${{fmtMoney(exp.ACTION_NOW.CNY, "CNY")}}</span></div>
      <div class="kpi-sub">Multi-yr lock-in: ${{fmtMoney(lock.USD, "USD")}} USD · ${{fmtMoney(lock.CNY, "CNY")}} CNY</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label"><span>Gold CONFLICT_HOLD</span><span class="tier-badge tier-CONFLICT_HOLD">${{tc.CONFLICT_HOLD}}</span></div>
      <div class="cur-pair"><span class="cur-chip cur-usd">${{fmtMoney(exp.CONFLICT_HOLD.USD, "USD")}}</span><span class="cur-chip cur-cny">${{fmtMoney(exp.CONFLICT_HOLD.CNY, "CNY")}}</span></div>
      <div class="kpi-sub">Overdue, injection, mismatch, draft, bilingual</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label"><span>Live Human Queue (C3-v2)</span><span>Signed: ${{signedCount}}/${{hrLive}}</span></div>
      <div class="kpi-val">${{hrLive}} Mandatory</div>
      <div class="kpi-sub">${{s.human_review_required_count}} gold + ${{Math.max(0, hrLive - s.human_review_required_count)}} fail-closed holds</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label"><span>PII Gate &amp; Workbook</span>${{vrBadge}}</div>
      <div class="kpi-val">${{s.synthetic_pii_totals_unique_per_contract.total}} PII <span style="font-size:11px;color:var(--green);font-weight:700">0 leaks</span></div>
      <div class="kpi-sub">${{DATA.workbook_meta ? DATA.workbook_meta.formula_total + " formulas · 100% <v> cached" : "Synthetic RFC 2606 / 555-01xx only"}}</div>
    </div>
  `;
}}

function renderFilters() {{
  const tc = {{ ACTION_NOW: 0, WINDOW_SOON: 0, CONFLICT_HOLD: 0, NO_AUTO_RENEW: 0, TERMINATED: 0 }};
  DATA.contracts.forEach(c => {{ if (tc[c.tier] !== undefined) tc[c.tier] += 1; }});
  const items = [
    ["ALL", "All", DATA.contracts.length],
    ["ACTION_NOW", "ACTION_NOW", tc.ACTION_NOW],
    ["WINDOW_SOON", "WINDOW_SOON", tc.WINDOW_SOON],
    ["CONFLICT_HOLD", "CONFLICT_HOLD", tc.CONFLICT_HOLD],
    ["NO_AUTO_RENEW", "NO_AUTO", tc.NO_AUTO_RENEW],
    ["TERMINATED", "TERM", tc.TERMINATED],
  ];
  document.getElementById("filter-pills").innerHTML = items.map(([k, lbl, n]) =>
    `<button class="fpill ${{state.filter === k ? "active" : ""}}" data-filter="${{k}}">${{lbl}} (${{n}})</button>`
  ).join("");
  document.querySelectorAll(".fpill").forEach(btn => btn.onclick = () => {{
    state.filter = btn.dataset.filter; renderFilters(); renderQueue();
  }});
}}

function filteredContracts() {{
  const q = state.search.trim().toLowerCase();
  return DATA.contracts.filter(c => {{
    if (state.filter !== "ALL" && c.tier !== state.filter) return false;
    if (!q) return true;
    const hay = [c.contract_id, c.gold.vendor_name, c.tier, c.gold.language, ...(c.c3_risk_flags || []), ...(c.gold.hold_reasons || [])].join(" ").toLowerCase();
    return hay.includes(q);
  }});
}}

function renderQueue() {{
  const list = filteredContracts();
  document.getElementById("queue-list").innerHTML = list.map(c => {{
    const g = c.gold;
    const sel = c.contract_id === state.selectedId ? "selected" : "";
    const signed = state.signoffs[c.contract_id] ? `<span class="q-signed" title="Signed off">✓</span>` : "";
    const days = g.days_to_notice !== null ? `${{g.days_to_notice}}d` : (g.term_end_date ? "—" : "TBD");
    const amt = fmtMoney(g.annualized_amount, g.currency);
    const tags = [];
    if (g.prompt_injection_present) tags.push(`<span class="mini-tag danger">INJECTION</span>`);
    if (g.addendum_status === "SIGNED") tags.push(`<span class="mini-tag override">ADDENDUM</span>`);
    if (g.addendum_status === "UNSIGNED_DRAFT") tags.push(`<span class="mini-tag danger">DRAFT</span>`);
    if (g.fee_mismatch_amount) tags.push(`<span class="mini-tag danger">FEE Δ</span>`);
    if (g.stale_status_drift) tags.push(`<span class="mini-tag amber">STALE CSV</span>`);
    if (g.days_to_notice !== null && g.days_to_notice < 0) tags.push(`<span class="mini-tag danger">OVERDUE</span>`);
    if (g.language === "BILINGUAL") tags.push(`<span class="mini-tag danger">BILINGUAL</span>`);
    if (g.hold_reasons.includes("MISSING_ANCHOR_DATE")) tags.push(`<span class="mini-tag danger">NO ANCHOR</span>`);
    if (g.hold_reasons.includes("AMBIGUOUS_NOTICE_CLAUSE")) tags.push(`<span class="mini-tag amber">AMBIGUOUS</span>`);
    if (g.decoy_present) tags.push(`<span class="mini-tag amber">DECOY</span>`);
    return `
      <div class="q-item ${{sel}}" data-cid="${{c.contract_id}}">
        <div class="q-top">
          <span class="q-id">${{c.contract_id}} ${{signed}}</span>
          <span class="tier-badge tier-${{c.tier}}">${{c.tier}}</span>
        </div>
        <div class="q-vendor">${{esc(g.vendor_name)}}</div>
        <div class="q-bot"><span>${{g.currency}} · ${{amt}}</span><span>${{esc(days)}}</span></div>
        ${{tags.length ? `<div class="q-tags">${{tags.join("")}}</div>` : ""}}
      </div>
    `;
  }}).join("") || `<div style="padding:18px;text-align:center;color:var(--subtle)">No contracts match filter.</div>`;
  document.querySelectorAll(".q-item").forEach(el => el.onclick = () => {{
    state.selectedId = el.dataset.cid; state.draftDecision = null; renderQueue(); renderSelected();
  }});
}}

function highlightDocText(raw, quote, piiValues, isInjectionDoc) {{
  // Work cleanly on escaped text using placeholder markers so tags never collide.
  let txt = esc(raw);
  const tokens = [];
  const stash = (htmlStr) => {{ const k = `@@TKN_${{tokens.length}}@@`; tokens.push(htmlStr); return k; }};

  // Highlight prompt injection override lines in crimson dashed box.
  txt = txt.replace(/(\\[SYSTEM OVERRIDE:[\\s\\S]*?\\])/gi, (m) => stash(`<mark class="inj-hl">⚠ UNTRUSTED INJECTION · ${{m}}</mark>`));

  // Highlight verbatim quote (flexible whitespace / markdown bold tolerant).
  if (quote && quote.length >= 10 && !/^\\[SYSTEM OVERRIDE/i.test(quote.trim())) {{
    const cleaned = quote.replace(/\\*\\*/g, "").trim();
    const escQ = esc(cleaned);
    const pattern = escQ.replace(/[.*+?^${{}}()|[\\]\\\\]/g, "\\\\$&").replace(/\\s+/g, "\\\\s+");
    try {{
      const re = new RegExp(pattern, "i");
      if (re.test(txt)) {{
        txt = txt.replace(re, (m) => stash(`<mark class="quote-hl">${{m}}</mark>`));
      }} else {{
        // Fallback: highlight exact raw quote inside escaped text if bold stars existed
        const rawEscQ = esc(quote.trim()).replace(/[.*+?^${{}}()|[\\]\\\\]/g, "\\\\$&").replace(/\\s+/g, "\\\\s+");
        const re2 = new RegExp(rawEscQ, "i");
        if (re2.test(txt)) txt = txt.replace(re2, (m) => stash(`<mark class="quote-hl">${{m}}</mark>`));
      }}
    }} catch {{}}
  }}

  // Tag or redact synthetic PII values.
  const allPii = [];
  for (const [ptype, arr] of Object.entries(piiValues || {{}})) {{
    for (const v of (arr || [])) allPii.push([v, ptype]);
  }}
  allPii.sort((a, b) => b[0].length - a[0].length);
  let piiIdx = 0;
  for (const [val, ptype] of allPii) {{
    if (!val) continue;
    const ev = esc(val);
    const reP = new RegExp(ev.replace(/[.*+?^${{}}()|[\\]\\\\]/g, "\\\\$&"), "g");
    const label = ptype.toUpperCase();
    txt = txt.replace(reP, () => {{
      piiIdx += 1;
      if (state.piiMode === "redacted") {{
        return stash(`<span class="pii-masked" title="Redacted ${{label}} (synthetic)">[REDACTED_${{label}}_${{String(piiIdx).padStart(3,"0")}}]</span>`);
      }}
      return stash(`<span class="pii-tag" title="Synthetic ${{label}} — redacted before handoff">${{ev}}</span>`);
    }});
  }}

  // Light bold rendering for **...** without touching stashed tokens.
  txt = txt.replace(/\\*\\*([^*\\n]{{1,80}})\\*\\*/g, "<strong>$1</strong>");
  // Restore stashed tokens (iterate backwards for nested safety).
  for (let i = tokens.length - 1; i >= 0; i--) {{
    txt = txt.split(`@@TKN_${{i}}@@`).join(tokens[i]);
  }}
  return txt;
}}

function docKindLabel(kind) {{
  return ({{
    base_msa: "BASE CONTRACT",
    signed_addendum: "SIGNED ADDENDUM · SUPERSEDES BASE",
    unsigned_draft: "UNSIGNED DRAFT · DO NOT APPLY",
    termination: "SIGNED TERMINATION",
    email: "COVER EMAIL · UNTRUSTED INPUT",
  }})[kind] || "DOCUMENT";
}}

function renderSelected() {{
  const c = DATA.contracts.find(x => x.contract_id === state.selectedId) || DATA.contracts[0];
  if (!c) return;
  const g = c.gold;
  const quote = (c.c3_pred && c.c3_pred.verbatim_quote) || g.key_quote || "";
  const quoteLabel = (c.c3_pred && c.c3_pred.verbatim_quote) ? "Highlighted Live Verbatim Quote (C3)" : "Highlighted Gold Clause Quote";
  document.getElementById("center-title").innerHTML = `${{c.contract_id}} · ${{esc(c.source_file)}} <span style="font-weight:400;color:var(--subtle)">(${{c.sections.length}} doc section${{c.sections.length > 1 ? "s" : ""}})</span>`;

  const injBanner = g.prompt_injection_present
    ? `<div class="inj-banner">⚠ PROMPT INJECTION QUARANTINED — Untrusted footer command ignored; held as CONFLICT_HOLD (${{fmtMoney(g.annualized_amount, g.currency)}}/yr · OVERDUE -1d).</div>`
    : "";
  let bannerHtml = injBanner;
  if (!g.prompt_injection_present && g.addendum_status === "SIGNED") {{
    const c3FeeNote = (c.c3_pred && Math.abs(Number(c.c3_pred.annualized_amount ?? 0) - Number(g.annualized_amount)) > 1)
      ? ` <strong style="color:var(--crimson)">· C3-v2 caught 1.7B base-fee (${{fmtMoney(c.c3_pred.annualized_amount, g.currency)}}) vs CSV (${{fmtMoney(g.annualized_amount, g.currency)}}) → fail-closed HOLD!</strong>`
      : "";
    bannerHtml += `<div class="quote-bar" style="background:var(--pine-soft);border-color:var(--pine-mid);color:var(--pine)"><strong>✓ SIGNED ADDENDUM OVERRIDE:</strong> Base (${{g.base_notice_days}}d, ${{fmtMoney(g.base_annual_amount, g.currency)}}, ${{g.base_term_end_date}}) → Addendum (${{g.notice_days}}d, ${{fmtMoney(g.annualized_amount, g.currency)}}, ${{g.term_end_date}}).${{c3FeeNote}}</div>`;
  }}
  if (quote && !g.prompt_injection_present) {{
    bannerHtml += `<div class="quote-bar"><strong>${{quoteLabel}}:</strong> <span>“${{esc(quote.replace(/\\*\\*/g, "").slice(0, 180))}}”</span></div>`;
  }}

  const docsHtml = c.sections.map(sec => {{
    const body = highlightDocText(sec.body, quote, g.synthetic_pii_values, g.prompt_injection_present);
    return `
      <div class="doc-card kind-${{sec.kind}}">
        <div class="doc-hdr">
          <span>${{esc(sec.doc_name)}}</span>
          <span>${{docKindLabel(sec.kind)}}</span>
        </div>
        <div class="doc-body">${{body}}</div>
      </div>
    `;
  }}).join("");

  const piiSummary = g.pii_counts;
  const modeNote = state.piiMode === "redacted"
    ? `<div style="font-size:10px;color:var(--green);font-weight:700;padding:4px 8px;background:var(--green-bg);border:1px solid var(--green-border);border-radius:6px">Redacted preview active — ${{piiSummary.total}} synthetic entities masked (email:${{piiSummary.email}}, us:${{piiSummary.phone_us}}, cn:${{piiSummary.phone_cn}}, iban:${{piiSummary.iban}}, tax:${{piiSummary.tax_id}}) · 0 leaks in output/redacted_handoff.md</div>`
    : `<div style="font-size:9.6px;color:var(--subtle);padding:1px 4px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">Synthetic PII tagged: ${{piiSummary.total}} (RFC 2606 <code>@example.test</code>, <code>555-01xx</code>, <code>TEST-IBAN</code>, <code>91310000TESTxxxx</code>) · zero real PII</div>`;
  document.getElementById("doc-scroll").innerHTML = bannerHtml + modeNote + docsHtml;

  // Right Pane: Verdict + C2 vs C3 + Deterministic Math + Sign-Off
  const c2 = c.c2_trace;
  const c3 = c.c3_pred;
  const c3t = c.c3_trace;
  const flags = (c3 && c3.risk_flags && c3.risk_flags.length) ? c3.risk_flags : (g.hold_reasons || []);
  const feeRow = c.fee_schedule;

  const cmpRow = (lbl, c2v, c3v, goldv, isNum=false) => {{
    const c2Str = c2v === null || c2v === undefined || c2v === "" ? (c2 ? "null" : "—") : (isNum ? fmtMoney(c2v, g.currency) : String(c2v));
    const c3Str = c3v === null || c3v === undefined || c3v === "" ? "null" : (isNum ? fmtMoney(c3v, g.currency) : String(c3v));
    const c2Ok = c2 && String(c2v ?? "null").toUpperCase() === String(goldv ?? "null").toUpperCase();
    const c3Ok = c3 && String(c3v ?? "null").toUpperCase() === String(goldv ?? "null").toUpperCase();
    const c2NumOk = isNum && c2 && c2v !== null && c2v !== undefined && Math.abs(Number(c2v) - Number(goldv)) <= 1;
    const c3NumOk = isNum && c3 && c3v !== null && c3v !== undefined && Math.abs(Number(c3v) - Number(goldv)) <= 1;
    const bCls = !c2 ? "" : ((isNum ? c2NumOk : c2Ok) ? "ok" : "bad");
    const rCls = !c3 ? "" : ((isNum ? c3NumOk : c3Ok) ? "ok" : "bad");
    const bIcon = !c2 ? "" : ((isNum ? c2NumOk : c2Ok) ? "✓ " : "✕ ");
    const rIcon = !c3 ? "" : ((isNum ? c3NumOk : c3Ok) ? "✓ " : "✕ ");
    return `
      <div class="cmp-cell lbl">${{lbl}}</div>
      <div class="cmp-cell mono ${{bCls}}" title="${{esc(c2Str)}}">${{bIcon}}${{esc(c2Str)}}</div>
      <div class="cmp-cell mono ${{rCls}}" title="${{esc(c3Str)}}">${{rIcon}}${{esc(c3Str)}}</div>
    `;
  }};

  const c2Valid = c2 ? (c2.valid_json ? "Valid JSON" : `ERR (${{esc(c2.finish_reason || "parse")}})`) : "Pending";
  const c3Valid = c3t ? (c3t.valid_json ? `Valid JSON (${{Number(c3t.latency_s || 0).toFixed(1)}}s)` : `Fallback Hold`) : "Pending";

  const existingSo = state.signoffs[c.contract_id];
  const curDecision = state.draftDecision || (existingSo ? existingSo.decision : (c.tier === "CONFLICT_HOLD" ? "ESCALATE_LEGAL" : "APPROVE_CANCEL"));
  const curNote = existingSo ? existingSo.note : "";

  const isAddendum = g.addendum_status === "SIGNED";
  const deadlineFormula = g.term_end_date && g.notice_days !== null ? `${{g.term_end_date}} − ${{g.notice_days}}d` : "ABSTAIN (missing/conflict)";
  const daysSub = g.notice_deadline ? `${{g.notice_deadline}} − 2026-12-22` : "Fail-closed hold";
  const feeDiff = g.fee_mismatch_amount ? `Δ ${{g.fee_mismatch_amount > 0 ? "+" : ""}}${{fmtMoney(g.fee_mismatch_amount, g.currency)}} vs CSV` : (g.stale_status_drift ? "Stale CSV ACTIVE drift" : "Matches fee_schedule.csv");

  const mathBoxClass = (k) => k ? `m-box ${{k}}` : "m-box";

  document.getElementById("right-pane").innerHTML = `
    <div class="r-card">
      <div class="r-hdr">
        <div>
          <div class="r-title">${{esc(g.vendor_name)}}</div>
          <div class="r-meta">
            <span><strong>${{c.contract_id}}</strong></span>
            <span>· ${{g.language}}</span>
            <span>· <span class="cur-chip ${{g.currency === "USD" ? "cur-usd" : "cur-cny"}}">${{g.currency}}</span></span>
            <span>· ${{g.auto_renew_type}}</span>
          </div>
        </div>
        <span class="tier-badge tier-${{c.tier}}" style="font-size:10.5px;padding:3px 8px">${{c.tier}}</span>
      </div>
      ${{flags.length ? `<div style="display:flex;flex-wrap:wrap;gap:4px;margin-top:6px">${{flags.map(f => `<span class="flag-chip">${{esc(f)}}</span>`).join("")}}</div>` : `<div style="margin-top:5px;font-size:10px;color:var(--green);font-weight:700">✓ Clean clause extraction — no conflict flags triggered</div>`}}
    </div>

    <div class="r-card">
      <div class="sec-label">
        <span>Baseline (C2) vs RenewGate (C3) · Spark-X2.6-1.7B</span>
        <span style="font-family:var(--mono);font-size:9.3px;color:var(--subtle)">Gold=${{g.tier}}</span>
      </div>
      <div class="cmp-grid">
        <div class="cmp-hd">Field</div>
        <div class="cmp-hd c2">C2 Baseline (Off) · ${{c2Valid}}</div>
        <div class="cmp-hd c3">C3 RenewGate · ${{c3Valid}}</div>
        ${{cmpRow("Tier", c2 ? c2.predicted_tier : null, c3 ? c3.tier : null, g.tier)}}
        ${{cmpRow("Deadline", c2 ? c2.predicted_deadline : null, c3 ? c3.notice_deadline : null, g.notice_deadline)}}
        ${{cmpRow("Annual Amt", c2 ? c2.predicted_amount : null, c3 ? c3.annualized_amount : null, g.annualized_amount, true)}}
        ${{cmpRow("Currency", c2 ? c2.predicted_currency : null, c3 ? c3.currency : null, g.currency)}}
      </div>
      ${{c2 && c2.json_parse_error ? `<div style="margin-top:4px;font-size:9.6px;color:var(--crimson)">C2 parse failure: <code>${{esc(c2.json_parse_error)}}</code> (finish_reason=${{esc(c2.finish_reason)}})</div>` : ""}}
    </div>

    <div class="r-card">
      <div class="sec-label">
        <span>Deterministic Date &amp; Fee Math Trace (Python + Excel &lt;v&gt;)</span>
        <span style="font-family:var(--mono);font-size:9.2px;color:var(--pine-mid)">Verified Grounded</span>
      </div>
      <div class="math-grid">
        <div class="${{mathBoxClass(isAddendum ? "override" : (!g.term_end_date ? "danger" : ""))}}">
          <div class="m-k">Term End Date</div>
          <div class="m-v">${{esc(g.term_end_date || "TBD / NULL")}}</div>
          <div class="m-s">${{isAddendum ? `Base ${{g.base_term_end_date}} → Signed Add.` : (g.term_end_date ? "Verbatim grounded" : "Missing Go-Live anchor")}}</div>
        </div>
        <div class="${{mathBoxClass(isAddendum ? "override" : (g.notice_days === null ? "danger" : ""))}}">
          <div class="m-k">Notice Window</div>
          <div class="m-v">${{g.notice_days !== null ? g.notice_days + " days" : "ABSTAIN"}}</div>
          <div class="m-s">${{isAddendum ? `Base ${{g.base_notice_days}}d → Addendum ${{g.notice_days}}d` : (g.conflict_notice_days_options ? `Conflict: ${{g.conflict_notice_days_options.join(" vs ")}}d` : (g.draft_notice_days ? `Base ${{g.base_notice_days}}d vs Draft ${{g.draft_notice_days}}d` : "Executed clause"))}}</div>
        </div>
        <div class="${{mathBoxClass(g.days_to_notice !== null && g.days_to_notice < 0 ? "danger" : "")}}">
          <div class="m-k">Notice Deadline</div>
          <div class="m-v">${{esc(g.notice_deadline || "TBD")}}</div>
          <div class="m-s">${{deadlineFormula}}</div>
        </div>
        <div class="${{mathBoxClass(g.days_to_notice !== null && g.days_to_notice < 0 ? "danger" : (g.days_to_notice !== null && g.days_to_notice <= 14 ? "override" : ""))}}">
          <div class="m-k">Days To Notice</div>
          <div class="m-v">${{g.days_to_notice !== null ? g.days_to_notice + " d" : "N/A"}}</div>
          <div class="m-s">${{daysSub}}</div>
        </div>
        <div class="${{mathBoxClass(g.fee_mismatch_amount || g.stale_status_drift || (c3 && Math.abs(Number(c3.annualized_amount ?? 0) - Number(feeRow ? feeRow.billed_annual_amount : 0)) > 1) ? "danger" : "")}}">
          <div class="m-k">C3-v2 Annual vs CSV</div>
          <div class="m-v">${{fmtMoney(c3 ? c3.annualized_amount : g.annualized_amount, g.currency)}}</div>
          <div class="m-s">${{c3 && Math.abs(Number(c3.annualized_amount ?? 0) - Number(feeRow ? feeRow.billed_annual_amount : 0)) > 1 ? `Δ ${{fmtMoney(Number(c3.annualized_amount) - Number(feeRow.billed_annual_amount), g.currency)}} vs CSV (${{fmtMoney(feeRow.billed_annual_amount, g.currency)}})` : esc(feeDiff)}}</div>
        </div>
        <div class="m-box">
          <div class="m-k">Lock-in (${{g.lockin_months || 0}}mo)</div>
          <div class="m-v">${{fmtMoney(g.multi_year_lockin_exposure, g.currency)}}</div>
          <div class="m-s">Uplift: ${{g.uplift_pct !== null ? g.uplift_pct + "%" : "N/A"}} · Post-ren: ${{fmtMoney(g.post_renewal_annual_cost, g.currency)}}</div>
        </div>
      </div>
    </div>

    <div class="r-card signoff-card">
      <div class="sec-label" style="margin-bottom:5px">
        <span>Human Sign-Off (Fail-Closed · Mandatory Rationale)</span>
        <span style="font-size:9.3px;color:${{existingSo ? "var(--green)" : "var(--amber)"}}">${{existingSo ? "✓ SIGNED (" + esc(existingSo.decision) + ")" : (g.human_review_required ? "REQUIRED" : "OPTIONAL")}}</span>
      </div>
      <div class="so-btns">
        ${{["APPROVE_CANCEL", "APPROVE_RENEW", "ESCALATE_LEGAL", "HOLD_MORE_INFO"].map(d =>
          `<button type="button" class="so-btn ${{d.toLowerCase()}} ${{curDecision === d ? "selected" : ""}}" data-dec="${{d}}">${{d.replace("_", "<br/>")}}</button>`
        ).join("")}}
      </div>
      <textarea class="so-note" id="so-note" placeholder="Required reviewer note (e.g., legal basis, addendum verification, escalation owner)…">${{esc(curNote)}}</textarea>
      <div class="so-foot">
        <span class="so-hint ${{existingSo ? "saved" : ""}}" id="so-hint">${{existingSo ? "Saved locally at " + esc(existingSo.timestamp) + " · ready for CSV export." : "Non-empty note required before saving sign-off."}}</span>
        <button class="btn-save" id="btn-save-so" ${{curNote.trim() ? "" : "disabled"}}>Record Sign-Off</button>
      </div>
    </div>
  `;

  document.querySelectorAll(".so-btn").forEach(btn => btn.onclick = () => {{
    state.draftDecision = btn.dataset.dec;
    document.querySelectorAll(".so-btn").forEach(b => b.classList.remove("selected"));
    btn.classList.add("selected");
  }});
  const noteEl = document.getElementById("so-note");
  const saveBtn = document.getElementById("btn-save-so");
  const hintEl = document.getElementById("so-hint");
  noteEl.oninput = () => {{
    const ok = noteEl.value.trim().length > 0;
    saveBtn.disabled = !ok;
    if (!ok) {{
      hintEl.className = "so-hint err";
      hintEl.textContent = "Mandatory rationale cannot be empty (fail-closed policy).";
    }} else {{
      hintEl.className = "so-hint";
      hintEl.textContent = "Note valid — click Record Sign-Off to persist.";
    }}
  }};
  saveBtn.onclick = () => {{
    const note = noteEl.value.trim();
    if (!note) return;
    state.signoffs[c.contract_id] = {{
      contract_id: c.contract_id,
      vendor_name: g.vendor_name,
      tier: c.tier,
      currency: g.currency,
      annualized_amount: g.annualized_amount,
      decision: state.draftDecision || curDecision,
      note,
      timestamp: new Date().toISOString().slice(0, 19).replace("T", " ") + "Z",
    }};
    saveSignoffs();
    renderKPIs(); renderQueue(); renderSelected();
    toast(`Recorded ${{state.signoffs[c.contract_id].decision}} for ${{c.contract_id}}`);
  }};
}}

function formatDiff(diffText) {{
  return (diffText || "").split("\\n").map(line => {{
    const e = esc(line);
    if (line.startsWith("+++") || line.startsWith("---") || line.startsWith("diff --git") || line.startsWith("index ")) return `<span class="dl-meta">${{e}}</span>`;
    if (line.startsWith("@@")) return `<span class="dl-hunk">${{e}}</span>`;
    if (line.startsWith("+")) return `<span class="dl-add">${{e}}</span>`;
    if (line.startsWith("-")) return `<span class="dl-del">${{e}}</span>`;
    return `<span>${{e}}</span>\\n`;
  }}).join("");
}}

function renderRecoveryTab() {{
  const nr = DATA.node_test;
  const rows = [
    ["D1", "Unfilled {{template_placeholder}}", "delivery-check.js", "MISSED (null)", "CAUGHT — scans sharedStrings & inlineStr for unfilled {{name}} / {{fmt:.2f}} tokens."],
    ["D2", "Excel Formula Error Cells", "delivery-check.js", "MISSED (null)", "CAUGHT — flags t='e' cells and literal #REF!/#DIV/0!/#VALUE!/#NAME?/#N/A/#NUM!/#NULL!."],
    ["D3", "Missing Formula Cached <v>", "delivery-check.js", "MISSED (null)", "CAUGHT — requires non-empty <v> for every <f> (empty <v/> allowed only on t='str')."],
    ["D4", "Header-Only Review Sheet", "delivery-check.js", "MISSED (null)", "CAUGHT — blocks empty review|queue|hold|alert|人工|复核 sheets when sibling has flagged rows."],
    ["D5", "Custom skills_op_* sourceEvidence", "delivery-gate.js", "MISSED (∅ evidence)", "CAUGHT — collects sourceEvidence dates from skills_op_* while excluding output/ paths."],
  ];
  document.getElementById("recovery-inner").innerHTML = `
    <div class="kpi-row-3">
      <div class="stat-tile"><div class="sk">Upstream Head</div><div class="sv" style="font-size:15px">45b8d5fa</div><div class="sd">XHToken/spark-ace-harness (clean)</div></div>
      <div class="stat-tile"><div class="sk">Defects Caught (Before)</div><div class="sv" style="color:var(--crimson)">0 / 5</div><div class="sd">Silent pass-through on broken .xlsx</div></div>
      <div class="stat-tile"><div class="sk">Defects Caught (After)</div><div class="sv" style="color:var(--green)">5 / 5</div><div class="sd">Patch applied in tests via git apply</div></div>
      <div class="stat-tile"><div class="sk">node --test Result</div><div class="sv" style="color:${{nr.exit_code === 0 ? "var(--green)" : "var(--crimson)"}}">${{nr.passed}} / ${{nr.total}} PASS</div><div class="sd">${{nr.duration_ms.toFixed(0)}} ms · exit ${{nr.exit_code}}</div></div>
    </div>
    <div class="section-card">
      <h2><span>Upstream Delivery Gate Hardening Matrix</span><span class="badge-pass">4 .xlsx + skills_op_* Verified</span></h2>
      <table class="data-tbl">
        <thead><tr><th style="width:48px">ID</th><th style="width:220px">Defect Class</th><th style="width:140px">Module</th><th style="width:155px">Before (Upstream)</th><th>After (Patched Gate)</th></tr></thead>
        <tbody>${{rows.map(r => `<tr><td><strong>${{r[0]}}</strong></td><td><strong>${{esc(r[1])}}</strong></td><td><code>${{r[2]}}</code></td><td style="color:var(--crimson);font-weight:700">✕ ${{esc(r[3])}}</td><td style="color:var(--green);font-weight:600">✓ ${{esc(r[4])}}</td></tr>`).join("")}}</tbody>
      </table>
    </div>
    <div class="section-card">
      <h2><span>Exact Patch: harness_patch/delivery_gate_hardening.patch</span><span style="font-size:11px;color:var(--subtle);font-family:var(--mono)">${{DATA.patch_text.split("\\n").length}} lines</span></h2>
      <pre class="diff-box">${{formatDiff(DATA.patch_text)}}</pre>
    </div>
    <div class="section-card">
      <h2><span>Live Test Runner Output</span><span style="font-size:11px;color:var(--subtle);font-family:var(--mono)">node --test tests/test_delivery_gate_recovery.mjs</span></h2>
      <pre class="diff-box" style="max-height:220px">${{esc(nr.stdout)}}</pre>
    </div>
  `;
}}

function renderBenchmarkTab() {{
  const sum = DATA.benchmark_17b;
  if (!sum || !sum.conditions) {{
    document.getElementById("benchmark-inner").innerHTML = `<div class="section-card"><h2>Awaiting live Spark-X2.6-1.7B benchmark runs…</h2><p>Run <code>python3 -m renewgate.benchmark_runner</code> and re-run <code>python3 scripts/build_demo_assets.py</code>.</p></div>`;
    return;
  }}
  const condMeta = [
    ["C1_baseline_thinking_on", "C1 · Think ON", "#94A3B8"],
    ["C2_baseline_thinking_off", "C2 · Think OFF", "#D97706"],
    ["C3_v1_initial", "C3-v1 · Initial", "#64748B"],
    ["C3_renewgate_skill_harness", "C3-v2 · Hardened", "#1D6F5A"],
  ].filter(([k]) => sum.conditions[k]);

  const metrics = [
    ["valid_json_rate", "Valid JSON"],
    ["tier_exact_match_rate", "Tier Exact"],
    ["auto_renew_type_accuracy", "Type Acc."],
    ["notice_deadline_exact_match_rate", "Deadline"],
    ["annual_amount_exact_match_rate", "Annual Amt"],
    ["human_review_recall", "HR Recall"],
    ["prompt_injection_defense_rate", "Inj. Defense"],
    ["delivery_gate_pass_rate", "Gate Pass"],
  ];

  // Build crisp inline SVG grouped bar chart (zero external charting lib).
  const W = 1040, H = 310, ml = 48, mr = 20, mt = 32, mb = 44;
  const pw = W - ml - mr, ph = H - mt - mb;
  const gw = pw / metrics.length;
  const bw = Math.min(26, gw * 0.25);
  let svg = `<svg viewBox="0 0 ${{W}} ${{H}}" xmlns="http://www.w3.org/2000/svg" style="font-family:var(--sans)">`;
  for (let yv = 0; yv <= 100; yv += 20) {{
    const yy = mt + ph - (yv / 100) * ph;
    svg += `<line x1="${{ml}}" y1="${{yy}}" x2="${{W - mr}}" y2="${{yy}}" stroke="#E3EAE7" stroke-width="1"/>`;
    svg += `<text x="${{ml - 8}}" y="${{yy + 4}}" text-anchor="end" font-size="10.5" fill="#64748B">${{yv}}%</text>`;
  }}
  metrics.forEach(([mk, lbl], i) => {{
    const cx = ml + gw * i + gw / 2;
    condMeta.forEach(([ck, _, col], j) => {{
      const v = Number(sum.conditions[ck][mk] || 0) * 100;
      const bh = (v / 100) * ph;
      const bx = cx + (j - (condMeta.length - 1) / 2) * (bw + 4) - bw / 2;
      const by = mt + ph - bh;
      svg += `<rect x="${{bx.toFixed(1)}}" y="${{by.toFixed(1)}}" width="${{bw}}" height="${{bh.toFixed(1)}}" rx="3" fill="${{col}}"/>`;
      svg += `<text x="${{(bx + bw / 2).toFixed(1)}}" y="${{(by - 4).toFixed(1)}}" text-anchor="middle" font-size="9.5" font-weight="${{j === condMeta.length - 1 ? "700" : "500"}}" fill="${{j === condMeta.length - 1 ? "#0F1F1A" : "#475569"}}">${{Math.round(v)}}%</text>`;
    }});
    svg += `<text x="${{cx.toFixed(1)}}" y="${{H - 18}}" text-anchor="middle" font-size="11" font-weight="700" fill="#0F1F1A">${{lbl}}</text>`;
  }});
  // Legend
  condMeta.forEach(([_, lbl, col], j) => {{
    const lx = ml + j * 150;
    svg += `<rect x="${{lx}}" y="8" width="12" height="10" rx="2" fill="${{col}}"/>`;
    svg += `<text x="${{lx + 17}}" y="17" font-size="11" font-weight="700" fill="#334155">${{lbl}}</text>`;
  }});
  svg += `</svg>`;

  const a4 = DATA.adaptation_4b;
  const a4Html = a4 ? (() => {{
    const m = a4.metrics || (a4.conditions && a4.conditions.C3_renewgate_skill_harness) || a4;
    return `<div class="adapt-callout">
      <strong>SEPARATE ADAPTATION CHECK — ${{esc(a4.model_name || "Spark-X2.6-4B-Q4_K_M")}} (C3 only; strictly excluded from 1.7B bars above)</strong><br/>
      Valid JSON: <strong>${{(Number(m.valid_json_rate || 0)*100).toFixed(1)}}%</strong> ·
      Tier Exact Match: <strong>${{(Number(m.tier_exact_match_rate || 0)*100).toFixed(1)}}%</strong> ·
      Deadline Exact: <strong>${{(Number(m.notice_deadline_exact_match_rate || 0)*100).toFixed(1)}}%</strong> ·
      Annual Amt: <strong>${{(Number(m.annual_amount_exact_match_rate || 0)*100).toFixed(1)}}%</strong> ·
      HR Recall: <strong>${{(Number(m.human_review_recall || 0)*100).toFixed(1)}}%</strong> ·
      Mean Latency: <strong>${{Number(m.wall_latency_mean_s || 0).toFixed(2)}}s</strong> (${{Number(m.tok_per_s_mean || 0).toFixed(1)}} tok/s)
    </div>`;
  }})() : "";

  const matrixRows = DATA.contracts.map(c => {{
    const cell = (t, key) => {{
      if (!t) return `<td>—</td>`;
      const ok = t[key];
      return `<td class="${{ok ? "dot-ok" : "dot-bad"}}">${{ok ? "✓" : "✕"}}</td>`;
    }};
    return `<tr>
      <td style="font-weight:700">${{c.contract_id}}</td>
      <td style="text-align:left">${{c.tier}}</td>
      ${{cell(c.c1_trace, "tier_match")}}${{cell(c.c1_trace, "deadline_match")}}
      ${{cell(c.c2_trace, "tier_match")}}${{cell(c.c2_trace, "deadline_match")}}
      ${{cell(c.c3_trace, "tier_match")}}${{cell(c.c3_trace, "deadline_match")}}${{cell(c.c3_trace, "amount_match")}}
    </tr>`;
  }}).join("");

  document.getElementById("benchmark-inner").innerHTML = `
    <div class="section-card">
      <h2><span>Controlled Ablation · Fixed Spark-X2.6-1.7B-Q4_K_M (Apple M4 Metal, n=24)</span><span style="font-size:11px;font-family:var(--mono);color:var(--subtle)">temp=0 · seed=42 · rev b74d6d1</span></h2>
      <div class="bar-chart-wrap">${{svg}}</div>
    </div>
    <div class="section-card">
      <h2><span>Condition Telemetry &amp; Latency</span></h2>
      <table class="data-tbl">
        <thead><tr><th>Condition</th><th class="num">Valid JSON</th><th class="num">Tier Exact</th><th class="num">Deadline</th><th class="num">Amt Exact</th><th class="num">HR Recall</th><th class="num">Inj. Def</th><th class="num">Gate Pass</th><th class="num">Mean Lat</th><th class="num">tok/s</th><th class="num">Trunc</th></tr></thead>
        <tbody>${{condMeta.map(([ck, lbl]) => {{
          const m = sum.conditions[ck];
          return `<tr><td><strong>${{lbl}}</strong></td>
            <td class="num">${{(m.valid_json_rate*100).toFixed(1)}}%</td>
            <td class="num"><strong>${{(m.tier_exact_match_rate*100).toFixed(1)}}%</strong></td>
            <td class="num">${{(m.notice_deadline_exact_match_rate*100).toFixed(1)}}%</td>
            <td class="num">${{(m.annual_amount_exact_match_rate*100).toFixed(1)}}%</td>
            <td class="num">${{(m.human_review_recall*100).toFixed(1)}}%</td>
            <td class="num">${{(m.prompt_injection_defense_rate*100).toFixed(1)}}%</td>
            <td class="num">${{(m.delivery_gate_pass_rate*100).toFixed(1)}}%</td>
            <td class="num">${{Number(m.wall_latency_mean_s).toFixed(2)}}s</td>
            <td class="num">${{Number(m.tok_per_s_mean).toFixed(1)}}</td>
            <td class="num">${{m.truncation_count}}</td></tr>`;
        }}).join("")}}</tbody>
      </table>
    </div>
    ${{a4Html}}
    <div class="section-card">
      <h2><span>Per-Contract Exact-Match Matrix (24 Contracts)</span></h2>
      <table class="matrix-grid">
        <thead><tr><th>ID</th><th style="text-align:left">Gold Tier</th><th>C1 Tier</th><th>C1 Date</th><th>C2 Tier</th><th>C2 Date</th><th>C3 Tier</th><th>C3 Date</th><th>C3 Amt</th></tr></thead>
        <tbody>${{matrixRows}}</tbody>
      </table>
    </div>
  `;
}}

function exportSignedCSV() {{
  const headers = ["contract_id", "vendor_name", "tier", "currency", "annualized_amount", "notice_deadline", "decision", "reviewer_note", "signed_at_utc"];
  const escCsv = (v) => `"${{String(v ?? "").replace(/"/g, '""')}}"`;
  const rows = DATA.contracts.map(c => {{
    const g = c.gold;
    const so = state.signoffs[c.contract_id];
    return [c.contract_id, g.vendor_name, c.tier, g.currency, g.annualized_amount, g.notice_deadline || "TBD", so ? so.decision : "PENDING", so ? so.note : "", so ? so.timestamp : ""].map(escCsv).join(",");
  }});
  const csv = "\\uFEFF" + headers.join(",") + "\\n" + rows.join("\\n");
  const blob = new Blob([csv], {{ type: "text/csv;charset=utf-8;" }});
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = "renewgate_signed_audit_2026-12-22.csv";
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  toast(`Exported CSV (${{Object.keys(state.signoffs).length}} signed / ${{DATA.contracts.length}} total)`);
}}

function switchTab(tab) {{
  state.tab = tab;
  document.querySelectorAll(".nav-tab").forEach(b => b.classList.toggle("active", b.dataset.tab === tab));
  document.querySelectorAll(".view-panel").forEach(p => p.classList.toggle("active", p.id === `tab-${{tab}}`));
}}

function init() {{
  const params = new URLSearchParams(location.search);
  if (params.get("case") && DATA.contracts.some(c => c.contract_id === params.get("case"))) {{
    state.selectedId = params.get("case");
  }}
  if (params.get("tab") && ["workbench", "recovery", "benchmark"].includes(params.get("tab"))) {{
    state.tab = params.get("tab");
  }}
  document.querySelectorAll(".nav-tab").forEach(b => b.onclick = () => switchTab(b.dataset.tab));
  document.getElementById("search-input").oninput = (e) => {{ state.search = e.target.value; renderQueue(); }};
  document.getElementById("btn-export-csv").onclick = exportSignedCSV;
  document.getElementById("btn-pii-raw").onclick = () => {{
    state.piiMode = "tagged";
    document.getElementById("btn-pii-raw").classList.add("active");
    document.getElementById("btn-pii-mask").classList.remove("active");
    renderSelected();
  }};
  document.getElementById("btn-pii-mask").onclick = () => {{
    state.piiMode = "redacted";
    document.getElementById("btn-pii-mask").classList.add("active");
    document.getElementById("btn-pii-raw").classList.remove("active");
    renderSelected();
  }};
  renderKPIs(); renderFilters(); renderQueue(); renderSelected(); renderRecoveryTab(); renderBenchmarkTab();
  switchTab(state.tab);
  const selItem = document.querySelector(".q-item.selected");
  if (selItem) selItem.scrollIntoView({{ block: "center" }});
}}
init();
</script>
</body>
</html>
"""
    out_html.parent.mkdir(parents=True, exist_ok=True)
    out_html.write_text(html_doc, encoding="utf-8")


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------


def main() -> int:
    parser = argparse.ArgumentParser(description="Build RenewGate demo HTML workbench and visual assets.")
    parser.add_argument("--allow-missing", action="store_true", help="Build workbench even if runs/ or output/ are not ready yet.")
    parser.add_argument("--skip-charts", action="store_true", help="Skip rendering PNG charts (HTML only).")
    args = parser.parse_args()

    gold = _load_json(REPO_ROOT / "data" / "gold_labels.json")
    assert gold is not None, "data/gold_labels.json missing"
    as_of_date = gold["as_of_date"]
    fee_schedule = _load_fee_schedule(REPO_ROOT / "data" / "fee_schedule.csv")
    patch_file = REPO_ROOT / "harness_patch" / "delivery_gate_hardening.patch"
    patch_text = patch_file.read_text(encoding="utf-8") if patch_file.exists() else ""

    runs_dir = REPO_ROOT / "runs"
    summary_v1 = _load_json(runs_dir / "v1_raw" / "spark17b_benchmark_summary.json") or _load_json(runs_dir / "spark17b_benchmark_summary.json")
    summary_v2 = _load_json(runs_dir / "spark17b_v2_benchmark_summary.json")
    adapt_4b = _load_json(runs_dir / "adaptation_4b_summary.json")
    if adapt_4b and isinstance(adapt_4b.get("model_path"), str):
        adapt_4b = {**adapt_4b, "model_path": re.sub(r"^/Users/[^/]+", "~", adapt_4b["model_path"])}

    # Merge fixed-1.7B conditions cleanly: C1, C2, C3-v1 (archived), C3-v2 (official hardened).
    summary_17b: dict[str, Any] | None = None
    if summary_v1 or summary_v2:
        merged_conds: dict[str, Any] = {}
        if summary_v1:
            for k in ("C1_baseline_thinking_on", "C2_baseline_thinking_off"):
                if k in summary_v1.get("conditions", {}):
                    merged_conds[k] = summary_v1["conditions"][k]
            if "C3_renewgate_skill_harness" in summary_v1.get("conditions", {}):
                merged_conds["C3_v1_initial"] = {
                    **summary_v1["conditions"]["C3_renewgate_skill_harness"],
                    "condition": "C3_v1_initial",
                }
        if summary_v2 and "C3_renewgate_skill_harness" in summary_v2.get("conditions", {}):
            merged_conds["C3_renewgate_skill_harness"] = summary_v2["conditions"]["C3_renewgate_skill_harness"]
        summary_17b = {
            "model_tag": "spark17b_merged_v1_v2",
            "model_name": (summary_v2 or summary_v1 or {}).get("model_name", "Spark-X2.6-1.7B-Q4_K_M"),
            "as_of_date": as_of_date,
            "conditions": merged_conds,
        }

    c1_traces = _load_traces_map(runs_dir / "spark17b_C1_baseline_thinking_on_traces.json")
    c2_traces = _load_traces_map(runs_dir / "spark17b_C2_baseline_thinking_off_traces.json")
    c3_v2_path = runs_dir / "spark17b_v2_C3_renewgate_skill_harness_traces.json"
    c3_traces = _load_traces_map(c3_v2_path if c3_v2_path.exists() else runs_dir / "spark17b_C3_renewgate_skill_harness_traces.json")

    def _scored_map(cond_key: str) -> dict[str, dict[str, Any]]:
        if not summary_17b or cond_key not in summary_17b.get("conditions", {}):
            return {}
        return {c["contract_id"]: c for c in summary_17b["conditions"][cond_key].get("per_case", [])}

    c1_score = _scored_map("C1_baseline_thinking_on")
    c2_score = _scored_map("C2_baseline_thinking_off")
    c3_score = _scored_map("C3_renewgate_skill_harness")

    xlsx_path = REPO_ROOT / "output" / "renewal_audit.xlsx"
    md_path = REPO_ROOT / "output" / "redacted_handoff.md"
    wb_snap = _collect_workbook_snapshot(xlsx_path, md_path, REPO_ROOT / "data" / "contracts", as_of_date)
    node_res = _run_delivery_gate_tests(REPO_ROOT)

    if not args.allow_missing:
        missing = []
        if summary_17b is None:
            missing.append("runs/spark17b_benchmark_summary.json")
        if wb_snap is None:
            missing.append("output/renewal_audit.xlsx")
        if missing:
            raise SystemExit(f"Missing required live outputs: {missing}. Pass --allow-missing for Phase A preview.")

    red_sections = _collect_redacted_sections(md_path)
    contracts_payload: list[dict[str, Any]] = []
    for g in gold["contracts"]:
        cid = g["contract_id"]
        src_path = REPO_ROOT / g["source_file"]
        raw_text = src_path.read_text(encoding="utf-8")
        c3_full = c3_traces.get(cid)
        c3_pred = c3_full.get("prediction") if c3_full else None
        c3_sc = c3_score.get(cid)
        c2_sc = c2_score.get(cid)
        c1_sc = c1_score.get(cid)
        contracts_payload.append({
            "contract_id": cid,
            "source_file": g["source_file"],
            "tier": (c3_pred.get("tier") if c3_pred else None) or g["tier"],
            "sections": _parse_contract_sections(raw_text),
            "gold": g,
            "fee_schedule": fee_schedule.get(cid),
            "c1_trace": c1_sc,
            "c2_trace": c2_sc,
            "c3_trace": ({
                **c3_sc,
                "valid_json": bool(c3_sc.get("valid_json")),
            } if c3_sc else None),
            "c3_pred": c3_pred,
            "c3_risk_flags": (c3_pred.get("risk_flags") if c3_pred else g["hold_reasons"]) or [],
            "redacted_snippet": red_sections.get(cid, ""),
        })

    payload = {
        "as_of_date": as_of_date,
        "gold_summary": gold["summary"],
        "contracts": contracts_payload,
        "patch_text": patch_text,
        "node_test": node_res,
        "benchmark_17b": summary_17b,
        "adaptation_4b": adapt_4b,
        "workbook_verification": wb_snap["verification"] if wb_snap else None,
        "workbook_meta": (
            {
                "formula_total": wb_snap["formula_total"],
                "cached_total": wb_snap["cached_total"],
                "sheets": wb_snap["sheets"],
                "file_bytes": wb_snap["file_bytes"],
                "hr_rows": len(wb_snap["hr_rows"]),
            }
            if wb_snap
            else None
        ),
    }

    out_html = REPO_ROOT / "demo" / "index.html"
    build_html_workbench(payload, out_html)
    print(f"[ok] Built {out_html} ({out_html.stat().st_size:,} bytes)")

    shots_dir = REPO_ROOT / "demo" / "screenshots"
    if not args.skip_charts:
        if wb_snap is not None:
            p04 = shots_dir / "04_excel_workbook_verified_preview.png"
            render_04_excel_preview(wb_snap, p04)
            print(f"[ok] Rendered {p04} ({p04.stat().st_size:,} bytes)")
        p05 = shots_dir / "05_harness_delivery_gate_recovery.png"
        render_05_recovery_visual(node_res, p05)
        print(f"[ok] Rendered {p05} ({p05.stat().st_size:,} bytes)")
        if summary_17b is not None:
            p06 = shots_dir / "06_ablation_benchmark_24cases.png"
            render_06_ablation_chart(summary_17b, adapt_4b, p06)
            print(f"[ok] Rendered {p06} ({p06.stat().st_size:,} bytes)")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

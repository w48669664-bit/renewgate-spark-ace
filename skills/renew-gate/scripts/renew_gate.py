"""SparkACEHarness structured skill entrypoint for RenewGate."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Any


def _bootstrap_renewgate(cwd: Path | None = None) -> None:
    """Locate canonical src/renewgate, falling back to bundled _renewgate when copied standalone."""
    script_dir = Path(__file__).resolve().parent
    candidates: list[Path] = []
    env_src = os.environ.get("RENEWGATE_SRC_DIR")
    if env_src:
        candidates.append(Path(env_src).resolve())
    # Repo layout: <repo>/skills/renew-gate/scripts/renew_gate.py
    if len(script_dir.parents) >= 3:
        candidates.append(script_dir.parents[2] / "src")
    if cwd is not None:
        candidates.append(Path(cwd).resolve() / "src")
    # Bundled fallback layout: <skill>/scripts/_bundle/renewgate/
    candidates.append(script_dir / "_bundle")

    for cand in candidates:
        if (cand / "renewgate" / "__init__.py").is_file():
            cand_str = str(cand)
            if cand_str not in sys.path:
                sys.path.insert(0, cand_str)
            return
    raise ImportError(
        "Unable to locate renewgate package. Keep repo src/renewgate intact, "
        "bundle scripts/_bundle/renewgate, or set RENEWGATE_SRC_DIR."
    )


def inspect_portfolio(
    contracts_dir: Path,
    fee_schedule: Path,
    as_of_date: str = "2026-12-22",
) -> dict[str, Any]:
    """Inspect contract files and fee_schedule.csv without modifying any file."""
    cdir = Path(contracts_dir)
    fcsv = Path(fee_schedule)
    _bootstrap_renewgate(cwd=cdir.parent.parent if cdir.parent.name == "data" else cdir.parent)
    from renewgate.engine import load_fee_schedule, parse_contract_file, parse_iso_date

    as_of = parse_iso_date(as_of_date)
    if as_of is None:
        raise ValueError(f"Invalid as_of_date: {as_of_date!r}")

    files = sorted(p for p in cdir.iterdir() if p.is_file() and p.suffix.lower() in (".md", ".txt"))
    parsed = [parse_contract_file(p) for p in files]
    fees = load_fee_schedule(fcsv)

    lang_counts: dict[str, int] = {}
    currency_counts: dict[str, int] = {}
    missing_fee_rows: list[str] = []
    for item in parsed:
        lang = item["language"].upper()
        lang_counts[lang] = lang_counts.get(lang, 0) + 1
        frow = fees.get(item["contract_id"])
        if frow is None:
            missing_fee_rows.append(item["contract_id"])
        else:
            cur = frow["currency"]
            currency_counts[cur] = currency_counts.get(cur, 0) + 1

    return {
        "as_of_date": as_of.isoformat(),
        "contracts_found": len(parsed),
        "fee_schedule_rows": len(fees),
        "missing_fee_schedule_ids": missing_fee_rows,
        "language_counts": lang_counts,
        "fee_schedule_currency_counts": currency_counts,
        "contracts": [
            {
                "contract_id": item["contract_id"],
                "source_file": item["source_file"],
                "language": item["language"].upper(),
                "sections": [s["source_doc"] for s in item["sections"]],
                "source_dates": item["source_dates"],
            }
            for item in parsed
        ],
    }


def audit_and_build(
    contracts_dir: Path,
    fee_schedule: Path,
    cwd: Path,
    output_xlsx: str = "output/renewal_audit.xlsx",
    output_md: str = "output/redacted_handoff.md",
    as_of_date: str = "2026-12-22",
    endpoint_url: str | None = None,
    extractions_file: str | None = None,
    enable_thinking: bool = False,
    model_name: str = "Spark-X2.6-1.7B",
    replace_existing: bool = False,
) -> dict[str, Any]:
    """Run RenewGate audit, emit OOXML <v>-cached workbook and redacted handoff, and verify 12/12."""
    cdir = Path(contracts_dir)
    fcsv = Path(fee_schedule)
    root = Path(cwd).resolve()
    _bootstrap_renewgate(cwd=root)
    from renewgate.engine import audit_portfolio
    from renewgate.ooxml_writer import build_renewal_workbook, write_redacted_handoff
    from renewgate.verifier import verify_delivery

    xlsx_path = (root / output_xlsx).resolve()
    md_path = (root / output_md).resolve()
    if not replace_existing:
        for target in (xlsx_path, md_path):
            if target.exists():
                raise FileExistsError(f"{target.name} already exists. Set replace=true to overwrite.")

    ext_path = (root / extractions_file).resolve() if extractions_file else None
    result = audit_portfolio(
        contracts_dir=cdir,
        fee_schedule_path=fcsv,
        as_of_date=as_of_date,
        endpoint_url=endpoint_url,
        extractions_file=ext_path,
        enable_thinking=enable_thinking,
        model=model_name,
    )
    wb_info = build_renewal_workbook(result, xlsx_path)
    md_info = write_redacted_handoff(result, md_path)
    verify_res = verify_delivery(
        workbook_path=xlsx_path,
        redacted_md_path=md_path,
        contracts_dir=cdir,
        as_of_date=as_of_date,
        expected_rows=result["portfolio_count"],
    )

    return {
        "extraction_mode": result["extraction_mode"],
        "llm_called": result["llm_called"],
        "portfolio_count": result["portfolio_count"],
        "tier_counts": result["tier_counts"],
        "currency_totals": result["currency_totals"],
        "human_review_count": result["human_review_count"],
        "formula_count": wb_info["formula_count"],
        "redaction_count": md_info["redaction_count"],
        "pii_leaks_found": md_info["pii_leaks_found"],
        "verification_passed": verify_res["passed"],
        "verification_summary": f"{verify_res['passed_count']}/{verify_res['total_checks']} PASS",
        "workbook": wb_info,
        "redacted_handoff": md_info,
        "verification_errors": verify_res["errors"],
    }


def verify_delivery_op(
    workbook: Path,
    redacted_md: Path,
    contracts_dir: Path,
    as_of_date: str = "2026-12-22",
    expected_rows: int = 24,
    min_formulas: int = 90,
) -> dict[str, Any]:
    """Run independent 12-assertion verification on disk deliverables."""
    wb_path = Path(workbook)
    md_path = Path(redacted_md)
    cdir = Path(contracts_dir)
    _bootstrap_renewgate(cwd=cdir.parent.parent if cdir.parent.name == "data" else cdir.parent)
    from renewgate.verifier import verify_delivery

    return verify_delivery(
        workbook_path=wb_path,
        redacted_md_path=md_path,
        contracts_dir=cdir,
        as_of_date=as_of_date,
        expected_rows=expected_rows,
        min_formulas=min_formulas,
    )

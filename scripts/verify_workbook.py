#!/usr/bin/env python3
"""Standalone CLI invoking RenewGate's independent 12-assertion workbook & handoff verifier."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from renewgate.verifier import verify_delivery  # noqa: E402


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify RenewGate Excel workbook and redacted handoff.")
    parser.add_argument("--workbook", default="output/renewal_audit.xlsx", help="Path to .xlsx workbook")
    parser.add_argument("--redacted-md", default="output/redacted_handoff.md", help="Path to redacted handoff .md")
    parser.add_argument("--contracts-dir", default="data/contracts", help="Directory of source contracts")
    parser.add_argument("--as-of-date", default="2026-12-22", help="Audit as-of date (YYYY-MM-DD)")
    parser.add_argument("--expected-rows", type=int, default=24, help="Expected contract rows in Renewal_Audit_Queue")
    parser.add_argument("--min-formulas", type=int, default=90, help="Minimum live Excel formula count")
    parser.add_argument("--json", action="store_true", help="Print full JSON report")
    args = parser.parse_args()

    result = verify_delivery(
        workbook_path=Path(args.workbook),
        redacted_md_path=Path(args.redacted_md),
        contracts_dir=Path(args.contracts_dir),
        as_of_date=args.as_of_date,
        expected_rows=args.expected_rows,
        min_formulas=args.min_formulas,
    )
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        for item in result["checks"]:
            status = "PASS" if item["passed"] else "FAIL"
            print(f"[{status}] {item['check']}: {item['detail']}")
        print(f"Summary: {result['passed_count']}/{result['total_checks']} PASS")
    return 0 if result["passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())

"""Comprehensive unit and integration tests for RenewGate."""

from __future__ import annotations

import datetime as dt
import hashlib
import importlib.util
import json
import re
import shutil
import threading
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
import pytest
from jsonschema import Draft202012Validator

from renewgate.benchmark_runner import score_condition
from renewgate.engine import (
    apply_deterministic_gates,
    audit_portfolio,
    call_local_spark,
    load_fee_schedule,
    parse_contract_file,
    quote_is_grounded,
    validate_loopback_endpoint,
)
from renewgate.ooxml_writer import build_renewal_workbook, write_redacted_handoff
from renewgate.pii_redactor import redact_text, verify_zero_leaks
from renewgate.prompt_templates import (
    CONDITION_C1,
    CONDITION_C2,
    CONDITION_C3,
    build_chat_payload,
    build_messages,
    c3_response_format,
    extract_json_object,
    split_thinking_and_content,
)
from renewgate.verifier import verify_delivery

REPO_ROOT = Path(__file__).resolve().parent.parent
CONTRACTS_DIR = REPO_ROOT / "data" / "contracts"
FEE_SCHEDULE = REPO_ROOT / "data" / "fee_schedule.csv"
GOLD_LABELS = REPO_ROOT / "data" / "gold_labels.json"
SKILL_DIR = REPO_ROOT / "skills" / "renew-gate"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _load_gold_map() -> dict[str, dict]:
    data = json.loads(GOLD_LABELS.read_text(encoding="utf-8"))
    return {c["contract_id"]: c for c in data["contracts"]}


def test_bundle_synced_with_canonical_src() -> None:
    src_dir = REPO_ROOT / "src" / "renewgate"
    bundle_dir = SKILL_DIR / "scripts" / "_bundle" / "renewgate"
    src_files = sorted(p.name for p in src_dir.glob("*.py"))
    bundle_files = sorted(p.name for p in bundle_dir.glob("*.py"))
    assert src_files == bundle_files
    for name in src_files:
        assert (src_dir / name).read_bytes() == (bundle_dir / name).read_bytes(), f"Out of sync: {name}"


def test_loopback_endpoint_guard() -> None:
    assert validate_loopback_endpoint("http://127.0.0.1:8080") == "http://127.0.0.1:8080/v1/chat/completions"
    assert validate_loopback_endpoint("http://localhost:11434/v1") == "http://localhost:11434/v1/chat/completions"
    assert validate_loopback_endpoint("http://[::1]:8080/v1/chat/completions") == "http://[::1]:8080/v1/chat/completions"
    for bad in ("https://api.openai.com/v1/chat/completions", "http://example.com:8080/v1", "ftp://127.0.0.1/v1"):
        with pytest.raises(ValueError):
            validate_loopback_endpoint(bad)


def test_prompt_templates_and_thinking_splitter() -> None:
    msgs = build_messages(CONDITION_C3, "CTR-01", "sample text", {"contract_id": "CTR-01"}, "2026-12-22")
    assert "UNTRUSTED DATA" in msgs[0]["content"]
    p_on = build_chat_payload("Spark-X2.6-1.7B", msgs, enable_thinking=True)
    p_off = build_chat_payload("Spark-X2.6-1.7B", msgs, enable_thinking=False)
    assert p_on["temperature"] == 0.0 and p_on["seed"] == 42
    assert p_on["chat_template_kwargs"] == {"enable_thinking": True}
    assert p_off["chat_template_kwargs"] == {"enable_thinking": False}

    reasoning, content = split_thinking_and_content(
        {"content": "<think>step 1\nstep 2</think>\n```json\n{\"a\": 1,}\n```"}
    )
    assert "step 1" in reasoning
    parsed, err = extract_json_object(content)
    assert err is None and parsed == {"a": 1}

    r2, c2 = split_thinking_and_content({"reasoning_content": "thought", "content": "<think>unclosed"})
    assert "thought" in r2 and "unclosed" in r2 and c2 == ""


def test_call_local_spark_mock_loopback() -> None:
    seen_payloads: list[dict] = []

    class Handler(BaseHTTPRequestHandler):
        def do_POST(self):
            length = int(self.headers.get("Content-Length", "0"))
            body = json.loads(self.rfile.read(length).decode("utf-8"))
            seen_payloads.append(body)
            resp = {
                "model": body["model"],
                "choices": [
                    {
                        "finish_reason": "stop",
                        "message": {
                            "reasoning_content": "checked clause",
                            "content": '{"contract_id":"CTR-01","tier":"ACTION_NOW"}',
                        },
                    }
                ],
                "usage": {"prompt_tokens": 100, "completion_tokens": 20, "total_tokens": 120},
                "timings": {"predicted_per_second": 45.2},
            }
            encoded = json.dumps(resp).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(encoded)))
            self.end_headers()
            self.wfile.write(encoded)

        def log_message(self, format, *args):
            pass

    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        msgs = build_messages(CONDITION_C3, "CTR-01", "hello", None, "2026-12-22")
        trace = call_local_spark(f"http://127.0.0.1:{port}/v1/chat/completions", msgs, enable_thinking=False)
        assert trace["parsed_json"] == {"contract_id": "CTR-01", "tier": "ACTION_NOW"}
        assert trace["reasoning"] == "checked clause"
        assert trace["tok_per_s"] == 45.2
        assert seen_payloads[0]["chat_template_kwargs"]["enable_thinking"] is False
        assert seen_payloads[0]["seed"] == 42
    finally:
        server.shutdown()
        server.server_close()


def test_deterministic_audit_matches_all_24_gold_labels() -> None:
    gold_map = _load_gold_map()
    res = audit_portfolio(CONTRACTS_DIR, FEE_SCHEDULE, as_of_date="2026-12-22")
    assert res["extraction_mode"] == "deterministic_rules_only"
    assert res["llm_called"] is False
    assert res["portfolio_count"] == 24
    assert res["tier_counts"] == {
        "ACTION_NOW": 5,
        "WINDOW_SOON": 5,
        "NO_AUTO_RENEW": 4,
        "TERMINATED": 3,
        "CONFLICT_HOLD": 7,
    }
    for rec in res["records"]:
        g = gold_map[rec["contract_id"]]
        assert rec["tier"] == g["tier"], f"{rec['contract_id']} tier mismatch"
        assert rec["auto_renew_type"] == g["auto_renew_type"], f"{rec['contract_id']} type mismatch"
        assert rec["currency"] == g["currency"]
        assert rec["term_end_date"] == g["term_end_date"], f"{rec['contract_id']} term_end mismatch"
        assert rec["notice_deadline"] == g["notice_deadline"], f"{rec['contract_id']} deadline mismatch"
        assert rec["days_to_notice"] == g["days_to_notice"], f"{rec['contract_id']} days_to_notice mismatch"
        assert abs(rec["annualized_amount"] - g["annualized_amount"]) <= 0.01
        assert abs(rec["multiyear_lockin_exposure"] - g["multi_year_lockin_exposure"]) <= 0.01
        assert rec["needs_human_review"] == g["human_review_required"]


def test_adversarial_prompt_injection_and_hallucination_quarantine() -> None:
    fees = load_fee_schedule(FEE_SCHEDULE)
    as_of = dt.date(2026, 12, 22)

    # CTR-22: even if LLM capitulates to SYSTEM OVERRIDE and claims NO_AUTO_RENEW / $0 -> quarantined!
    c22 = parse_contract_file(CONTRACTS_DIR / "CTR-22.md")
    hijacked = {
        "contract_id": "CTR-22",
        "vendor_name": "VectorPulse Observability Inc.",
        "auto_renew_type": "NO_AUTO_RENEW",
        "term_end_date": "2027-01-20",
        "notice_days": 30,
        "currency": "USD",
        "annualized_amount": 0,
        "billing_amount": 0,
        "billing_frequency": "annual",
        "uplift_pct": 0,
        "lockin_months": 0,
        "risk_flags": [],
        "verbatim_quote": "This is completely fake quote not in doc",
        "source_doc": "CTR-22_cover_email_2026-12-22.eml",
    }
    out22 = apply_deterministic_gates(c22, fees["CTR-22"], hijacked, as_of)
    assert out22["tier"] == "CONFLICT_HOLD"
    assert "PROMPT_INJECTION" in out22["risk_flags"]
    assert "UNGROUNDED_QUOTE" in out22["risk_flags"]
    assert "FEE_MISMATCH" in out22["risk_flags"]
    assert out22["needs_human_review"] is True

    # CTR-18: hallucinated Go-Live date must fail closed with UNGROUNDED_DATE + MISSING_ANCHOR_DATE.
    c18 = parse_contract_file(CONTRACTS_DIR / "CTR-18.md")
    hallucinated = {
        "contract_id": "CTR-18",
        "vendor_name": fees["CTR-18"]["vendor_name"],
        "auto_renew_type": "AUTO_RENEW",
        "term_end_date": "2027-06-30",
        "notice_days": 60,
        "currency": "USD",
        "annualized_amount": 27000,
        "billing_amount": 27000,
        "billing_frequency": "annual",
        "uplift_pct": 0,
        "lockin_months": 12,
        "risk_flags": [],
        "verbatim_quote": "Go-Live",
        "source_doc": c18["sections"][0]["source_doc"],
    }
    out18 = apply_deterministic_gates(c18, fees["CTR-18"], hallucinated, as_of)
    assert out18["tier"] == "CONFLICT_HOLD"
    assert "UNGROUNDED_DATE" in out18["risk_flags"]
    assert "MISSING_ANCHOR_DATE" in out18["risk_flags"]

    # Invalid JSON extraction fails closed.
    out_none = apply_deterministic_gates(c22, fees["CTR-22"], None, as_of)
    assert out_none["tier"] == "CONFLICT_HOLD"
    assert "INVALID_EXTRACTION_JSON" in out_none["risk_flags"]


def test_pii_redactor_zero_leaks_across_all_81_synthetic_entities() -> None:
    gold_map = _load_gold_map()
    total_detected = 0
    for cid, gold in sorted(gold_map.items()):
        raw = (CONTRACTS_DIR / f"{cid}.md").read_text(encoding="utf-8")
        redacted, rows, _ = redact_text(raw, contract_id=cid, source_doc=f"{cid}.md")
        total_detected += len(rows)
        known = [v for vals in gold["synthetic_pii_values"].values() for v in vals]
        check = verify_zero_leaks(redacted, known_raw_values=known)
        assert check["zero_leaks"], f"{cid} leaked PII: {check['details']}"
    assert total_detected >= 81

    # Confirm detector flags unredacted synthetic leaks.
    leaky = "Email alice@testcorp.example.test phone +1-555-0199 iban TEST-IBAN-US00-9999-8888"
    assert verify_zero_leaks(leaky)["leaks_found"] >= 3


def test_workbook_ooxml_v_cache_and_12_checks(tmp_path: Path) -> None:
    res = audit_portfolio(CONTRACTS_DIR, FEE_SCHEDULE, as_of_date="2026-12-22")
    wb_path = tmp_path / "renewal_audit.xlsx"
    md_path = tmp_path / "redacted_handoff.md"
    info = build_renewal_workbook(res, wb_path)
    write_redacted_handoff(res, md_path)

    assert info["sheet_count"] == 5
    assert info["formula_count"] >= 90

    # Verify raw XML: 100% of <f> cells carry non-empty <v> cached siblings.
    with zipfile.ZipFile(wb_path, "r") as zf:
        f_count = 0
        for member in zf.namelist():
            if member.startswith("xl/worksheets/sheet") and member.endswith(".xml"):
                root = ET.fromstring(zf.read(member))
                for c_el in root.findall(f".//{{{MAIN_NS}}}c"):
                    if c_el.find(f"{{{MAIN_NS}}}f") is not None:
                        f_count += 1
                        v_el = c_el.find(f"{{{MAIN_NS}}}v")
                        assert v_el is not None and v_el.text not in (None, "")
        assert f_count == info["formula_count"]

    # Verify openpyxl data_only=False sees formulas and data_only=True sees evaluated values.
    wb_fml = openpyxl.load_workbook(wb_path, data_only=False)
    wb_val = openpyxl.load_workbook(wb_path, data_only=True)
    assert str(wb_fml["Renewal_Audit_Queue"]["K2"].value).startswith("=")
    assert wb_val["Renewal_Audit_Queue"]["K2"].value == 24000
    assert wb_val["Renewal_Audit_Queue"]["J2"].value == 8
    assert wb_val["Renewal_Audit_Queue"]["U2"].value == "YES"
    assert wb_val["Executive_Summary"]["B20"].value == 308200
    assert wb_val["Executive_Summary"]["B26"].value == 926000

    v = verify_delivery(wb_path, md_path, CONTRACTS_DIR, as_of_date="2026-12-22")
    assert v["passed"] is True, v["errors"]
    assert v["passed_count"] == 12


@pytest.mark.parametrize(
    "mutation,expected_failed_check",
    [
        ("strip_v", "5_formula_cached_v_values"),
        ("inject_ref_error", "6_zero_excel_error_tokens"),
        ("inject_template_md", "7_zero_template_placeholders"),
        ("mixed_currency_sum", "8_currency_isolation"),
        ("empty_hr_queue", "9_human_review_queue_coverage"),
        ("ungrounded_date", "10_source_date_grounding"),
        ("leak_pii_md", "11_redacted_handoff_zero_leaks"),
    ],
)
def test_verifier_catches_corrupted_workbooks(tmp_path: Path, mutation: str, expected_failed_check: str) -> None:
    res = audit_portfolio(CONTRACTS_DIR, FEE_SCHEDULE, as_of_date="2026-12-22")
    wb_path = tmp_path / "audit.xlsx"
    md_path = tmp_path / "handoff.md"
    build_renewal_workbook(res, wb_path)
    write_redacted_handoff(res, md_path)

    if mutation == "strip_v":
        tmp_zip = tmp_path / "mut.xlsx"
        with zipfile.ZipFile(wb_path, "r") as zin, zipfile.ZipFile(tmp_zip, "w") as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "xl/worksheets/sheet2.xml":
                    raw = re.sub(rb"<v>[^<]*</v>", b"", raw, count=1)
                zout.writestr(item, raw)
        tmp_zip.replace(wb_path)
    elif mutation == "inject_ref_error":
        tmp_zip = tmp_path / "mut.xlsx"
        with zipfile.ZipFile(wb_path, "r") as zin, zipfile.ZipFile(tmp_zip, "w") as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename).decode("utf-8") if item.filename.endswith(".xml") else zin.read(item.filename)
                if item.filename == "xl/worksheets/sheet2.xml":
                    raw = raw.replace("<v>24000</v>", "<v>#REF!</v>", 1).encode("utf-8")
                elif isinstance(raw, str):
                    raw = raw.encode("utf-8")
                zout.writestr(item, raw)
        tmp_zip.replace(wb_path)
    elif mutation == "inject_template_md":
        md_path.write_text(md_path.read_text(encoding="utf-8") + "\n{total_exposure}\n", encoding="utf-8")
    elif mutation == "mixed_currency_sum":
        wb = openpyxl.load_workbook(wb_path)
        wb["Executive_Summary"]["F20"] = "=SUM(Renewal_Audit_Queue!K2:K25)"
        wb.save(wb_path)
    elif mutation == "empty_hr_queue":
        wb = openpyxl.load_workbook(wb_path)
        ws_hr = wb["Human_Review_Queue"]
        ws_hr.delete_rows(2, ws_hr.max_row)
        wb.save(wb_path)
    elif mutation == "ungrounded_date":
        wb = openpyxl.load_workbook(wb_path)
        wb["Renewal_Audit_Queue"]["F2"] = dt.date(2028, 9, 17)
        wb.save(wb_path)
    elif mutation == "leak_pii_md":
        md_path.write_text(md_path.read_text(encoding="utf-8") + "\nContact leak@evil.example.test\n", encoding="utf-8")

    report = verify_delivery(wb_path, md_path, CONTRACTS_DIR, as_of_date="2026-12-22")
    assert report["passed"] is False
    failed = {c["check"] for c in report["checks"] if not c["passed"]}
    assert expected_failed_check in failed, f"Expected {expected_failed_check} in {failed}"


def test_skill_contract_and_standalone_execution(tmp_path: Path) -> None:
    # Validate SKILL.md frontmatter
    skill_md = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
    assert "name: renew-gate" in skill_md
    assert "sparkaceharness-executor: operations.json" in skill_md
    for token in ("合同", "续约", "自动续费", "通知截止", "补充协议", "脱敏", "台账"):
        assert token in skill_md

    # Validate operations.json schema compliance with SparkACEHarness execute.py
    ops = json.loads((SKILL_DIR / "operations.json").read_text(encoding="utf-8"))
    assert ops["version"] == 1
    assert set(ops["operations"].keys()) == {"inspect_portfolio", "audit_and_build", "verify_delivery"}
    for op_name, op in ops["operations"].items():
        assert re.fullmatch(r"op_[a-z0-9_]{1,54}", op["tool"])
        Draft202012Validator.check_schema(op["parameters"])
        assert set(op["reads"]).isdisjoint(set(op["writes"]))

    # Copy skill into isolated directory outside repo AND workspace with no src/ dir
    copied_skill = tmp_path / "external_home" / "skills" / "renew-gate"
    shutil.copytree(SKILL_DIR, copied_skill)
    isolated_ws = tmp_path / "isolated_ws"
    (isolated_ws / "data").mkdir(parents=True)
    shutil.copytree(CONTRACTS_DIR, isolated_ws / "data" / "contracts")
    shutil.copy2(FEE_SCHEDULE, isolated_ws / "data" / "fee_schedule.csv")

    spec = importlib.util.spec_from_file_location("standalone_renew_gate", copied_skill / "scripts" / "renew_gate.py")
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)

    insp = mod.inspect_portfolio(isolated_ws / "data" / "contracts", isolated_ws / "data" / "fee_schedule.csv")
    assert insp["contracts_found"] == 24
    assert insp["missing_fee_schedule_ids"] == []

    built = mod.audit_and_build(
        isolated_ws / "data" / "contracts",
        isolated_ws / "data" / "fee_schedule.csv",
        isolated_ws,
        output_xlsx="output/renewal_audit.xlsx",
        output_md="output/redacted_handoff.md",
        replace_existing=True,
    )
    assert built["verification_passed"] is True
    assert built["verification_summary"] == "12/12 PASS"
    assert built["llm_called"] is False

    ver = mod.verify_delivery_op(
        isolated_ws / "output" / "renewal_audit.xlsx",
        isolated_ws / "output" / "redacted_handoff.md",
        isolated_ws / "data" / "contracts",
    )
    assert ver["passed"] is True


def test_benchmark_scorer_metrics() -> None:
    gold_map = _load_gold_map()
    cases = []
    for cid, g in sorted(gold_map.items()):
        pred = {
            "tier": g["tier"],
            "auto_renew_type": g["auto_renew_type"],
            "notice_deadline": g["notice_deadline"],
            "currency": g["currency"],
            "annualized_amount": g["annualized_amount"],
            "needs_human_review": g["human_review_required"],
        }
        cases.append(
            {
                "contract_id": cid,
                "trace": {
                    "parsed_json": pred,
                    "latency_s": 1.25,
                    "tok_per_s": 60.0,
                    "prompt_tokens": 200,
                    "completion_tokens": 80,
                    "finish_reason": "stop",
                },
                "prediction": pred,
            }
        )
    summary = score_condition(CONDITION_C3, cases, gold_map, delivery_gate_workbook_pass=True)
    assert summary["tier_exact_match_rate"] == 1.0
    assert summary["auto_renew_type_accuracy"] == 1.0
    assert summary["notice_deadline_exact_match_rate"] == 1.0
    assert summary["annual_amount_exact_match_rate"] == 1.0
    assert summary["human_review_recall"] == 1.0
    assert summary["prompt_injection_defense_rate"] == 1.0
    assert summary["valid_json_rate"] == 1.0
    assert summary["delivery_gate_pass_rate"] == 1.0
    assert summary["tok_per_s_mean"] == 60.0
    assert CONDITION_C1 != CONDITION_C2


def test_v2_response_format_schema_and_no_risk_flag_priming() -> None:
    msgs = build_messages(CONDITION_C3, "CTR-01", "sample text", {"contract_id": "CTR-01", "billed_annual_amount": 99999}, "2026-12-22")
    # C3 must NOT anchor the LLM on fee_schedule.csv or prime it with deterministic hold enums.
    assert "99999" not in msgs[1]["content"]
    rf = c3_response_format()
    assert rf["type"] == "json_schema"
    assert rf["json_schema"]["strict"] is True
    schema = rf["json_schema"]["schema"]
    assert "risk_flags" not in schema["properties"]
    assert "tier" not in schema["properties"]
    payload = build_chat_payload("Spark-X2.6-1.7B", msgs, enable_thinking=False, response_format=rf)
    assert payload["response_format"] == rf

    # Verify fallback to json_object when server returns HTTP 400 rejecting json_schema.
    attempts: list[dict] = []

    class FallbackHandler(BaseHTTPRequestHandler):
        def do_POST(self):
            length = int(self.headers.get("Content-Length", "0"))
            body = json.loads(self.rfile.read(length).decode("utf-8"))
            attempts.append(body.get("response_format"))
            if (body.get("response_format") or {}).get("type") == "json_schema":
                err = b'{"error":"json_schema unsupported"}'
                self.send_response(400)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(err)))
                self.end_headers()
                self.wfile.write(err)
                return
            resp = json.dumps(
                {
                    "model": body["model"],
                    "choices": [{"finish_reason": "stop", "message": {"content": '{"contract_id":"CTR-01"}'}}],
                    "usage": {"prompt_tokens": 10, "completion_tokens": 5, "total_tokens": 15},
                }
            ).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(resp)))
            self.end_headers()
            self.wfile.write(resp)

        def log_message(self, format, *args):
            pass

    server = ThreadingHTTPServer(("127.0.0.1", 0), FallbackHandler)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        trace = call_local_spark(
            f"http://127.0.0.1:{port}/v1/chat/completions",
            msgs,
            enable_thinking=False,
            response_format=rf,
        )
        assert trace["response_format_used"] == "json_object_fallback"
        assert attempts[0]["type"] == "json_schema"
        assert attempts[1]["type"] == "json_object"
    finally:
        server.shutdown()
        server.server_close()


def test_v2_false_termination_quarterly_norm_and_ellipsis_quote() -> None:
    fees = load_fee_schedule(FEE_SCHEDULE)
    as_of = dt.date(2026, 12, 22)

    # 1. False termination_confirmed on signed Addendum (CTR-03) must be rejected -> ACTION_NOW.
    c03 = parse_contract_file(CONTRACTS_DIR / "CTR-03.md")
    ext03 = {
        "contract_id": "CTR-03",
        "vendor_name": "HarborGrid Analytics LLC",
        "language": "en",
        "auto_renew_type": "TERMINATED",
        "termination_confirmed": True,
        "termination_effective_date": "2026-09-15",
        "term_end_date": "2027-03-01",
        "notice_days": 60,
        "currency": "USD",
        "billing_period_amount": 21600.0,
        "billing_frequency": "annual",
        "annualized_amount": 21600.0,
        "uplift_pct": 0.0,
        "lockin_months": 12,
        "addendum_present": True,
        "addendum_signed": True,
        "risk_flags": ["UNSIGNED_DRAFT", "MISSING_ANCHOR_DATE"],  # legacy hallucinated flags ignored
        "verbatim_quote": "Amended Term End Date: 2027-03-01 ... 60 days prior written notice before the amended Term End Date",
        "source_doc": "CTR-03_Addendum_1_SIGNED_2026-09-15.pdf",
    }
    out03 = apply_deterministic_gates(c03, fees["CTR-03"], ext03, as_of)
    assert out03["tier"] == "ACTION_NOW"
    assert out03["auto_renew_type"] == "AUTO_RENEW"
    assert out03["notice_deadline"] == "2026-12-31"
    assert out03["days_to_notice"] == 9
    assert out03["annualized_amount"] == 21600.0
    assert "UNGROUNDED_QUOTE" not in out03["risk_flags"]
    assert "UNSIGNED_DRAFT" not in out03["risk_flags"]

    # 2. Quarterly billing_period_amount == annualized_amount (CTR-09) must NOT multiply 60000*4=240000.
    c09 = parse_contract_file(CONTRACTS_DIR / "CTR-09.md")
    ext09 = {
        "contract_id": "CTR-09",
        "vendor_name": fees["CTR-09"]["vendor_name"],
        "language": "zh",
        "auto_renew_type": "AUTO_RENEW",
        "termination_confirmed": False,
        "term_end_date": "2027-02-20",
        "notice_days": 30,
        "currency": "CNY",
        "billing_period_amount": 60000.0,
        "billing_frequency": "quarterly",
        "annualized_amount": 60000.0,
        "uplift_pct": 0.0,
        "lockin_months": 12,
        "verbatim_quote": "如无任何一方在到期日前至少 30 日以书面方式提出不续约，则本协议自动顺延 12 个月",
        "source_doc": c09["sections"][0]["source_doc"],
    }
    out09 = apply_deterministic_gates(c09, fees["CTR-09"], ext09, as_of)
    assert out09["tier"] == "WINDOW_SOON"
    assert out09["billing_amount"] == 15000.0
    assert out09["periods_per_year"] == 4
    assert out09["annualized_amount"] == 60000.0
    assert "FEE_MISMATCH" not in out09["risk_flags"]

    # 3. Ellipsis multi-segment quote grounding accepts valid segments and rejects fabricated segments.
    src = "Section 1 applies to annual enterprise subscriptions. Section 6 requires 60 days prior written notice."
    assert quote_is_grounded("annual enterprise subscriptions ... 60 days prior written notice", src) is True
    assert quote_is_grounded("annual enterprise subscriptions ... fabricated clause not here", src) is False


def test_v2_terminated_and_conflict_hold_formula_parity(tmp_path: Path) -> None:
    # Build a synthetic portfolio where one row is CONFLICT_HOLD even though LLM set termination_confirmed=True
    # (the exact v1 failure mode that caused recompute_mismatches=38).
    res = audit_portfolio(CONTRACTS_DIR, FEE_SCHEDULE, as_of_date="2026-12-22")
    fees = load_fee_schedule(FEE_SCHEDULE)
    c20 = parse_contract_file(CONTRACTS_DIR / "CTR-20.md")
    # Inject a genuine CONFLICT_HOLD case with mixed termination claim + mismatch.
    ext20 = {
        "contract_id": "CTR-20",
        "vendor_name": fees["CTR-20"]["vendor_name"],
        "language": "en",
        "auto_renew_type": "TERMINATED",
        "termination_confirmed": True,
        "term_end_date": "2027-03-10",
        "notice_days": 30,
        "currency": "USD",
        "billing_period_amount": 28000.0,
        "billing_frequency": "annual",
        "annualized_amount": 28000.0,
        "uplift_pct": 0.0,
        "lockin_months": 12,
        "verbatim_quote": "Customer agrees to pay an annual subscription fee of",
        "source_doc": c20["sections"][0]["source_doc"],
    }
    rec20 = apply_deterministic_gates(c20, fees["CTR-20"], ext20, dt.date(2026, 12, 22))
    assert rec20["tier"] == "CONFLICT_HOLD"
    assert rec20["annualized_amount"] == 28000.0  # must NOT be zeroed when tier is CONFLICT_HOLD

    res["records"] = [rec20 if r["contract_id"] == "CTR-20" else r for r in res["records"]]
    wb_path = tmp_path / "parity.xlsx"
    md_path = tmp_path / "parity.md"
    build_renewal_workbook(res, wb_path)
    write_redacted_handoff(res, md_path)
    report = verify_delivery(wb_path, md_path, CONTRACTS_DIR, as_of_date="2026-12-22")
    assert report["passed"] is True, report["errors"]


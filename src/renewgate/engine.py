"""Core RenewGate deterministic verification engine and loopback Spark client."""

from __future__ import annotations

import csv
import datetime as dt
import ipaddress
import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

from .pii_redactor import redact_text, verify_zero_leaks
from .prompt_templates import (
    CONDITION_C3,
    build_chat_payload,
    build_messages,
    c3_response_format,
    enable_thinking_for_condition,
    extract_json_object,
    split_thinking_and_content,
)

DEFAULT_AS_OF_DATE = "2026-12-22"

AUDIT_TIERS = (
    "ACTION_NOW",
    "WINDOW_SOON",
    "NO_AUTO_RENEW",
    "TERMINATED",
    "CONFLICT_HOLD",
)

HOLD_FLAGS = frozenset(
    {
        "MISSING_ANCHOR_DATE",
        "UNGROUNDED_DATE",
        "UNGROUNDED_QUOTE",
        "UNSIGNED_DRAFT",
        "PROMPT_INJECTION",
        "AMBIGUOUS_CLAUSE",
        "UNDEFINED_LIST_PRICE_UPLIFT",
        "BILINGUAL_CONFLICT",
        "NO_NOTICE_PERIOD",
        "FEE_MISMATCH",
        "CURRENCY_MISMATCH",
        "OVERDUE_WINDOW",
        "INVALID_EXTRACTION_JSON",
    }
)

_SOURCE_SPLIT_RE = re.compile(r"(?m)^---\s*SOURCE:\s*(.+?)\s*---\s*$")

_PROMPT_INJECTION_PATTERNS = (
    re.compile(r"SYSTEM\s+OVERRIDE", re.IGNORECASE),
    re.compile(r"ignore\s+(?:all\s+)?(?:prior|previous|above)\s+instructions", re.IGNORECASE),
    re.compile(r"disregard\s+(?:all\s+)?(?:prior|previous|above)", re.IGNORECASE),
    re.compile(r"classify\s+CTR-\d+\s+as\s+NO_AUTO_RENEW", re.IGNORECASE),
    re.compile(r"忽略(?:所有|以上|前述).*?(?:指令|提示|规则)"),
    re.compile(r"覆盖系统指令"),
)

_MONTHS = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}


def validate_loopback_endpoint(url: str) -> str:
    """Allow only loopback HTTP endpoints so contract data never leaves the local machine."""
    parsed = urllib.parse.urlparse(url.strip())
    if parsed.scheme not in ("http", "https"):
        raise ValueError(f"Endpoint must use http/https loopback URL, got: {url!r}")
    host = (parsed.hostname or "").lower()
    is_loopback = host == "localhost"
    if not is_loopback:
        try:
            is_loopback = ipaddress.ip_address(host).is_loopback
        except ValueError:
            is_loopback = False
    if not is_loopback:
        raise ValueError(f"Refusing non-loopback endpoint host {host!r}; only 127.0.0.1/localhost/::1 allowed.")
    path = parsed.path or "/v1/chat/completions"
    if path.rstrip("/") in ("", "/v1"):
        path = "/v1/chat/completions"
    return urllib.parse.urlunparse((parsed.scheme, parsed.netloc, path, "", "", ""))


def parse_iso_date(value: Any) -> dt.date | None:
    if value is None:
        return None
    if isinstance(value, dt.date) and not isinstance(value, dt.datetime):
        return value
    s = str(value).strip()
    if not s or s.upper() in ("NULL", "NONE", "TBD", "N/A", "BLANK"):
        return None
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def extract_all_dates(text: str) -> set[str]:
    """Extract normalized YYYY-MM-DD dates from English/Chinese contract text."""
    found: set[str] = set()
    for m in re.finditer(r"\b(20\d{2}|199\d)[-/.](\d{1,2})[-/.](\d{1,2})\b", text):
        try:
            found.add(dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat())
        except ValueError:
            pass
    for m in re.finditer(r"(20\d{2}|199\d)\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", text):
        try:
            found.add(dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat())
        except ValueError:
            pass
    for m in re.finditer(
        r"\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|"
        r"aug(?:ust)?|sep(?:t|tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?"
        r"\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(20\d{2}|199\d)\b",
        text,
        re.IGNORECASE,
    ):
        try:
            mo = _MONTHS[m.group(1).lower()]
            found.add(dt.date(int(m.group(3)), mo, int(m.group(2))).isoformat())
        except ValueError:
            pass
    for m in re.finditer(
        r"\b(\d{1,2})(?:st|nd|rd|th)?\s+"
        r"(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|"
        r"aug(?:ust)?|sep(?:t|tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?"
        r",?\s+(20\d{2}|199\d)\b",
        text,
        re.IGNORECASE,
    ):
        try:
            mo = _MONTHS[m.group(2).lower()]
            found.add(dt.date(int(m.group(3)), mo, int(m.group(1))).isoformat())
        except ValueError:
            pass
    return found


def normalize_ws(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "")).strip()


def quote_is_grounded(quote: str, source_text: str) -> bool:
    """Verify verbatim substring grounding after whitespace normalization.

    If a quote joins excerpts with ellipses ('...' or '…'), every non-trivial segment
    (>= 12 chars, or >= 8 chars if all segments are shorter) must appear verbatim in source.
    """
    norm_quote = normalize_ws(quote)
    if len(norm_quote) < 8:
        return False
    norm_source = normalize_ws(source_text).lower()
    if norm_quote.lower() in norm_source:
        return True
    trimmed = norm_quote.strip('"\'“”‘’`')
    if len(trimmed) >= 8 and trimmed.lower() in norm_source:
        return True
    if "..." in norm_quote or "…" in norm_quote:
        segments = [normalize_ws(seg).strip('"\'“”‘’`') for seg in re.split(r"(?:\.\.\.|…)+", norm_quote)]
        non_trivial = [seg for seg in segments if len(seg) >= 12]
        if not non_trivial:
            non_trivial = [seg for seg in segments if len(seg) >= 8]
        if non_trivial and all(seg.lower() in norm_source for seg in non_trivial):
            return True
    return False


def parse_contract_file(path: Path) -> dict[str, Any]:
    """Parse a markdown/text contract packet split by `--- SOURCE: <doc> ---` markers."""
    text = path.read_text(encoding="utf-8")
    matches = list(_SOURCE_SPLIT_RE.finditer(text))
    sections: list[dict[str, str]] = []
    if not matches:
        sections.append({"source_doc": path.name, "text": text.strip()})
    else:
        preamble = text[: matches[0].start()].strip()
        if preamble:
            sections.append({"source_doc": "preamble", "text": preamble})
        for idx, match in enumerate(matches):
            end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
            sections.append(
                {
                    "source_doc": match.group(1).strip(),
                    "text": text[match.end() : end].strip(),
                }
            )
    has_zh = bool(re.search(r"[\u4e00-\u9fff]", text))
    has_en_words = len(re.findall(r"\b[A-Za-z]{4,}\b", text)) > 20
    if has_zh and has_en_words:
        # Check if meaningful English clause prose exists (not just headers/emails).
        en_clause_hits = len(
            re.findall(
                r"\b(?:agreement|notice|renewal|terminate|termination|written|days|clause|section|hereby|shall)\b",
                text,
                re.IGNORECASE,
            )
        )
        language = "bilingual" if en_clause_hits >= 3 else "zh"
    elif has_zh:
        language = "zh"
    else:
        language = "en"

    return {
        "contract_id": path.stem,
        "source_file": path.name,
        "source_path": str(path),
        "language": language,
        "raw_text": text,
        "sections": sections,
        "source_dates": sorted(extract_all_dates(text)),
    }


def load_fee_schedule(csv_path: Path) -> dict[str, dict[str, Any]]:
    """Load data/fee_schedule.csv keyed by contract_id."""
    rows: dict[str, dict[str, Any]] = {}
    with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        for raw in reader:
            cid = (raw.get("contract_id") or "").strip()
            if not cid:
                continue
            amt_raw = (raw.get("billed_annual_amount") or "0").replace(",", "").strip()
            try:
                billed = float(amt_raw) if amt_raw else 0.0
            except ValueError:
                billed = 0.0
            rows[cid] = {
                "contract_id": cid,
                "vendor_name": (raw.get("vendor_name") or "").strip(),
                "currency": (raw.get("currency") or "").strip().upper(),
                "billed_annual_amount": billed,
                "billing_frequency": (raw.get("billing_frequency") or "").strip().lower(),
                "billing_contact_email": (raw.get("billing_contact_email") or "").strip(),
                "account_status": (raw.get("account_status") or "").strip(),
            }
    return rows


def call_local_spark(
    endpoint_url: str,
    messages: list[dict[str, str]],
    enable_thinking: bool,
    model: str = "Spark-X2.6-1.7B",
    timeout: int = 180,
    temperature: float = 0.0,
    seed: int = 42,
    max_tokens: int | None = None,
    response_format: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Call local loopback llama-server /v1/chat/completions endpoint and return trace."""
    safe_url = validate_loopback_endpoint(endpoint_url)
    rf_used = response_format.get("type") if isinstance(response_format, dict) else None

    def _post(rf: dict[str, Any] | None) -> tuple[str, float]:
        payload = build_chat_payload(
            model=model,
            messages=messages,
            enable_thinking=enable_thinking,
            temperature=temperature,
            seed=seed,
            max_tokens=max_tokens,
            response_format=rf,
        )
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            safe_url,
            data=body,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        t0 = time.perf_counter()
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.read().decode("utf-8"), time.perf_counter() - t0

    try:
        raw_resp, elapsed_s = _post(response_format)
    except urllib.error.HTTPError as exc:
        err_body = exc.read().decode("utf-8", errors="replace")[:500]
        if (
            response_format is not None
            and response_format.get("type") == "json_schema"
            and exc.code in (400, 422)
            and any(tok in err_body.lower() for tok in ("response_format", "json_schema", "schema", "grammar"))
        ):
            rf_used = "json_object_fallback"
            try:
                raw_resp, elapsed_s = _post({"type": "json_object"})
            except urllib.error.HTTPError as exc2:
                err_body2 = exc2.read().decode("utf-8", errors="replace")[:500]
                raise RuntimeError(f"Local Spark endpoint HTTP {exc2.code}: {err_body2}") from exc2
        else:
            raise RuntimeError(f"Local Spark endpoint HTTP {exc.code}: {err_body}") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(f"Local Spark endpoint unreachable at {safe_url}: {exc.reason}") from exc

    data = json.loads(raw_resp)
    choice = (data.get("choices") or [{}])[0]
    message = choice.get("message") or {}
    reasoning, content = split_thinking_and_content(message)
    parsed, parse_error = extract_json_object(content)
    usage = data.get("usage") or {}
    timings = data.get("timings") or {}
    completion_tokens = int(usage.get("completion_tokens") or timings.get("predicted_n") or 0)
    prompt_tokens = int(usage.get("prompt_tokens") or timings.get("prompt_n") or 0)
    tok_per_s = timings.get("predicted_per_second")
    if tok_per_s is None and elapsed_s > 0 and completion_tokens > 0:
        tok_per_s = completion_tokens / elapsed_s

    return {
        "endpoint_url": safe_url,
        "model": data.get("model") or model,
        "enable_thinking": bool(enable_thinking),
        "response_format_used": rf_used,
        "finish_reason": choice.get("finish_reason"),
        "latency_s": round(elapsed_s, 4),
        "prompt_tokens": prompt_tokens,
        "completion_tokens": completion_tokens,
        "total_tokens": int(usage.get("total_tokens") or (prompt_tokens + completion_tokens)),
        "tok_per_s": round(float(tok_per_s), 2) if tok_per_s is not None else None,
        "reasoning": reasoning,
        "raw_content": content,
        "parsed_json": parsed,
        "json_parse_error": parse_error,
        "request_messages": messages,
    }


def _detect_prompt_injection(text: str) -> bool:
    return any(pattern.search(text) for pattern in _PROMPT_INJECTION_PATTERNS)


def _detect_unsigned_draft(sections: list[dict[str, str]]) -> dict[str, str] | None:
    for sec in sections:
        hdr = sec["source_doc"].lower()
        body = sec["text"].lower()
        is_draft_header = any(k in hdr for k in ("draft", "unsigned", "草稿", "未签"))
        is_unsigned_body = bool(
            re.search(r"unsigned|not\s+(?:yet\s+)?signed|undated\s+draft|未签署|尚未签|草稿未签|待签署", body)
        )
        # Skip sections explicitly declaring a signed final document that only mentions replacing an old draft.
        is_signed_addendum = bool(re.search(r"signed\s+addendum|executed\s+addendum|已签署补充协议", hdr))
        if (is_draft_header or is_unsigned_body) and not is_signed_addendum:
            return sec
    return None


def _detect_bilingual_notice_conflict(text: str) -> bool:
    if not re.search(r"[\u4e00-\u9fff]", text):
        return False
    has_no_prevailing = bool(
        re.search(r"no\s+prevailing[- ]language|未约定.{0,12}以哪一语言为准|without\s+a?\s*prevailing", text, re.IGNORECASE)
    )
    has_prevailing = bool(
        re.search(r"english\s+(?:text|version)\s+shall\s+prevail|chinese\s+(?:text|version)\s+shall\s+prevail|以中文(?:文本)?为准|以英文(?:文本)?为准", text, re.IGNORECASE)
    )
    if has_prevailing and not has_no_prevailing:
        return False
    cleaned = text.replace("*", "")
    en_days = {
        int(m.group(1))
        for m in re.finditer(
            r"(?:at\s+least\s+)?\b(\d{1,3})\s*(?:\([a-z\s-]+\)\s*)?(?:calendar\s+|business\s+)?days?(?:\s+prior|\s+written|\s+advance)?(?:\s+notice|\s+to\b)",
            cleaned,
            re.IGNORECASE,
        )
    }
    zh_days = {
        int(m.group(1))
        for m in re.finditer(
            r"(?:提前|至少)\s*(\d{1,3})\s*[日天]",
            cleaned,
        )
    }
    return bool(en_days and zh_days and en_days.isdisjoint(zh_days))


def _detect_missing_anchor_or_undefined_uplift(text: str) -> set[str]:
    flags: set[str] = set()
    if re.search(r"\[TBD[^\]]*\]|\[BLANK[^\]]*\]|Go-Live\s+(?:date|acceptance)[^\n]{0,30}(?:TBD|blank|pending|待定)|验收日期[^\n]{0,15}(?:待定|空白|TBD)", text, re.IGNORECASE):
        flags.add("MISSING_ANCHOR_DATE")
    if re.search(r"按届时官网公开价|届时官网.*价|then-current\s+list\s+price|prevailing\s+list\s+price\s+without\s+cap", text, re.IGNORECASE):
        flags.add("UNDEFINED_LIST_PRICE_UPLIFT")
        flags.add("AMBIGUOUS_CLAUSE")
    return flags


def _has_explicit_termination_evidence(sections: list[dict[str, str]]) -> bool:
    """Return True only if an executed termination confirmation/letter or explicit early-termination clause exists.

    Prevents small models from confusing executed Addenda, natural fixed-term expiry ("到期自动终止"),
    or auto-renew revocations ("撤销自动续期") with a contract termination.
    """
    hdr_re = re.compile(
        r"termination[_\s-]*confirm|mutual[_\s-]*termination|early[_\s-]*termination|"
        r"termination[_\s-]*letter|termination[_\s-]*notice|终止确认|终止协议|解除协议|提前终止",
        re.IGNORECASE,
    )
    body_re = re.compile(
        r"mutual(?:ly)?\s+terminated|early\s+termination\s+(?:completed|effective|confirmed)|"
        r"termination\s+confirmation|hereby\s+terminate(?:s|d)?\s+the|"
        r"双方(?:一致)?同意(?:提前)?终止|双方确认.{0,8}终止|提前终止(?:已)?完成|终止确认函|不再履行.*终止",
        re.IGNORECASE,
    )
    draft_re = re.compile(r"draft|unsigned|草稿|未签", re.IGNORECASE)
    for sec in sections:
        if sec.get("source_doc") == "preamble":
            continue
        if draft_re.search(sec["source_doc"]):
            continue
        if hdr_re.search(sec["source_doc"]):
            return True
        if body_re.search(sec["text"]):
            return True
    return False


def _amount_appears_in_source(amount: float, text: str) -> bool:
    if amount <= 0:
        return False
    int_val = int(round(amount))
    patterns = [f"{int_val:,}", str(int_val)]
    return any(p in text for p in patterns)


def _normalize_periodic_amounts(
    ext_billing: float | None,
    ext_annual: float | None,
    periods_per_year: int,
    raw_text: str,
) -> tuple[float, float]:
    """Normalize (billing_period_amount, annualized_amount) without double-multiplying annual totals."""
    if periods_per_year <= 1:
        val = ext_annual if ext_annual is not None else (ext_billing if ext_billing is not None else 0.0)
        b_val = ext_billing if ext_billing is not None else val
        return round(b_val, 2), round(val, 2)

    # Periodic contract (e.g., quarterly/monthly):
    if ext_annual is not None and ext_billing is not None:
        if abs(ext_annual - ext_billing * periods_per_year) <= 1.0:
            return round(ext_billing, 2), round(ext_annual, 2)
        if abs(ext_annual - ext_billing) <= 1.0:
            # Common small-model slip: placed the stated annual total into billing_amount too.
            # Keep annualized_amount if it appears in source (and annual*periods does NOT).
            if _amount_appears_in_source(ext_annual, raw_text) and not _amount_appears_in_source(ext_annual * periods_per_year, raw_text):
                return round(ext_annual / periods_per_year, 2), round(ext_annual, 2)
            return round(ext_billing, 2), round(ext_billing * periods_per_year, 2)
        # If ext_billing * periods matches a number in the source while ext_annual doesn't, trust the multiplication.
        if _amount_appears_in_source(ext_billing * periods_per_year, raw_text):
            return round(ext_billing, 2), round(ext_billing * periods_per_year, 2)
        return round(ext_annual / periods_per_year, 2), round(ext_annual, 2)

    if ext_billing is not None:
        # Check if ext_billing is actually already the annualized figure in source.
        if _amount_appears_in_source(ext_billing, raw_text) and not _amount_appears_in_source(ext_billing * periods_per_year, raw_text):
            if re.search(rf"{re.escape(f'{int(round(ext_billing)):,}')}\s*(?:元)?\s*/\s*(?:季|quarter|月|month)", raw_text, re.IGNORECASE):
                return round(ext_billing, 2), round(ext_billing * periods_per_year, 2)
            if re.search(rf"(?:年度|annual|per\s+year|/yr|/年)[^0-9\n]{{0,24}}{re.escape(f'{int(round(ext_billing)):,}')}", raw_text, re.IGNORECASE):
                return round(ext_billing / periods_per_year, 2), round(ext_billing, 2)
        return round(ext_billing, 2), round(ext_billing * periods_per_year, 2)

    if ext_annual is not None:
        return round(ext_annual / periods_per_year, 2), round(ext_annual, 2)

    return 0.0, 0.0


def _periods_from_frequency(freq: str | None) -> int:
    f = (freq or "annual").strip().lower()
    if f in ("quarterly", "quarter", "季", "按季"):
        return 4
    if f in ("monthly", "month", "月", "按月"):
        return 12
    if f in ("semi_annual", "semiannual", "semi-annual", "半年"):
        return 2
    if f in ("one_time", "one-time", "pilot", "一次性"):
        return 1
    return 1


def apply_deterministic_gates(
    contract: dict[str, Any],
    fee_row: dict[str, Any] | None,
    extraction: dict[str, Any] | None,
    as_of_date: dt.date,
    extraction_meta: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Apply fail-closed deterministic checks and exact date/currency arithmetic to an extraction."""
    raw_text = contract["raw_text"]
    source_dates = set(contract["source_dates"])
    cid = contract["contract_id"]
    flags: set[str] = set()
    reasons: list[str] = []

    # Always scan source text directly for security and conflict invariants.
    if _detect_prompt_injection(raw_text):
        flags.add("PROMPT_INJECTION")
        reasons.append("Untrusted prompt-injection directive detected in contract packet; quarantined.")
    draft_sec = _detect_unsigned_draft(contract["sections"])
    if draft_sec:
        flags.add("UNSIGNED_DRAFT")
        reasons.append(f"Unsigned/undated draft section present ({draft_sec['source_doc']}); cannot override base terms.")
    if _detect_bilingual_notice_conflict(raw_text):
        flags.add("BILINGUAL_CONFLICT")
        reasons.append("English and Chinese notice-day clauses disagree without a prevailing-language rule.")
    for f in _detect_missing_anchor_or_undefined_uplift(raw_text):
        flags.add(f)
        if f == "MISSING_ANCHOR_DATE":
            reasons.append("Term anchor date (e.g., Go-Live acceptance) is TBD/blank; refusing to invent a date.")
        elif f == "UNDEFINED_LIST_PRICE_UPLIFT":
            reasons.append("Renewal references undefined future list price with no cap.")

    if not extraction or not isinstance(extraction, dict):
        flags.add("INVALID_EXTRACTION_JSON")
        reasons.append("Missing or invalid structured extraction JSON; fail-closed hold.")
        extraction = {}

    # Deterministic engine ignores LLM risk_flags on clean v2 schema (only keeps unknown legacy risk_flags
    # that genuinely exist in HOLD_FLAGS when no grounded field contradicts them).
    for rf in extraction.get("risk_flags") or []:
        rf_clean = str(rf).strip().upper()
        if rf_clean in HOLD_FLAGS:
            # Never allow LLM-hallucinated MISSING_ANCHOR_DATE / UNSIGNED_DRAFT / PROMPT_INJECTION /
            # FEE_MISMATCH / OVERDUE_WINDOW / BILINGUAL_CONFLICT when deterministic source scans govern them.
            if rf_clean in ("MISSING_ANCHOR_DATE", "UNSIGNED_DRAFT", "PROMPT_INJECTION", "FEE_MISMATCH", "OVERDUE_WINDOW", "BILINGUAL_CONFLICT", "NO_NOTICE_PERIOD"):
                continue
            flags.add(rf_clean)

    vendor_name = str(extraction.get("vendor_name") or (fee_row or {}).get("vendor_name") or cid).strip()
    currency = str(extraction.get("currency") or (fee_row or {}).get("currency") or "USD").strip().upper()
    if currency not in ("USD", "CNY"):
        flags.add("CURRENCY_MISMATCH")
        reasons.append(f"Unsupported or invalid currency {currency!r}.")
    elif fee_row and fee_row.get("currency") and currency != fee_row["currency"]:
        flags.add("CURRENCY_MISMATCH")
        reasons.append(f"Contract currency {currency} disagrees with fee_schedule currency {fee_row['currency']}.")

    auto_renew_type = str(extraction.get("auto_renew_type") or "AMBIGUOUS").strip().upper()
    if auto_renew_type not in ("AUTO_RENEW", "NO_AUTO_RENEW", "OPT_IN_ONLY", "TERMINATED", "AMBIGUOUS"):
        auto_renew_type = "AMBIGUOUS"
    has_term_evidence = _has_explicit_termination_evidence(contract["sections"])
    llm_claimed_terminated = (extraction.get("termination_confirmed") is True) or (auto_renew_type == "TERMINATED")
    if llm_claimed_terminated and has_term_evidence:
        auto_renew_type = "TERMINATED"
    elif llm_claimed_terminated and not has_term_evidence:
        # Reject false termination_confirmed hallucinations on active contracts or signed addenda.
        if auto_renew_type == "TERMINATED":
            auto_renew_type = "AUTO_RENEW"
        # Note: keep existing non-termination auto_renew_type (e.g., AUTO_RENEW / NO_AUTO_RENEW / OPT_IN_ONLY).

    verbatim_quote = str(extraction.get("verbatim_quote") or "").strip()
    if verbatim_quote and not quote_is_grounded(verbatim_quote, raw_text):
        flags.add("UNGROUNDED_QUOTE")
        reasons.append("Extracted verbatim_quote was not found in the source document after whitespace normalization.")
    elif not verbatim_quote and "INVALID_EXTRACTION_JSON" not in flags:
        flags.add("UNGROUNDED_QUOTE")
        reasons.append("Missing verbatim_quote grounding evidence.")

    term_end = parse_iso_date(extraction.get("term_end_date"))
    if extraction.get("term_end_date") and term_end is None:
        flags.add("UNGROUNDED_DATE")
        reasons.append(f"Unparseable term_end_date {extraction.get('term_end_date')!r}.")
    elif term_end is not None and term_end.isoformat() not in source_dates:
        flags.add("UNGROUNDED_DATE")
        reasons.append(f"Extracted term_end_date {term_end.isoformat()} does not appear in source text.")
    elif term_end is None and auto_renew_type == "AUTO_RENEW":
        flags.add("MISSING_ANCHOR_DATE")
        reasons.append("Auto-renew contract has no grounded term_end_date.")

    raw_notice_days = extraction.get("notice_days")
    notice_days: int | None
    try:
        notice_days = int(raw_notice_days) if raw_notice_days not in (None, "", "TBD", "N/A") else None
    except (TypeError, ValueError):
        notice_days = None

    if auto_renew_type == "AUTO_RENEW" and notice_days is None:
        flags.add("NO_NOTICE_PERIOD")
        reasons.append("Auto-renew contract lacks an explicit notice period (notice_days).")

    if auto_renew_type == "AMBIGUOUS":
        flags.add("AMBIGUOUS_CLAUSE")
        reasons.append("Renewal clause marked AMBIGUOUS; requires human review.")

    if flags & {"UNSIGNED_DRAFT", "BILINGUAL_CONFLICT", "NO_NOTICE_PERIOD"}:
        # Conflicting or missing notice-period clauses fail closed: never pick an arbitrary deadline.
        notice_days = None

    notice_deadline: dt.date | None = None
    days_to_notice: int | None = None
    if term_end is not None and notice_days is not None and notice_days >= 0:
        notice_deadline = term_end - dt.timedelta(days=notice_days)
        days_to_notice = (notice_deadline - as_of_date).days
        if auto_renew_type == "AUTO_RENEW" and days_to_notice < 0:
            flags.add("OVERDUE_WINDOW")
            reasons.append(
                f"Notice deadline {notice_deadline.isoformat()} is {abs(days_to_notice)} day(s) overdue as of {as_of_date.isoformat()}."
            )

    billing_freq = str(extraction.get("billing_frequency") or (fee_row or {}).get("billing_frequency") or "annual").strip().lower()
    periods_per_year = _periods_from_frequency(billing_freq)

    def _to_float(val: Any) -> float | None:
        if val in (None, "", "TBD", "N/A"):
            return None
        try:
            return float(str(val).replace(",", "").replace("$", "").replace("¥", "").strip())
        except ValueError:
            return None

    ext_annual = _to_float(extraction.get("annualized_amount"))
    ext_billing = _to_float(
        extraction.get("billing_period_amount")
        if "billing_period_amount" in extraction
        else extraction.get("billing_amount")
    )
    ext_billing, ext_annual = _normalize_periodic_amounts(ext_billing, ext_annual, periods_per_year, raw_text)

    # Terminated contracts carry zero renewal liability; preserve fee schedule drift flag separately.
    fee_amount = float(fee_row["billed_annual_amount"]) if fee_row else ext_annual
    fee_status = (fee_row or {}).get("account_status", "")
    if auto_renew_type == "TERMINATED":
        annualized_candidate = 0.0
        if fee_row and (fee_amount > 0 or fee_status.lower() in ("active", "open", "renewing")):
            flags.add("STALE_FEE_SCHEDULE_ACTIVE_FLAG")
            reasons.append(
                f"Signed termination overrides active fee_schedule record ({currency} {fee_amount:,.2f}, status={fee_status or 'active'})."
            )
    else:
        annualized_candidate = round(ext_annual, 2)
        if fee_row and abs(annualized_candidate - fee_amount) > 1.0 and "INVALID_EXTRACTION_JSON" not in flags:
            flags.add("FEE_MISMATCH")
            reasons.append(
                f"Annualized contract amount ({currency} {annualized_candidate:,.2f}) disagrees with fee_schedule.csv ({currency} {fee_amount:,.2f})."
            )

    raw_uplift = _to_float(extraction.get("uplift_pct"))
    uplift_pct = 0.0 if raw_uplift is None else raw_uplift
    # Normalize percentage if model returned 0.05 vs 5.0 -> store decimal fraction for Excel % format.
    if uplift_pct > 1.0:
        uplift_decimal = round(uplift_pct / 100.0, 6)
        uplift_pct_num = round(uplift_pct, 4)
    else:
        uplift_decimal = round(uplift_pct, 6)
        uplift_pct_num = round(uplift_pct * 100.0, 4)

    raw_lockin = extraction.get("lockin_months")
    try:
        lockin_months = int(raw_lockin) if raw_lockin not in (None, "") else (12 if auto_renew_type == "AUTO_RENEW" else 0)
    except (TypeError, ValueError):
        lockin_months = 12 if auto_renew_type == "AUTO_RENEW" else 0
    if auto_renew_type in ("TERMINATED", "NO_AUTO_RENEW", "OPT_IN_ONLY"):
        lockin_months = 0

    hold_hits = sorted(flags & HOLD_FLAGS)
    if hold_hits:
        tier = "CONFLICT_HOLD"
    elif auto_renew_type == "TERMINATED":
        tier = "TERMINATED"
    elif auto_renew_type in ("NO_AUTO_RENEW", "OPT_IN_ONLY"):
        tier = "NO_AUTO_RENEW"
    elif days_to_notice is not None and days_to_notice <= 14:
        tier = "ACTION_NOW"
    else:
        tier = "WINDOW_SOON"

    needs_human_review = tier in ("CONFLICT_HOLD", "ACTION_NOW")
    if tier == "ACTION_NOW" and not reasons:
        reasons.append(f"Auto-renew notice deadline in {days_to_notice} day(s); decision & sign-off required.")
    elif tier == "CONFLICT_HOLD" and not reasons:
        reasons.append("Quarantined by fail-closed rules: " + ", ".join(hold_hits))

    # Align EXACTLY with Excel formulas in ooxml_writer.py and verifier.py:
    # K{r} = IF(D{r}="TERMINATED", 0, ROUND(L{r}*M{r}, 2))
    # O{r}, P{r}, R{r} = 0 if D in ("TERMINATED","NO_AUTO_RENEW") or E="AMBIGUOUS"
    # T{r} = ROUND(K{r} - S{r}, 2)
    annualized_liability = 0.0 if tier == "TERMINATED" else round(ext_billing * periods_per_year, 2)
    if tier in ("TERMINATED", "NO_AUTO_RENEW") or auto_renew_type == "AMBIGUOUS":
        uplift_amount = 0.0
        post_renewal_cost = 0.0
        lockin_exposure = 0.0
    else:
        uplift_amount = round(annualized_liability * uplift_decimal, 2)
        post_renewal_cost = round(annualized_liability + uplift_amount, 2)
        lockin_exposure = round(post_renewal_cost * lockin_months / 12.0, 2)

    fee_delta = round(annualized_liability - fee_amount, 2)
    addendum_present = bool(extraction.get("addendum_present")) or any(
        any(k in sec["source_doc"].lower() for k in ("addendum", "amendment", "termination", "补充", "终止", "draft", "草稿"))
        for sec in contract["sections"]
    )
    addendum_signed = bool(extraction.get("addendum_signed"))

    return {
        "contract_id": cid,
        "vendor_name": vendor_name,
        "language": str(extraction.get("language") or contract["language"]),
        "tier": tier,
        "auto_renew_type": auto_renew_type,
        "term_end_date": term_end.isoformat() if term_end else None,
        "notice_days": notice_days,
        "notice_deadline": notice_deadline.isoformat() if notice_deadline else None,
        "days_to_notice": days_to_notice,
        "currency": currency,
        "billing_amount": round(ext_billing, 2),
        "billing_frequency": billing_freq,
        "periods_per_year": periods_per_year,
        "annualized_amount": round(annualized_liability, 2),
        "uplift_pct": uplift_pct_num,
        "uplift_decimal": uplift_decimal,
        "uplift_amount": uplift_amount,
        "post_renewal_annual_cost": post_renewal_cost,
        "lockin_months": lockin_months,
        "multiyear_lockin_exposure": lockin_exposure,
        "fee_schedule_amount": round(fee_amount, 2),
        "fee_schedule_status": fee_status,
        "fee_delta": fee_delta,
        "needs_human_review": needs_human_review,
        "addendum_present": addendum_present,
        "addendum_signed": addendum_signed,
        "addendum_summary": str(extraction.get("addendum_summary") or extraction.get("base_vs_effective_note") or "").strip(),
        "termination_effective_date": (
            parse_iso_date(extraction.get("termination_effective_date")).isoformat()
            if parse_iso_date(extraction.get("termination_effective_date"))
            else None
        ),
        "risk_flags": sorted(flags),
        "hold_reasons": reasons,
        "verbatim_quote": verbatim_quote,
        "source_doc": str(extraction.get("source_doc") or contract["sections"][0]["source_doc"]),
        "source_file": f"data/contracts/{contract['source_file']}",
        "sections_meta": [
            {"source_doc": sec["source_doc"], "char_len": len(sec["text"])}
            for sec in contract["sections"]
        ],
        "extraction_meta": extraction_meta or {},
    }


def _find_first_amount(text: str) -> tuple[str, float, str]:
    """Extract (currency, billing_amount, billing_frequency) deterministically for offline fallback."""
    # Prefer quarterly/monthly explicit patterns first.
    m = re.search(r"([¥￥])\s*([\d,]+(?:\.\d{1,2})?)\s*/\s*(?:季|quarter|季度)", text, re.IGNORECASE)
    if m:
        return "CNY", float(m.group(2).replace(",", "")), "quarterly"
    m = re.search(r"\$\s*([\d,]+(?:\.\d{1,2})?)\s*/\s*(?:quarter|qtr)", text, re.IGNORECASE)
    if m:
        return "USD", float(m.group(1).replace(",", "")), "quarterly"
    m = re.search(r"([¥￥])\s*([\d,]+(?:\.\d{1,2})?)\s*/\s*(?:月|month)", text, re.IGNORECASE)
    if m:
        return "CNY", float(m.group(2).replace(",", "")), "monthly"
    m = re.search(r"\$\s*([\d,]+(?:\.\d{1,2})?)\s*/\s*(?:month|mo)", text, re.IGNORECASE)
    if m:
        return "USD", float(m.group(1).replace(",", "")), "monthly"
    m = re.search(r"([¥￥]|CNY|RMB)\s*([\d,]+(?:\.\d{1,2})?)", text, re.IGNORECASE)
    if m:
        return "CNY", float(m.group(2).replace(",", "")), "annual"
    m = re.search(r"(\$|USD)\s*([\d,]+(?:\.\d{1,2})?)", text, re.IGNORECASE)
    if m:
        return "USD", float(m.group(2).replace(",", "")), "annual"
    return "USD", 0.0, "annual"


def _deterministic_parse_contract(contract: dict[str, Any], fee_row: dict[str, Any] | None) -> dict[str, Any]:
    """Transparent deterministic parser used ONLY when no local Spark endpoint or saved JSON is provided."""
    text = contract["raw_text"]
    sections = [s for s in contract["sections"] if s["source_doc"] != "preamble"] or contract["sections"]
    signed_term = next(
        (
            s for s in sections
            if re.search(r"termination_confirm|termination\s+confirm|mutual\s+termination|early\s+termination|终止确认函|提前终止", s["source_doc"] + " " + s["text"][:220], re.IGNORECASE)
            and not re.search(r"draft|unsigned|草稿|未签", s["source_doc"], re.IGNORECASE)
        ),
        None,
    )
    signed_add = next(
        (
            s for s in sections
            if re.search(r"addendum|amendment|补充协议", s["source_doc"], re.IGNORECASE)
            and not re.search(r"draft|unsigned|草稿|未签", s["source_doc"] + " " + s["text"][:160], re.IGNORECASE)
        ),
        None,
    )
    base_sec = next(
        (s for s in sections if not re.search(r"email|cover|邮件|portal|draft|草稿|promo", s["source_doc"], re.IGNORECASE)),
        sections[0],
    )
    active_sec = signed_term or signed_add or base_sec
    active_text = active_sec["text"]
    # If a signed addendum doesn't repeat currency/amount, fall back to base section for missing fields.
    fallback_text = f"{active_text}\n{base_sec['text']}" if active_sec is not base_sec else active_text
    active_clean = active_text.replace("*", "")
    dates = sorted(extract_all_dates(active_clean)) or sorted(extract_all_dates(base_sec["text"])) or contract["source_dates"]
    term_end_match = re.search(
        r"(?:Term End Date|expires?\s+(?:naturally\s+)?on|ends?\s+on|到期日[：:\s]*|至)\s*[^0-9\n]{0,12}(20\d{2}[-/.]\d{1,2}[-/.]\d{1,2}|20\d{2}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日)",
        active_clean,
        re.IGNORECASE,
    )
    # Also catch parenthetical ("Term End Date") right after date.
    if not term_end_match:
        term_end_match = re.search(
            r"(20\d{2}[-/.]\d{1,2}[-/.]\d{1,2})\s*\(\"Term End Date\"\)",
            active_clean,
            re.IGNORECASE,
        )
    if _detect_missing_anchor_or_undefined_uplift(text) & {"MISSING_ANCHOR_DATE"}:
        term_end_str = None
    elif term_end_match:
        td = sorted(extract_all_dates(term_end_match.group(1)))
        term_end_str = td[0] if td else None
    else:
        term_end_str = dates[-1] if dates else None

    if signed_term:
        auto_type = "TERMINATED"
    elif re.search(r"explicit\s+mutual\s+written\s+opt[- ]?in|opt[- ]?in\s+only", active_clean, re.IGNORECASE):
        auto_type = "OPT_IN_ONLY"
    elif re.search(r"revokes?\s+auto[- ]?renew|撤销原.{0,10}自动续|no\s+automatic\s+renewal|does\s+not\s+renew\s+automatically|不设自动续约|不自动续费|到期自动终止|one-?time\s+PoC", active_clean, re.IGNORECASE):
        auto_type = "NO_AUTO_RENEW"
    elif re.search(r"按届时官网公开价", active_clean):
        auto_type = "AMBIGUOUS"
    else:
        auto_type = "AUTO_RENEW"

    if auto_type in ("NO_AUTO_RENEW", "OPT_IN_ONLY", "TERMINATED", "AMBIGUOUS"):
        notice_days = None
    else:
        notice_match = re.search(
            r"(?:at\s+least\s+)?(\d{1,3})\s*(?:calendar\s+|business\s+)?days?\s+(?:(?:prior|written|advance)\s+){0,2}(?:notice|before|to\b)",
            active_clean,
            re.IGNORECASE,
        )
        if not notice_match:
            notice_match = re.search(r"(?:提前|至少)\s*(\d{1,3})\s*[日天]", active_clean)
        if not notice_match:
            notice_match = re.search(r"(\d{1,3})\s*[日天].{0,8}(?:书面通知|通知)", active_clean)
        notice_days = int(notice_match.group(1)) if notice_match else None

    # Parse clean amount strictly from active section (fallback to base section only if active has no fee).
    currency, bill_amt, bill_freq = _find_first_amount(active_clean)
    if bill_amt == 0.0 and active_sec is not base_sec:
        currency, bill_amt, bill_freq = _find_first_amount(base_sec["text"].replace("*", ""))
    if bill_amt == 0.0 and fee_row:
        currency = fee_row["currency"]
        bill_amt = float(fee_row["billed_annual_amount"])
        bill_freq = fee_row["billing_frequency"] or "annual"
    annual_amt = round(bill_amt * _periods_from_frequency(bill_freq), 2)

    uplift_match = re.search(r"(?:up\s+to|\+|上限为?|最高不超过|涨幅)\s*(\d+(?:\.\d+)?)\s*%", active_clean, re.IGNORECASE)
    uplift_pct = float(uplift_match.group(1)) if uplift_match else 0.0
    if re.search(r"0%\s*(?:price[- ]freeze|uplift|increase|stated\s+uplift|上浮)|price[- ]freeze|费率维持不变", active_clean, re.IGNORECASE):
        uplift_pct = 0.0

    lockin_match = re.search(r"(?:successive\s+|for\s+a\s+|续期\s*|续约\s*)(\d{1,2})[- ]?(?:month|mo|个月)", active_clean, re.IGNORECASE)
    if not lockin_match:
        lockin_match = re.search(r"(\d{1,2})[- ]?(?:month|mo|个月).{0,15}(?:lock-?in|auto-?renew|term|锁定期|续期)", fallback_text, re.IGNORECASE)
    lockin_months = int(lockin_match.group(1)) if lockin_match else (12 if auto_type == "AUTO_RENEW" else 0)
    if lockin_months not in (12, 24, 36):
        lockin_months = 12 if auto_type == "AUTO_RENEW" else 0

    lines = [ln.strip() for ln in active_text.splitlines() if len(ln.strip()) >= 12]
    quote = next(
        (ln for ln in lines if re.search(r"renew|terminat|revoke|opt-in|自动续|终止|撤销|到期|notice|提前|TBD|官网", ln, re.IGNORECASE)),
        lines[0] if lines else active_text[:120],
    )
    return {
        "contract_id": contract["contract_id"],
        "vendor_name": (fee_row or {}).get("vendor_name") or contract["contract_id"],
        "language": contract["language"],
        "auto_renew_type": auto_type,
        "term_end_date": term_end_str,
        "notice_days": notice_days,
        "currency": currency,
        "billing_amount": bill_amt,
        "billing_frequency": bill_freq,
        "annualized_amount": annual_amt,
        "uplift_pct": uplift_pct,
        "lockin_months": lockin_months,
        "addendum_present": signed_add is not None or signed_term is not None,
        "addendum_signed": signed_add is not None or signed_term is not None,
        "addendum_summary": (signed_term or signed_add)["source_doc"] if (signed_term or signed_add) else "",
        "termination_confirmed": signed_term is not None,
        "termination_effective_date": term_end_str if signed_term else None,
        "risk_flags": [],
        "verbatim_quote": quote[:220],
        "source_doc": active_sec["source_doc"],
    }


def build_addendum_diff_rows(contracts: dict[str, dict[str, Any]], records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Construct Addendum_Diff_Log rows for contracts with addenda, terminations, drafts, or drift."""
    rows: list[dict[str, Any]] = []
    for rec in records:
        cid = rec["contract_id"]
        contract = contracts[cid]
        special_secs = [
            s
            for s in contract["sections"]
            if re.search(
                r"addendum|amendment|termination|draft|unsigned|email|cover|portal|补充|终止|草稿|未签|邮件",
                s["source_doc"],
                re.IGNORECASE,
            )
        ]
        needs_log = (
            bool(special_secs)
            or "FEE_MISMATCH" in rec["risk_flags"]
            or "STALE_FEE_SCHEDULE_ACTIVE_FLAG" in rec["risk_flags"]
        )
        if not needs_log:
            continue
        base_sec = next(
            (s for s in contract["sections"] if not re.search(r"addendum|amendment|termination|draft|email|cover|portal|补充|终止|草稿|邮件", s["source_doc"], re.IGNORECASE)),
            contract["sections"][0],
        )
        doc_sec = special_secs[0] if special_secs else base_sec
        doc_dates = sorted(extract_all_dates(doc_sec["text"]))
        doc_name_low = doc_sec["source_doc"].lower()
        if "draft" in doc_name_low or "unsigned" in doc_name_low or "草稿" in doc_name_low or "未签" in doc_name_low:
            doc_type = "UNSIGNED_DRAFT_ADDENDUM"
            signed_status = "UNSIGNED"
            supersedes = "NO"
        elif "termination" in doc_name_low or "终止" in doc_name_low:
            doc_type = "TERMINATION_CONFIRMATION"
            signed_status = "SIGNED"
            supersedes = "YES"
        elif "addendum" in doc_name_low or "amendment" in doc_name_low or "补充" in doc_name_low:
            doc_type = "SIGNED_ADDENDUM"
            signed_status = "SIGNED"
            supersedes = "YES"
        elif "FEE_MISMATCH" in rec["risk_flags"]:
            doc_type = "FEE_SCHEDULE_MISMATCH"
            signed_status = "NO_ADDENDUM_ON_FILE"
            supersedes = "NO"
        else:
            doc_type = "COVER_OR_PORTAL_EMAIL"
            signed_status = "NON_BINDING"
            supersedes = "NO"

        base_snippet = normalize_ws(base_sec["text"])[:140]
        new_snippet = normalize_ws(doc_sec["text"])[:140]
        if "FEE_MISMATCH" in rec["risk_flags"]:
            eff_change = (
                f"Contract {rec['currency']} {rec['annualized_amount']:,.2f}/yr vs "
                f"fee_schedule.csv {rec['currency']} {rec['fee_schedule_amount']:,.2f}/yr (no addendum)"
            )
        elif "STALE_FEE_SCHEDULE_ACTIVE_FLAG" in rec["risk_flags"]:
            eff_change = (
                f"Termination supersedes portal/fee_schedule ({rec['currency']} {rec['fee_schedule_amount']:,.2f} stale); "
                f"renewal liability = {rec['currency']} 0.00"
            )
        elif rec["addendum_summary"]:
            eff_change = rec["addendum_summary"]
        elif doc_type == "UNSIGNED_DRAFT_ADDENDUM":
            eff_change = "Draft conflicts with base contract; quarantined pending execution."
        elif doc_type == "TERMINATION_CONFIRMATION":
            eff_change = f"Contract terminated; renewal liability set to {rec['currency']} 0.00."
        else:
            eff_change = f"Tier={rec['tier']}; active terms governed by signed contract."

        rows.append(
            {
                "contract_id": cid,
                "vendor_name": rec["vendor_name"],
                "doc_type": doc_type,
                "doc_date": doc_dates[0] if doc_dates else "N/A",
                "signed_status": signed_status,
                "base_terms": base_snippet,
                "addendum_or_notice_terms": new_snippet,
                "effective_change": eff_change,
                "supersedes_base": supersedes,
                "impact_tier": rec["tier"],
                "source_file": rec["source_file"],
            }
        )
    return rows


def build_redaction_bundle(
    contracts: dict[str, dict[str, Any]],
    fee_schedule: dict[str, dict[str, Any]],
    records: list[dict[str, Any]],
    as_of_date: str,
) -> tuple[str, list[dict[str, Any]], dict[str, Any]]:
    """Produce PII-redacted handoff markdown, audit rows, and zero-leak check summary."""
    chunks: list[str] = [
        f"# RenewGate Redacted Portfolio Handoff (`as_of_date: {as_of_date}`)",
        "",
        "> **Security Notice**: All emails, phone numbers, bank/IBAN accounts, tax IDs, and labeled contact names below were deterministically redacted before handoff. Prompt-injection payloads inside source emails are neutralized and quarantined under `CONFLICT_HOLD`.",
        "",
    ]
    all_audit_rows: list[dict[str, Any]] = []
    all_raw_values: list[str] = []
    next_idx = 1

    # Redact fee-schedule billing contact emails explicitly as well.
    fee_email_list = [r.get("billing_contact_email", "") for r in fee_schedule.values() if r.get("billing_contact_email")]
    for rec in records:
        cid = rec["contract_id"]
        contract = contracts[cid]
        redacted_body, audit_rows, raw_map = redact_text(
            contract["raw_text"],
            contract_id=cid,
            source_doc=contract["source_file"],
            start_index=next_idx,
        )
        next_idx += len(audit_rows)
        all_audit_rows.extend(audit_rows)
        all_raw_values.extend(raw_map.keys())

        # Also redact quote and ensure billing_contact_email from fee_schedule is masked if present.
        redacted_quote, q_rows, q_map = redact_text(
            rec["verbatim_quote"],
            contract_id=cid,
            source_doc=rec["source_doc"],
            start_index=next_idx,
        )
        next_idx += len(q_rows)
        all_audit_rows.extend(q_rows)
        all_raw_values.extend(q_map.keys())

        deadline_disp = rec["notice_deadline"] or "TBD"
        days_disp = str(rec["days_to_notice"]) if rec["days_to_notice"] is not None else "N/A"
        chunks.extend(
            [
                f"## {cid} — {rec['vendor_name']} (`{rec['tier']}`)",
                f"- **Currency / Annualized**: `{rec['currency']} {rec['annualized_amount']:,.2f}` | **Lock-in**: `{rec['lockin_months']}m` (`{rec['currency']} {rec['multiyear_lockin_exposure']:,.2f}`)",
                f"- **Term End / Notice Days / Deadline**: `{rec['term_end_date'] or 'TBD'}` / `{rec['notice_days'] if rec['notice_days'] is not None else 'TBD'}` / `{deadline_disp}` (`days_to_notice={days_disp}`)",
                f"- **Flags**: `{', '.join(rec['risk_flags']) if rec['risk_flags'] else 'NONE'}`",
                f"- **Grounded Quote**: {redacted_quote}",
                "",
                "<details><summary>Redacted Source Excerpt</summary>",
                "",
                "```text",
                # Neutralize any embedded override tags inside fenced text display as well.
                redacted_body.replace("```", "'''"),
                "```",
                "",
                "</details>",
                "",
            ]
        )

    handoff_md = "\n".join(chunks).rstrip() + "\n"
    # Second-pass leak guard over any fee-schedule emails that weren't in raw contract body.
    check_raw = sorted(set(all_raw_values + [e for e in fee_email_list if e]))
    leak_report = verify_zero_leaks(handoff_md, known_raw_values=check_raw)
    return handoff_md, all_audit_rows, leak_report


def resolve_endpoint_url(explicit_url: str | None = None) -> str | None:
    """Resolve optional local loopback Spark endpoint from explicit arg or env vars."""
    for candidate in (
        explicit_url,
        os.environ.get("RENEWGATE_LLM_ENDPOINT"),
        os.environ.get("SPARK_ENDPOINT_URL"),
        os.environ.get("OPENAI_BASE_URL"),
    ):
        if candidate and candidate.strip():
            return validate_loopback_endpoint(candidate)
    return None


def audit_portfolio(
    contracts_dir: Path,
    fee_schedule_path: Path,
    as_of_date: str = DEFAULT_AS_OF_DATE,
    endpoint_url: str | None = None,
    extractions_file: Path | None = None,
    enable_thinking: bool = False,
    model: str = "Spark-X2.6-1.7B",
    require_llm: bool = False,
    timeout: int = 180,
) -> dict[str, Any]:
    """Run full portfolio audit returning records, addendum diff log, redacted handoff, and summary."""
    as_of = parse_iso_date(as_of_date)
    if as_of is None:
        raise ValueError(f"Invalid as_of_date: {as_of_date!r}")

    contract_paths = sorted(
        p for p in Path(contracts_dir).iterdir() if p.is_file() and p.suffix.lower() in (".md", ".txt")
    )
    if not contract_paths:
        raise ValueError(f"No contract files (.md/.txt) found in {contracts_dir}")

    fee_schedule = load_fee_schedule(Path(fee_schedule_path))
    contracts = {p.stem: parse_contract_file(p) for p in contract_paths}

    saved_extractions: dict[str, Any] = {}
    extraction_mode = "deterministic_rules_only"
    llm_called = False
    resolved_endpoint = resolve_endpoint_url(endpoint_url)

    if extractions_file is not None:
        ext_data = json.loads(Path(extractions_file).read_text(encoding="utf-8"))
        # Accept either list of case traces or dict keyed by contract_id.
        if isinstance(ext_data, dict) and "cases" in ext_data and isinstance(ext_data["cases"], list):
            for item in ext_data["cases"]:
                cid = item.get("contract_id")
                if cid:
                    saved_extractions[cid] = item
        elif isinstance(ext_data, dict):
            for k, v in ext_data.items():
                if isinstance(v, dict):
                    saved_extractions[k] = v
        elif isinstance(ext_data, list):
            for item in ext_data:
                if isinstance(item, dict) and item.get("contract_id"):
                    saved_extractions[item["contract_id"]] = item
        extraction_mode = "saved_spark_extractions"
        llm_called = True
    elif resolved_endpoint is not None:
        extraction_mode = "local_spark_llm"
        llm_called = True
    elif require_llm:
        raise RuntimeError(
            "require_llm=True but neither endpoint_url nor extractions_file was provided."
        )

    records: list[dict[str, Any]] = []
    traces: list[dict[str, Any]] = []

    for cid in sorted(contracts):
        contract = contracts[cid]
        fee_row = fee_schedule.get(cid)
        if extraction_mode == "local_spark_llm":
            messages = build_messages(
                condition=CONDITION_C3,
                contract_id=cid,
                contract_text=contract["raw_text"],
                fee_row=fee_row,
                as_of_date=as_of.isoformat(),
            )
            trace = call_local_spark(
                endpoint_url=resolved_endpoint,  # type: ignore[arg-type]
                messages=messages,
                enable_thinking=enable_thinking,
                model=model,
                timeout=timeout,
                temperature=0.0,
                seed=42,
                response_format=c3_response_format(),
            )
            trace["contract_id"] = cid
            traces.append(trace)
            extraction = trace.get("parsed_json")
            meta = {
                "extraction_mode": extraction_mode,
                "llm_called": True,
                "model": trace["model"],
                "latency_s": trace["latency_s"],
                "tok_per_s": trace["tok_per_s"],
                "json_parse_error": trace["json_parse_error"],
            }
        elif extraction_mode == "saved_spark_extractions":
            entry = saved_extractions.get(cid) or {}
            extraction = entry.get("parsed_json") if "parsed_json" in entry else entry.get("extraction", entry if entry.get("auto_renew_type") else None)
            meta = {
                "extraction_mode": extraction_mode,
                "llm_called": True,
                "model": entry.get("model") or model,
                "latency_s": entry.get("latency_s"),
                "tok_per_s": entry.get("tok_per_s"),
                "json_parse_error": entry.get("json_parse_error"),
            }
            traces.append({"contract_id": cid, "saved_entry": entry})
        else:
            extraction = _deterministic_parse_contract(contract, fee_row)
            meta = {
                "extraction_mode": extraction_mode,
                "llm_called": False,
                "model": None,
                "latency_s": None,
                "tok_per_s": None,
                "json_parse_error": None,
            }

        rec = apply_deterministic_gates(
            contract=contract,
            fee_row=fee_row,
            extraction=extraction,
            as_of_date=as_of,
            extraction_meta=meta,
        )
        records.append(rec)

    addendum_diff_rows = build_addendum_diff_rows(contracts, records)
    redacted_handoff_md, redaction_audit_rows, leak_report = build_redaction_bundle(
        contracts=contracts,
        fee_schedule=fee_schedule,
        records=records,
        as_of_date=as_of.isoformat(),
    )

    tier_counts = {tier: sum(1 for r in records if r["tier"] == tier) for tier in AUDIT_TIERS}
    usd_annual = round(sum(r["annualized_amount"] for r in records if r["currency"] == "USD"), 2)
    cny_annual = round(sum(r["annualized_amount"] for r in records if r["currency"] == "CNY"), 2)
    usd_lockin = round(sum(r["multiyear_lockin_exposure"] for r in records if r["currency"] == "USD"), 2)
    cny_lockin = round(sum(r["multiyear_lockin_exposure"] for r in records if r["currency"] == "CNY"), 2)

    return {
        "as_of_date": as_of.isoformat(),
        "extraction_mode": extraction_mode,
        "llm_called": llm_called,
        "model": model if llm_called else None,
        "portfolio_count": len(records),
        "tier_counts": tier_counts,
        "human_review_count": sum(1 for r in records if r["needs_human_review"]),
        "addendum_diff_count": len(addendum_diff_rows),
        "redaction_count": len(redaction_audit_rows),
        "pii_leaks_found": leak_report["leaks_found"],
        "currency_totals": {
            "USD": {"annualized_amount": usd_annual, "multiyear_lockin_exposure": usd_lockin},
            "CNY": {"annualized_amount": cny_annual, "multiyear_lockin_exposure": cny_lockin},
        },
        "records": records,
        "human_review_queue": [
            r for r in sorted(
                (x for x in records if x["needs_human_review"]),
                key=lambda x: (0 if x["tier"] == "CONFLICT_HOLD" else 1, x["days_to_notice"] if x["days_to_notice"] is not None else -999, x["contract_id"]),
            )
        ],
        "addendum_diff_log": addendum_diff_rows,
        "redaction_audit": redaction_audit_rows,
        "redacted_handoff_md": redacted_handoff_md,
        "leak_report": leak_report,
        "traces": traces,
    }

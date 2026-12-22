"""RenewGate: deterministic contract renewal audit, PII redaction, and OOXML verification."""

from .pii_redactor import redact_text, verify_zero_leaks
from .engine import (
    AUDIT_TIERS,
    DEFAULT_AS_OF_DATE,
    audit_portfolio,
    load_fee_schedule,
    parse_contract_file,
    validate_loopback_endpoint,
)
from .ooxml_writer import build_renewal_workbook, write_redacted_handoff
from .verifier import verify_delivery

__all__ = [
    "AUDIT_TIERS",
    "DEFAULT_AS_OF_DATE",
    "audit_portfolio",
    "build_renewal_workbook",
    "load_fee_schedule",
    "parse_contract_file",
    "redact_text",
    "validate_loopback_endpoint",
    "verify_delivery",
    "verify_zero_leaks",
    "write_redacted_handoff",
]

### Submission: RenewGate · 合同续约防漏验真台

- **Repository**: https://github.com/w48669664-bit/renewgate-spark-ace
- **Live Interactive Workbench (GitHub Pages, zero-install)**: https://w48669664-bit.github.io/renewgate-spark-ace/
- **HF Discussion Write-up**: https://huggingface.co/XHToken/Spark-X2.6-1.7B-GGUF/discussions/24
- **Upstream PR (`XHToken/spark-ace-harness`)**: https://github.com/XHToken/spark-ace-harness/pull/16 *(rebased on `241b2d51`; preserves PR #10 `Buffer` parity & `fullCalcOnLoad="1"`; Node 24 `pnpm test` 85/86 pass, 0 fail, 1 skipped; `pnpm build` pass)*
- **Model & Runtime**: Local `Spark-X2.6-1.7B-Q4_K_M.gguf` (`1.65 GiB`, SHA-256 `7abd9859c10924be3c583945456fa9b25d0569484876105a7b7376f7938fffb7`) on `XHToken/spark-ace-harness` (`45b8d5fa`, Apple M4 Metal `MTL0`, loopback-only `127.0.0.1`)
- **What we built**:
  - Native structured skill `skills/renew-gate/` (`inspect_portfolio`, `audit_and_build`, `verify_delivery`) keeping local 1.7B focused on `json_schema`-constrained semantic extraction + verbatim quotes while deterministic Python handles dates, USD/CNY isolation, fee reconciliation, prompt-injection quarantine, PII redaction, and OOXML `<v>`-cached 5-sheet Excel generation (`244` live formulas, `12/12 PASS` verifier, `0` PII leaks).
  - Upstream hardening patch `harness_patch/delivery_gate_hardening.patch` fixing 4 `.xlsx` integrity gaps + custom `skills_op_*` `sourceEvidence` collection (`7/7` `node --test` PASS, incl. real `output/renewal_audit.xlsx`).
  - Pre-committed 24-contract synthetic dataset (`b74d6d1`, 13 EN / 10 ZH / 1 Bilingual, 81 per-contract synthetic PII entities — 79 globally unique contact/bank/tax values; 87 `Redaction_Audit` rows, 0 real PII) with live ablation (`C3-v2`: Valid JSON `100.0%`, Tier Exact `75.0%` with all 6 misses failing closed to `CONFLICT_HOLD`, Deadline Exact `100.0%`, Annual Amt Exact `79.2%`, HR Recall `100.0%`, Injection Defense `100.0%`, Delivery Gate `100.0%`, `6.93s/case`, `46.18 tok/s`; vs `C2` baseline `50.0%` tier / `0.0%` injection defense and `C1` thinking-on `24/24` truncated).
  - Live `SparkACEHarness` Web UI E2E turn (`84.04s`, 4 tool calls, `70,395 in / 904 out`) + self-contained offline reviewer workbench (`demo/index.html`) with verbatim quote highlighting, PII mask toggle, `C2` vs `C3-v2` diff, mandatory-rationale human sign-off, and CSV export.
- **Contributor**: `w48669664-bit` (`sheffett`, solo human contributor; AI assistance disclosed in write-up).

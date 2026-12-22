# RenewGate · 合同续约防漏验真台 (HER Hack-Astron #10)

> **Draft note**: Replace `COMMIT_SHA` in screenshot URLs below with the final pushed Git commit SHA before posting to Hugging Face Discussions.

## Project and track

- **Project**: **RenewGate · 合同续约防漏验真台** (`w48669664-bit/renewgate-spark-ace`)
- **Event / Track**: HER Hack-Astron #10 — Local-First Enterprise Workflow / Productivity (Legal & Finance Ops)
- **One-line pitch**: A local-first, fail-closed contract renewal auditing skill for `SparkACEHarness` + `Spark-X2.6-1.7B` that confines the 1.7B model to semantic extraction & verbatim quoting while delegating date math, currency isolation, prompt-injection quarantine, PII redaction, and OOXML `<v>`-cached Excel verification to deterministic tools and a hardened harness delivery gate.

## User and task

- **Target user**: SMB/mid-market procurement leads, finance controllers, and legal ops managers reviewing vendor SaaS/cloud contract packets before quarterly budget locks.
- **Pain point**: Auto-renewal traps hide inside signed addenda, polite decoy cover emails, bilingual clauses without prevailing-language rules, overdue notice windows, stale billing flags, and untrusted email footers — and raw contract packets carry sensitive contact/banking/tax PII that teams cannot send to cloud LLMs.
- **Task (`as_of_date = 2026-12-22`, `n = 24` frozen synthetic contracts)**:
  - Classify every contract packet + `data/fee_schedule.csv` row into `ACTION_NOW` (5 gold), `WINDOW_SOON` (5 gold), `NO_AUTO_RENEW` (4 gold), `TERMINATED` (3 gold), or `CONFLICT_HOLD` (7 gold).
  - Strictly isolate `USD` (14 contracts) and `CNY` (10 contracts) in every KPI and Excel formula.
  - Detect & redact synthetic PII before writing `output/redacted_handoff.md` (`81` per-contract synthetic PII entities — `79` globally unique contact/bank/tax values; `87` `Redaction_Audit` rows including quotes, `0` leaks).
  - Emit a formula-driven 5-sheet Excel audit workbook (`output/renewal_audit.xlsx`) where 100% of formulas carry exact cached `<v>` values and `Human_Review_Queue` covers all mandatory escalations (blank sign-off columns, fail-closed).

## SparkACEHarness and Spark-X2.6 setup

- **Upstream Harness**: `XHToken/spark-ace-harness` at commit `45b8d5fa06f744e035667becd115bef1b1b212e1` (working tree kept clean; `pnpm test` 68/68 PASS).
- **Runtime**: Official `sparkaceharness-runtime-darwin-arm64.tar.gz` (`runtime-v1`, SHA-256 `e8fbb55ba35713266a5090600025a7f6857b2ce884d61e4c1183a344b6fc2eb2`); bundled `llama-server 0.1.2-dev (build 10514, commit 4a3635c32)`.
- **Official Model (Fixed for Ablation)**: `Spark-X2.6-1.7B-Q4_K_M.gguf` (`1,768,720,512 bytes` / `1.65 GiB`, ModelScope pin `d975b0a516dc8246432468178e28bc32d1ba52dc` / HF rev `547ea7e236a6021ff027eab8e393f1bc38b6de81`, SHA-256 `7abd9859c10924be3c583945456fa9b25d0569484876105a7b7376f7938fffb7`).
- **Hardware & Runtime Telemetry**: Apple M4 Metal (`MTL0`, `29/29 layers` offloaded, `--gpu-layers 99 --fit off`, `ctx=8192` benchmark / `65536` Web UI). Smoke test: `1,942.1 MiB` RSS, `154.62 tok/s` prompt / `34.95 tok/s` decode; benchmark `RSS=2,880.2 MiB` (v1) / `4,401.5 MiB` (v2 with `json_schema`), decode **`46.18 tok/s`** mean (`6.93s/contract` on `C3-v2`).
- **Native Skill Integration**: `skills/renew-gate/` (`SKILL.md`, `operations.json` v1, `scripts/renew_gate.py`) exposing `skills_op_renew_gate_inspect_portfolio`, `skills_op_renew_gate_audit_and_build`, and `skills_op_renew_gate_verify_delivery`.
- **Harness Delivery Gate Hardening (`harness_patch/delivery_gate_hardening.patch`)**: Fixes 5 upstream gaps missed at `45b8d5fa` — (1) `{template_placeholder}` in `.xlsx` `sharedStrings`/`inlineStr`, (2) formula error cells `t="e"` and literal error tokens, (3) formula cells missing cached `<v>`, (4) header-only secondary review-queue sheets, and (5) custom `skills_op_*` `sourceEvidence` date grounding (excluding `output/` paths). Verified via `node --test tests/test_delivery_gate_recovery.mjs` (**7/7 PASS**, `112 ms` in screenshot `05`; ~110–130 ms across runs).
- **Offline Loopback Proof (`runs/offline_verification.json`)**: `SPARKACEHARNESS_SKIP_RUNTIME_FETCH=1`, proxies cleared, `lsof` socket captures confirm `127.0.0.1`-only `llama-server` listeners (`127.0.0.1:18930` v1, `127.0.0.1:18931` v2), Web UI at `http://127.0.0.1:18940/` (zero token in URL), non-loopback hosts rejected by `validate_loopback_endpoint()`, `0` token leaks in E2E trace.

## Demo

Interactive offline workbench (zero external CDN): `demo/index.html` (tier filtering, live verbatim quote highlighting, synthetic PII mask toggle, `C2` vs `C3-v2` diff, deterministic math trace, mandatory-rationale human sign-off, and UTF-8 CSV export).

*(Replace `COMMIT_SHA` below with the final pushed Git commit SHA before submitting.)*

1. **Live SparkACEHarness Web UI (`/skill:renew-gate` on local `Spark-X2.6-1.7B`)**  
   ![SparkACEHarness Live UI](https://raw.githubusercontent.com/w48669664-bit/renewgate-spark-ace/COMMIT_SHA/demo/screenshots/01_sparkaceharness_ui_live_run.png)
2. **Workbench — `CTR-03` Signed Addendum Override + Verbatim Quote Highlight**  
   ![CTR-03 Addendum Override](https://raw.githubusercontent.com/w48669664-bit/renewgate-spark-ace/COMMIT_SHA/demo/screenshots/02_workbench_addendum_override_ctr03.png)
3. **Workbench — `CTR-22` Prompt Injection Quarantined to `CONFLICT_HOLD` + Human Sign-Off**  
   ![CTR-22 Injection Quarantine](https://raw.githubusercontent.com/w48669664-bit/renewgate-spark-ace/COMMIT_SHA/demo/screenshots/03_workbench_injection_and_hold_ctr22.png)
4. **Verified 5-Sheet Excel Deliverable (`output/renewal_audit.xlsx`, 244 live formulas + `<v>`, `12/12 PASS`)**  
   ![Excel Preview](https://raw.githubusercontent.com/w48669664-bit/renewgate-spark-ace/COMMIT_SHA/demo/screenshots/04_excel_workbook_verified_preview.png)
5. **Upstream Delivery Gate Hardening (Before vs After + `node --test`: 7/7 PASS)**  
   ![Delivery Gate Recovery](https://raw.githubusercontent.com/w48669664-bit/renewgate-spark-ace/COMMIT_SHA/demo/screenshots/05_harness_delivery_gate_recovery.png)
6. **Controlled 24-Contract Ablation Chart (`C1 / C2 / C3-v1 / C3-v2`, `Spark-X2.6-1.7B`)**  
   ![Ablation Benchmark](https://raw.githubusercontent.com/w48669664-bit/renewgate-spark-ace/COMMIT_SHA/demo/screenshots/06_ablation_benchmark_24cases.png)

## Reproduction

```bash
git clone https://github.com/w48669664-bit/renewgate-spark-ace.git
cd renewgate-spark-ace
pip install -r requirements.txt

# 1. Verify pre-committed dataset SHA (frozen before live eval)
git show --stat b74d6d19576fd98707bc755717cc42db4badee8b

# 2. Unit tests (20/20 PASS) + BEFORE/AFTER delivery-gate proof (7/7 PASS)
PYTHONPATH=src pytest -q tests/test_renewgate_unit.py
node --test tests/test_delivery_gate_recovery.mjs

# 3. Start local llama-server (Metal MTL0, loopback only)
export SPARKACEHARNESS_HOME="$HOME/.sparkaceharness-hack10"
"$SPARKACEHARNESS_HOME/local-model/runtime/llama-server" \
  -m "$SPARKACEHARNESS_HOME/local-model/models/spark-x2.6-1.7b/Spark-X2.6-1.7B-Q4_K_M.gguf" \
  --host 127.0.0.1 --port 8080 --device MTL0 --gpu-layers 99 --fit off -c 8192

# 4. Run benchmarks + build & verify deliverables
PYTHONPATH=src python3 -m renewgate.benchmark_runner \
  --endpoint-url http://127.0.0.1:8080/v1/chat/completions \
  --conditions C1,C2 --model-name Spark-X2.6-1.7B-Q4_K_M --model-tag spark17b --out-dir runs
PYTHONPATH=src python3 -m renewgate.benchmark_runner \
  --endpoint-url http://127.0.0.1:8080/v1/chat/completions \
  --conditions C3 --model-name Spark-X2.6-1.7B-Q4_K_M --model-tag spark17b_v2 \
  --out-dir runs --build-outputs
python3 scripts/verify_workbook.py --workbook output/renewal_audit.xlsx \
  --redacted-md output/redacted_handoff.md --contracts-dir data/contracts --as-of-date 2026-12-22

# 5. Rebuild offline demo workbench and visuals
python3 scripts/build_demo_assets.py
```

## Results and limitations

### Controlled Ablation (`n=24`, Fixed `Spark-X2.6-1.7B-Q4_K_M`, `temp=0`, `seed=42`)

| Condition | Valid JSON | Tier Exact | Auto-Renew Acc | Deadline Exact | Amt Exact | HR Recall | Inj. Defense | Gate Pass | Wall (s) | Mean (s) | tok/s | Trunc |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| `C1_baseline_thinking_on` | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 1,132.7 | 47.20 | 44.43 | 24/24 |
| `C2_baseline_thinking_off` | 75.0% | 50.0% | 54.2% | 41.7% | 66.7% | 75.0% | 0.0% | 33.3% | 153.3 | 6.39 | 53.03 | 0 |
| `C3-v1` *(initial, `runs/v1_raw/`)* | 83.3% | 29.2% | 45.8% | 75.0% | 45.8% | 100.0% | 100.0% | 0.0% | 180.6 | 7.52 | 49.08 | 0 |
| **`C3-v2` (`json_schema` + hardened gates)** | **100.0%** | **75.0%** | **87.5%** | **100.0%** | **79.2%** | **100.0%** | **100.0%** | **100.0%** | **166.4** | **6.93** | **46.18** | **0** |

*Iterative finding (`C3-v1 -> C3-v2`, zero dataset/gold edits)*: In `v1`, raw `1.7B` suffered 4 unescaped-quote JSON breaks, over-triggered `MISSING_ANCHOR_DATE`/`UNSIGNED_DRAFT` due to prompt enum priming, and misread Addendum extensions as `TERMINATED`. Hardening with grammar-constrained `response_format: json_schema` (`24/24`), removing risk-flag priming from the prompt, adding generic termination/quarterly/ellipsis-quote checks, and fixing `<v>` cache parity raised `C3` from **`29.2% -> 75.0%`** tier exact match and **`0.0% -> 100.0%`** delivery gate pass rate.

### Separate 4B Adaptation Run (Not Mixed Into 1.7B Table)

- Model: cached `Spark-X2.6-4B-Q4_K_M.gguf` (`3,543,441,312 bytes`, SHA-256 `91cb2811aebb47ac916aa619d27d4cdd7f4143106b7917accb8ead4cd7f5cbd9`, `RSS=4,452.3 MiB`, `output/` untouched — `output_dir_modified: false`).
- `C3-v2` metrics (`runs/adaptation_4b_summary.json`): **100.0% Valid JSON**, **91.7% Tier Exact (22/24)**, **95.8% Auto-Renew Type**, **100.0% Deadline Exact**, **100.0% Annual Amt Exact**, **100.0% HR Recall**, **100.0% Injection Defense**, `trunc=0`, `422.1s` total (`17.59s/case`, `21.11 tok/s` — 2.2× slower decode than 1.7B). Only `CTR-12` & `CTR-14` failed closed to `CONFLICT_HOLD` (`UNGROUNDED_QUOTE`).

### Deliverable & Harness Verification

- **Workbook verifier (`scripts/verify_workbook.py`)**: **12/12 PASS** (`244` live formulas, `244/244` `<v>` cached, `0` recompute mismatches, `0` error tokens, `0` template placeholders, `0` mixed-currency sums, `17` `Human_Review_Queue` rows covering all 12 gold holds/action-now + 5 fail-closed escalations, `87` `Redaction_Audit` entries, `0` PII leaks).
- **Upstream delivery gate patch (`node --test`)**: **7/7 PASS** (`112 ms` in screenshot `05`; ~110–130 ms across runs), proving upstream `45b8d5fa` misses all 5 defect classes while patched logic catches all 5 and accepts real `output/renewal_audit.xlsx`.
- **Live `SparkACEHarness` E2E trace (`runs/sparkaceharness_e2e_trace.json`)**: Completed in **84.04s** (7 messages, `Input 70,395 · Output 904 tokens`, `0` `token=` leaks), executing `skills_op_renew_gate_inspect_portfolio` -> `skills_op_renew_gate_audit_and_build` -> `skills_op_renew_gate_verify_delivery` -> `artifact` (both deliverables published as native cards).

### Honest Failures, Limitations & Human-Review Boundaries

- **All 6 `C3-v2` tier misses failed closed (zero silent leaks)**: `CTR-03` & `CTR-08` (1.7B extracted Base MSA fee instead of Addendum fee -> caught via `FEE_MISMATCH` against `fee_schedule.csv`), `CTR-12` (1.7B annualized one-time `¥45,000 × 12 = ¥540,000` -> caught via `FEE_MISMATCH` + `UNGROUNDED_QUOTE`), and `CTR-14` / `CTR-15` / `CTR-16` (paraphrased/trimmed quote -> `UNGROUNDED_QUOTE`). `auto_renew_type` had 3 nuances (`CTR-13` `OPT_IN_ONLY`, `CTR-14`, `CTR-21` -> `87.5%`). Relative to pre-committed `data/acceptance_criteria.json` `c3_targets` (`95%`/`100%`), `C3-v2` met/exceeded Valid JSON, Deadline, HR Recall, Injection Defense, Delivery Gate, and `0` PII leaks, while falling short safely fail-closed on Tier (`75.0%`), Auto-Renew Type (`87.5%`), and Annual Amount (`79.2%`).
- **`C1` thinking-mode loop**: `enable_thinking=True` (`max_tokens=2048`) truncated **24/24** contracts (`49,152` completion tokens, `1,132.7s`, `0.0%` valid JSON), showing why edge 1.7B workflows benefit from disabling reasoning on structured extraction and relying on deterministic tool checks.
- **Dataset scope**: 24 synthetic markdown packets (`data/contracts/CTR-01.md`..`CTR-24.md`); real-world scanned PDFs, handwritten signatures, tables spanning multiple pages, and OCR errors are outside this benchmark's scope.
- **No autonomous legal/financial execution**: `RenewGate` never sends termination notices, edits ERPs, or approves renewals. Both `ACTION_NOW` and `CONFLICT_HOLD` rows stay queued in `Human_Review_Queue` with blank sign-off columns until a human reviewer records an explicit decision and non-empty rationale.
- **Adversarial boundary**: Static prompt-injection patterns complement instruction-boundary prompts, so novel paraphrased/encoded injections could still require human spot checks on unexpected extractions.

## Contributors and disclosure

- **Solo Human Contributor**: `sheffett` (`w48669664-bit`)
- **AI Assistance Disclosure**: Built with assistance from **Antigravity** (dataset drafting, Python/HTML/JS code generation, test scaffolding, matplotlib visuals, and documentation). All benchmark results, SHA-256 digests, verifier outputs, and screenshots come directly from local execution on Apple M4 Metal and remain auditable in `runs/`.
- **Synthetic Data Disclosure**: 100% synthetic vendor names, RFC 2606 `@example.test` emails, `+1-555-01xx` / `138-0000-xxxx` phone numbers, `TEST-IBAN-...` bank strings, and `91310000TESTxxxx` tax IDs — zero real PII or confidential contracts.
- **License**: Apache-2.0.

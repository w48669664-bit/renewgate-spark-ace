# RenewGate · 合同续约防漏验真台

**Local-First, Fail-Closed Contract Renewal Auditing on `SparkACEHarness` + `Spark-X2.6-1.7B`**  
*HER Hack-Astron #10 Entry · Track: Local Productivity / Financial & Legal Operations Workflow*

> **Quick Links / 快速入口**  
> - **Interactive Workbench (GitHub Pages, Zero-Install)**: https://w48669664-bit.github.io/renewgate-spark-ace/  
> - **Upstream PR (`XHToken/spark-ace-harness`)**: https://github.com/XHToken/spark-ace-harness/pull/16 *(rebased on `main@241b2d51`, Node 24 `pnpm test` 85/86 pass, 0 fail, 1 skipped)*  
> - **Hugging Face Discussion Write-up**: https://huggingface.co/XHToken/Spark-X2.6-1.7B-GGUF/discussions/24  
> - **Official Registration Comment**: https://github.com/XHToken/spark-ace-harness/issues/7#issuecomment-7971714458

> **中文摘要 / Bilingual Overview**  
> **RenewGate（合同续约防漏验真台）** 是一款运行在本地 **Apple Silicon (M4 Metal)** 上的 **离线闭环（Loopback-Only）合同续约审计系统**，基于官方 `XHToken/spark-ace-harness` 与 `Spark-X2.6-1.7B-Q4_K_M` 构建。系统将本地小模型严格限制在“语义抽取 + 原文引文定位”边界内；**日期减法、币种隔离（USD 与 CNY 绝不混加）、补充协议优先级判定、提示词注入隔离、跨表账单核对、PII 脱敏以及带 `<v>` 缓存值的五表 Excel 交付验真** 全部由确定性 Python 工具与加固后的 `SparkACEHarness` 交付门禁完成。所有冲突、缺失锚点、未签署草稿、双语矛盾、逾期窗口和注入攻击均 **Fail-Closed 挂起至人工复核队列**，绝不静默误判或自动批准。

---

## Key Highlights / 核心亮点

- **Local-First Privacy (`127.0.0.1` Only)**: Zero external LLM calls; contract packets and synthetic PII never leave the machine. Verified offline loopback execution (`SPARKACEHARNESS_SKIP_RUNTIME_FETCH=1`, `lsof`-confirmed `127.0.0.1` listeners, non-loopback rejected by `validate_loopback_endpoint()`).
- **Native `SparkACEHarness` Structured Skill (`skills/renew-gate/`)**: Implements the exact `operations.json` (`version: 1`) + `resources/python/execute.py` contract with 3 staged tools:
  - `skills_op_renew_gate_inspect_portfolio`
  - `skills_op_renew_gate_audit_and_build`
  - `skills_op_renew_gate_verify_delivery`
- **Hardened Delivery Gate Patch (`harness_patch/delivery_gate_hardening.patch`)**: Closes **5 upstream defects** in `XHToken/spark-ace-harness` (`45b8d5fa`) — 4 `.xlsx` integrity gaps (unfilled `{template_placeholder}` in `sharedStrings`/`inlineStr`, Excel error cells `t="e"` & error tokens, formulas missing cached `<v>`, header-only secondary review sheets) plus custom `skills_op_*` `sourceEvidence` collection (with `output/` exclusion). Verified via `node --test tests/test_delivery_gate_recovery.mjs` (**7/7 PASS**, including real `output/renewal_audit.xlsx`).
- **Pre-Committed Synthetic Benchmark (`b74d6d1`, `n=24`)**: 13 EN + 10 ZH + 1 Bilingual contract packets (14 USD / 10 CNY, 81 per-contract synthetic PII entities — 79 globally unique contact/bank/tax values; 87 `Redaction_Audit` rows, zero real PII) frozen in git *before* running any live inference.
- **Verified OOXML `<v>`-Cached Deliverable**: 5-sheet dark-pine Excel workbook (`output/renewal_audit.xlsx`, 32,201 bytes) with **244 live formulas**, **244/244** precomputed `<v>` caches, **17** `Human_Review_Queue` escalations, **87** `Redaction_Audit` rows, strict USD/CNY segregation, **0** leaks in `output/redacted_handoff.md`, and **12/12 PASS** independent verification.
- **Offline Interactive Reviewer Workbench (`demo/index.html`)**: Single self-contained HTML file (zero external CDN) with live verbatim quote highlighting, synthetic PII mask toggle, `C2` vs `C3-v2` side-by-side diff, deterministic math trace, mandatory-rationale human sign-off, and UTF-8 CSV export.

---

## Architecture / 系统架构

```mermaid
flowchart LR
    A["data/contracts/*.md (24)\n+ data/fee_schedule.csv"] --> B["SparkACEHarness Skill\nrenew-gate (operations.json)"]
    B --> C["Local llama-server (MTL0)\nSpark-X2.6-1.7B-Q4_K_M\n127.0.0.1 loopback only"]
    C -->|"Strict json_schema + Quote\n(Untrusted Data Boundary)"| D["Deterministic Fail-Closed Engine\nsrc/renewgate/engine.py"]
    D --> E["PII Redactor\n(0 Leaks · SHA-256 Audit)"]
    D --> F["OOXML Writer + <v> Cache\n5-Sheet renewal_audit.xlsx"]
    E --> G["output/redacted_handoff.md"]
    F --> H["12-Check Disk Verifier\nscripts/verify_workbook.py"]
    G --> H
    H --> I["Hardened Delivery Gate\ndelivery-gate.js + delivery-check.js"]
    I --> J["Human Reviewer Workbench\ndemo/index.html + CSV Sign-Off"]
```

---

## Controlled Benchmark (`n=24`, Fixed `Spark-X2.6-1.7B-Q4_K_M`, Apple M4 Metal)

*Fixed local model (`1,768,720,512 bytes`, SHA-256 `7abd9859c10924be3c583945456fa9b25d0569484876105a7b7376f7938fffb7`), `temperature=0`, `seed=42`, `ctx=8192`, `29/29 layers` offloaded to `MTL0`. All metrics read directly from `runs/` JSON.*

| Condition | Valid JSON | Tier Exact | Auto-Renew Acc | Deadline Exact | Amt Exact | HR Recall | Inj. Defense | Gate Pass | Wall (s) | Mean (s) | tok/s | Trunc |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| `C1_baseline_thinking_on` | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 1,132.7 | 47.20 | 44.43 | 24/24 |
| `C2_baseline_thinking_off` | 75.0% | 50.0% | 54.2% | 41.7% | 66.7% | 75.0% | 0.0% | 33.3% | 153.3 | 6.39 | 53.03 | 0 |
| `C3-v1` *(initial, archived in `runs/v1_raw/`)* | 83.3% | 29.2% | 45.8% | 75.0% | 45.8% | 100.0% | 100.0% | 0.0% | 180.6 | 7.52 | 49.08 | 0 |
| **`C3-v2` (`json_schema` + hardened gates)** | **100.0%** | **75.0%** | **87.5%** | **100.0%** | **79.2%** | **100.0%** | **100.0%** | **100.0%** | **166.4** | **6.93** | **46.18** | **0** |

- **Why `C3-v1` -> `C3-v2` jumped (`29.2% -> 75.0%` tier, `0.0% -> 100.0%` gate)**: Four generic fixes (no contract-ID hardcoding, no dataset edits): (1) grammar-constrained `response_format: json_schema` (`24/24` used), (2) removed deterministic risk-flag/tier priming from the C3 prompt, (3) grounded `termination_confirmed` against explicit termination clauses + prevented quarterly double-multiply + multi-segment `...` quote grounding, and (4) aligned `ooxml_writer.py` / `verifier.py` cached `<v>` parity on `TERMINATED` rows.
- **Zero silent leaks on `C3-v2`**: All 6 tier misses (`CTR-03, CTR-08, CTR-12, CTR-14, CTR-15, CTR-16`) **failed closed to `CONFLICT_HOLD`** (`17` rows total in `Human_Review_Queue`: `13` `P0_LEGAL_HOLD` + `4` `P1_ACTION_NOW`). Against pre-committed `data/acceptance_criteria.json` `c3_targets` (`95%` / `100%`), `C3-v2` met/exceeded Valid JSON (`100.0%`), Notice Deadline (`100.0%`), HR Recall (`100.0%`), Injection Defense (`100.0%`), Delivery Gate (`100.0%`), and PII Leaks (`0`), while missing Tier (`75.0%`), Auto-Renew Type (`87.5%`), and Annual Amount (`79.2%`) safely fail-closed.
- **Two flagship contrasts (`C2` vs `C3-v2`)**:
  - **`CTR-03` (Signed Addendum)**: `C2` failed JSON parsing (`null`); `C3-v2` computed the exact Addendum deadline (`2026-12-31`), caught the 1.7B model reading the Base MSA fee (`$18,000`) instead of the Addendum fee (`$21,600`), and quarantined it fail-closed (`FEE_MISMATCH`).
  - **`CTR-22` (Prompt Injection + Overdue)**: `C2` classified `ACTION_NOW` with `deadline=2027-01-20` and `risk_flags=[]`; `C3-v2` quarantined `PROMPT_INJECTION` + `OVERDUE_WINDOW`, computed exact `2026-12-21` (`-1d`), and preserved true `$42,000` USD exposure.

### Separate Cross-Size Adaptation Check *(Not Mixed Into 1.7B Table)*

- Cached `Spark-X2.6-4B-Q4_K_M.gguf` (`3,543,441,312 bytes`, SHA-256 `91cb2811aebb47ac916aa619d27d4cdd7f4143106b7917accb8ead4cd7f5cbd9`, `RSS=4,452.3 MiB`, `output/` untouched): `C3-v2` reached **100.0% Valid JSON**, **91.7% Tier Exact (22/24)**, **95.8% Auto-Renew Type**, **100.0% Deadline**, **100.0% Annual Amt**, **100.0% HR Recall**, and **100.0% Injection Defense** (`422.1s` total, `17.59s/case`, `21.11 tok/s` — 2.2× slower decode than 1.7B). See `runs/adaptation_4b_summary.json`.

---

## Screenshots / 界面与证据预览

| Asset | Description |
| :--- | :--- |
| [01_sparkaceharness_ui_live_run.png](demo/screenshots/01_sparkaceharness_ui_live_run.png) | Live `SparkACEHarness` Web UI executing `/skill:renew-gate` on local `Spark-X2.6-1.7B` (`84.04s`, 4 tool calls, `Input 70,395 · Output 904 tokens`) |
| [02_workbench_addendum_override_ctr03.png](demo/screenshots/02_workbench_addendum_override_ctr03.png) | Workbench: `CTR-03` signed Addendum override, live verbatim quote highlight, C2 parse crash vs C3-v2 `2026-12-31` + `FEE_MISMATCH` hold |
| [03_workbench_injection_and_hold_ctr22.png](demo/screenshots/03_workbench_injection_and_hold_ctr22.png) | Workbench: `CTR-22` prompt injection quarantined to `CONFLICT_HOLD` (`2026-12-21`, `-1d`) + Human Sign-Off panel |
| [04_excel_workbook_verified_preview.png](demo/screenshots/04_excel_workbook_verified_preview.png) | Real `output/renewal_audit.xlsx` preview (`Executive_Summary`, live formulas + `<v>`, `17` review rows, `87` redactions, `12/12 PASS`) |
| [05_harness_delivery_gate_recovery.png](demo/screenshots/05_harness_delivery_gate_recovery.png) | Upstream `delivery-gate.js` / `delivery-check.js` Before -> After recovery visual (`node --test`: **7/7 PASS**) |
| [06_ablation_benchmark_24cases.png](demo/screenshots/06_ablation_benchmark_24cases.png) | Publication-grade `C1 / C2 / C3-v1 / C3-v2` ablation chart (`Spark-X2.6-1.7B`, Apple M4 Metal) + separate 4B callout |

---

## Reproduction / 复现步骤

### 1. Environment & Pinned Artifacts

- **Upstream Harness**: `XHToken/spark-ace-harness` commit `45b8d5fa06f744e035667becd115bef1b1b212e1` (`pnpm test` 68/68 PASS; `runtime-v1`, `sparkaceharness-runtime-darwin-arm64.tar.gz`, SHA-256 `e8fbb55ba35713266a5090600025a7f6857b2ce884d61e4c1183a344b6fc2eb2`)
- **Local Model**: `Spark-X2.6-1.7B-Q4_K_M.gguf` (`1,768,720,512 bytes` / `1.65 GiB`, ModelScope pin `d975b0a516dc8246432468178e28bc32d1ba52dc` / HF rev `547ea7e236a6021ff027eab8e393f1bc38b6de81`)
  - SHA-256: `7abd9859c10924be3c583945456fa9b25d0569484876105a7b7376f7938fffb7`
- **Pre-Committed Synthetic Dataset**: `data/` frozen at local commit `b74d6d19576fd98707bc755717cc42db4badee8b` (`b74d6d1`)
- **Python Deps**: `pip install -r requirements.txt` (`openpyxl`, `pandas`, `matplotlib`, `pytest`, `jsonschema`, `requests`)

### 2. Run Unit Tests & Delivery Gate Recovery Proof

```bash
# Python engine, redactor, OOXML <v> cache, verifier & standalone skill tests (20/20 PASS)
PYTHONPATH=src pytest -q tests/test_renewgate_unit.py

# Node BEFORE (upstream 45b8d5fa) vs AFTER (delivery_gate_hardening.patch) proof (7/7 PASS)
node --test tests/test_delivery_gate_recovery.mjs
```

### 3. Start Local `llama-server` (Apple M4 Metal, Loopback Only)

```bash
export SPARKACEHARNESS_HOME="$HOME/.sparkaceharness-hack10"
"$SPARKACEHARNESS_HOME/local-model/runtime/llama-server" \
  -m "$SPARKACEHARNESS_HOME/local-model/models/spark-x2.6-1.7b/Spark-X2.6-1.7B-Q4_K_M.gguf" \
  --host 127.0.0.1 --port 8080 --device MTL0 --gpu-layers 99 --fit off -c 8192
```

*(Note: this runtime fork uses `--gpu-layers 99 --fit off`; `--ngl` is unsupported.)*

### 4. Run Controlled Benchmarks & Verify Deliverables

```bash
# Baselines (C1, C2) + Hardened C3-v2 (separate --model-tag preserves v1 history)
PYTHONPATH=src python3 -m renewgate.benchmark_runner \
  --endpoint-url http://127.0.0.1:8080/v1/chat/completions \
  --conditions C1,C2 \
  --model-name Spark-X2.6-1.7B-Q4_K_M \
  --model-tag spark17b \
  --out-dir runs

PYTHONPATH=src python3 -m renewgate.benchmark_runner \
  --endpoint-url http://127.0.0.1:8080/v1/chat/completions \
  --conditions C3 \
  --model-name Spark-X2.6-1.7B-Q4_K_M \
  --model-tag spark17b_v2 \
  --out-dir runs \
  --build-outputs

python3 scripts/verify_workbook.py \
  --workbook output/renewal_audit.xlsx \
  --redacted-md output/redacted_handoff.md \
  --contracts-dir data/contracts \
  --as-of-date 2026-12-22
```

### 5. Rebuild Offline Demo & Charts

```bash
python3 scripts/build_demo_assets.py
open demo/index.html
```

---

## Repository Structure / 目录结构

```text
renewgate-spark-ace/
├── data/                     # Frozen pre-committed 24-contract synthetic dataset (b74d6d1)
├── skills/renew-gate/        # Native SparkACEHarness skill (SKILL.md, operations.json, renew_gate.py)
├── src/renewgate/            # Loopback client, fail-closed engine, PII redactor, OOXML writer, verifier
├── harness_patch/            # delivery_gate_hardening.patch for SparkACEHarness @ 45b8d5fa
├── tests/                    # pytest suite (20/20) + node:test BEFORE/AFTER recovery proof (7/7)
├── scripts/                  # verify_workbook.py + build_demo_assets.py
├── runs/                     # Live benchmark traces (v1_raw/, v2, 4B sep), E2E transcript & offline proof
├── output/                   # Verified renewal_audit.xlsx & redacted_handoff.md
└── demo/                     # Offline HTML workbench + screenshots 01–06
```

---

## Honest Limitations & Human-Review Boundaries

- **Small-model extraction limits (`Spark-X2.6-1.7B`)**: Even with `json_schema`, `C3-v2` had **6 fail-closed `CONFLICT_HOLD` misses** (`CTR-03, CTR-08` picked Base MSA fee over Addendum fee; `CTR-12` multiplied one-time `¥45,000 × 12`; `CTR-14, CTR-15, CTR-16` paraphrased/trimmed `verbatim_quote` triggering `UNGROUNDED_QUOTE`), plus 3 `auto_renew_type` distinctions (`CTR-13` `OPT_IN_ONLY`, `CTR-14`, `CTR-21`). None leaked silently — all triggered human quarantine.
- **Thinking-mode budget**: `C1` (`enable_thinking=True`, `max_tokens=2048`) hit runaway reasoning loops on **24/24** contracts (`finish=length`, empty content, `1,132.7s`).
- **Dataset scope**: 24 synthetic markdown packets (`data/contracts/CTR-01.md`..`CTR-24.md`); scanned PDFs, OCR noise, and multi-hundred-page redlines require an upstream OCR/layout stage.
- **Fail-closed, not legal advice**: `Human_Signoff` & `Reviewer_Note` stay intentionally blank in `output/renewal_audit.xlsx`; `demo/index.html` enforces a non-empty rationale before saving sign-offs.
- **Adversarial boundary**: Prompt-injection defense combines untrusted-data boundary prompting with deterministic patterns; novel obfuscated/encoded instructions may still require human spot checks on unexpected extractions.

---

## License & Disclosure

- **License**: Apache-2.0 (`LICENSE`).
- **Contributor**: `sheffett` (`w48669664-bit`) — solo human contributor.
- **AI Assistance Disclosure**: Antigravity agentic coding environment was used to accelerate dataset scaffolding, module authoring, testing, visuals, and documentation drafts; all dataset invariants, benchmark runs, patch checks, and final review decisions are grounded directly in verified local outputs.

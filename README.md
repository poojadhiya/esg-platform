# TraceESG - Multi-Agent ESG Intelligence Platform

Upload sustainability reports and a **blank buyer ESG questionnaire**. Twelve cooperating agents extract the data, calculate emissions, detect conflicts, check compliance and **auto-fill every answer with its source (file + page/cell), a confidence score and a full audit trail**. A reviewer approves or rejects in a dashboard.

* No hard-coded answers, no fixed questionnaire template, no mocked agents: every agent runs for real and writes its trace to SQLite.
* Works **without any API key** (LLM OFF = rule-based + structured extraction, deterministic maths). With `ANTHROPIC_API_KEY` set, Claude improves planning, extraction, question mapping and open-ended answers.

| | |
|---|---|
| Live demo | https://esg-platform-ci3o.onrender.com |
| Demo video | https://drive.google.com/drive/folders/193uAxr-FsK3rBcwufl5hYu09cYBsKlKr?usp=drive_link |

## 1. Problem and solution

Buyers send suppliers ESG questionnaires (electricity, water, waste, Scope 1/2/3 ...). Staff read PDFs, hunt for numbers, convert units and type answers into Excel by hand: slow, error-prone, and nobody can say where a number came from.

TraceESG automates this and keeps a human in the loop: it never silently picks between conflicting values, never presents a missing disclosure as non-compliance, and never lets an LLM do arithmetic.

## 2. Tech stack

| Part | Technology |
|---|---|
| Backend / API | Python 3.11, FastAPI, Uvicorn |
| Agent framework | Custom orchestrator (see "Why not LangGraph") |
| Database | SQLite (15 tables, WAL mode), schema in `schema.sql` |
| File readers | PyMuPDF (PDF + tables), python-docx, openpyxl (merged cells, hidden sheets, formulas), CSV/TXT/HTML |
| OCR (optional) | pytesseract + Tesseract for scanned PDFs |
| Retrieval | Hybrid: BM25 + character n-gram cosine (+ optional sentence-transformers embeddings) |
| Web research | urllib + robots.txt + 1.5 s rate limit + DuckDuckGo HTML (optional, off by default) |
| LLM (optional) | Claude via the Anthropic API, every call logged (tokens, latency, cost, errors) |
| UI | Single-page HTML/CSS/JavaScript dashboard served by FastAPI |
| Tests | pytest |

**Why not LangGraph?** The workflow is a linear pipeline whose hard requirements are per-task checkpoints, bounded retries, resume-from-failure, fault injection and a database-backed audit trail. A small orchestrator over SQLite gives all of these with no extra dependency and full control of what is logged. Agents share one `Agent` base class, so porting them to LangGraph nodes is mechanical.

## 3. Architecture

![architecture](docs/architecture.png)

(Vector version: `docs/architecture.svg`.)

```mermaid
flowchart LR
  UI[Dashboard] --> API[FastAPI] --> ORC[Orchestrator]
  ORC --> P[Planner] --> DE[Document Extraction] --> R[Research] --> WS[Web Search] --> WC[Web Scraping]
  WC --> RAG[Hybrid RAG] --> CALC[Calculation] --> MAP[ESG Mapping] --> VER[Verification] --> COMP[Compliance] --> REP[Report Generation]
  ORC <--> DB[(SQLite)]
  MAP -.optional.-> LLM[Claude API]
```

### The 12 agents

| # | Agent | What it really does |
|---|---|---|
| 1 | Orchestrator | Runs the plan, checkpoints each task, retries failed agents twice, resumes from the last good checkpoint |
| 2 | Planner | Builds the ordered task plan (rule-based; LLM may refine it) |
| 3 | Document Extraction | Reads PDF (OCR if scanned) / Excel / Word / CSV / HTML; extracts metrics with value, unit, year and **page / cell location**; extracts questionnaire questions |
| 4 | Research | Finds evidence gaps (metrics with no evidence) and generates search queries |
| 5 | Web Search | DuckDuckGo search for the gaps (only if web research is switched on, otherwise logs `skipped`) |
| 6 | Web Scraping | Fetches pages/PDFs, respects robots.txt, 1.5 s rate limit, follows "next" pages, stores URL + retrieval time |
| 7 | Hybrid RAG | Builds the BM25 + n-gram (+ embedding) index; separates primary (uploaded) from secondary (web) evidence; flags duplicate files/chunks |
| 8 | Calculation | Python only: Scope 2 = MWh x grid factor, Scope 1 (diesel) = litres x factor, intensity per revenue; versioned factors table; never mixes financial years |
| 9 | ESG Mapping | Maps each question (any wording or column layout) to a metric, converts units, writes a sourced answer; open questions use retrieval + LLM from excerpts only |
| 10 | Verification | Detects conflicts (value / unit / actual vs estimated / reported vs calculated), counts independent sources, validates answers |
| 11 | Compliance | Rules from `compliance_rules.json` (BRSR, IFRS S2, custom): disclosed / needs_resolution / missing_disclosure / non_compliance / not_applicable |
| 12 | Report Generation | Filled questionnaire (the buyer's own *Answer* column + source/status/confidence columns) and an audit workbook |

**Dynamic agent registry:** every agent registers itself in the `agent_registry` table with description, input schema, output schema, tools, status and last error. The dashboard (*Agents* tab) and `GET /api/agents` read the table; live status and last error are updated by the agent base class on every execution. The orchestrator looks agents up in the in-process `REGISTRY` that is filled by the same `register()` call.

## 4. Database schema (15 tables)

`documents, evidence, metrics, questions, runs, tasks, answers, llm_calls, emission_factors, calculations, conflicts, compliance_findings, approvals, agent_registry, audit` - full DDL in [`schema.sql`](schema.sql) (regenerate with `python app.py schema`).

## 5. Requirements

* Python 3.11+ (core engine tested on 3.12; Docker image uses 3.11)
* Optional: Tesseract OCR binary (scanned PDFs), an Anthropic API key (LLM mode)

## 6. Run locally, step by step

```bash
git clone <your-repo-url> && cd <repo>
python -m venv .venv
source .venv/bin/activate            # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env                 # optional: add ANTHROPIC_API_KEY to switch LLM mode on
python app.py                        # dashboard at http://localhost:8000
```

Open http://localhost:8000 and click **Launch live demo** (it builds the sample dataset and runs a paced workflow so you can watch the agents turn green), or **Use my own files**.

Other commands:

```bash
python app.py selftest                       # quick self-test (no extra packages)
python app.py dataset                        # write the sample dataset to ./dataset
python app.py schema                         # write schema.sql
python app.py eval --extraction dataset/ground_truth/gt_metrics.csv --answers dataset/ground_truth/gt_answers.csv
pip install -r requirements-dev.txt && pytest -q      # full test-suite
python tests/stress_test.py                  # stress test (offline)
```

### Docker

```bash
docker build -t trace-esg .
docker run -p 8000:8000 --env-file .env trace-esg
```

### Cloud deployment (Render)

1. Push this repo to GitHub.
2. Render > **New +** > **Blueprint** > select the repo (it reads `render.yaml`) - or **New Web Service** > Runtime **Docker**.
3. Optional: add `ANTHROPIC_API_KEY` in *Environment*.
4. Deploy; the health check is `/api/health`. Open the URL and click **Launch live demo**.

The same Dockerfile works on AWS App Runner / ECS, GCP Cloud Run and Azure Container Apps (they inject `PORT`, which the app honours). Free tiers sleep when idle and use ephemeral disk: open the URL once before a demo.

## 7. Environment variables

| Variable | Default | Purpose |
|---|---|---|
| `ANTHROPIC_API_KEY` | *(empty)* | Enables LLM mode. Empty = fully offline deterministic mode |
| `LLM_MODEL` | `claude-sonnet-4-6` | Model used for LLM calls |
| `PRICE_IN` / `PRICE_OUT` | `3` / `15` | USD per 1M tokens, used for the cost monitor |
| `MAX_LLM_CHUNKS` | `60` | Cap on chunks sent to the LLM per document |
| `USE_EMBEDDINGS` | `0` | `1` adds sentence-transformers to retrieval |
| `PORT` | `8000` | HTTP port |
| `ESG_DB` | `data/esg.db` | SQLite file location |

## 8. Dashboard (UI) features

Upload (drag & drop) and select documents; start a workflow; **live agent pipeline** by stage; **execution timeline** (Gantt); agent traces with input/output/errors; **questionnaire view** with evidence, confidence, filters and Approve/Reject; **Lineage drawer** (question -> agents -> evidence -> metric -> calculation -> verification -> decision); conflict resolution with mandatory reason; calculations with factor source/version; compliance by framework; **monitoring** (task success, retries, time per agent, LLM tokens/latency/cost, errors); audit log and approval history; accuracy tab; failure-recovery demo controls (inject a fault into any agent, auto-retry or manual resume); download of the filled questionnaire and audit report.

## 9. Dataset, accuracy scores and results

### 9.1 Sample dataset (`dataset/`, synthetic - GreenField Industries Ltd)

Evidence: Word sustainability report, Excel plant workbook, a supplier sheet whose electricity figure conflicts with the report (marked *estimated*), and an **exact duplicate** of the report. A blank 14-question Excel questionnaire. Ground truth (`dataset/ground_truth/`) is used **only** by the Accuracy tab, never by the agents.

Built-in challenges: litres vs kL, two financial years, conflicting sources, duplicate file, Scope 3 not disclosed anywhere.

Result of one run (LLM OFF, `python app.py eval ...`):

| Score | Value |
|---|---|
| Extraction accuracy (recall vs ground truth) | **100%** (15/15 metrics; 21 extracted) |
| Auto-fill accuracy | **100%** (13/13) |
| Evidence coverage (answers that carry a source) | **92.9%** (13/14) |
| Validation pass rate (answered questions that pass checks) | **84.6%** (11/13; the 2 failing are conflicts held for a human) |
| Questions: auto-filled / conflict / not found | 11 / 2 / 1 |

Conflicts caught: electricity FY2024 (report 12,450 MWh *actual* vs supplier 13,100 MWh *estimated*); Scope 2 FY2024 reported 9,980 tCO2e vs 8,914 tCO2e calculated from electricity x grid factor (reported is ~12% higher). Scope 3 is returned as **not found** and reported as a *missing disclosure*, not a non-compliance.

> Honest note: 100% is on our own synthetic dataset in LLM-OFF mode, where wording matches the metric catalogue. See the stress test for messier input.

### 9.2 Stress test (`tests/stress_test.py`, offline, LLM OFF)

Generated corpus with known truth: 10 files (paragraph Word report with comparative-year sentences, Excel with **merged title + header on row 4 + hidden sheet + formula cells**, long-format CSV, HTML with scripts, supplier text note, a **5,000-row** noise sheet, 2 exact duplicates), mixed units (MWh, GJ, litres/kL, INR crore), 72 questions (60 numeric paraphrases over 2 years + 12 qualitative/unanswerable).

| Result | Value |
|---|---|
| Documents / evidence chunks / metrics extracted | 10 / 5,020 / 22 |
| Duplicates detected | 2 of 2 |
| Numeric accuracy (unit-aware, 1% tolerance) | **95%** (57/60) |
| Confidently wrong auto-filled answers | **0** |
| Qualitative questions wrongly auto-filled | **0** of 12 |
| The 3 misses | FY2022-23 waste is absent from the corpus; the platform flags them `needs_review` ("requested FY not found") instead of guessing |
| Conflicts raised | 1 (supplier estimate vs report) - correct |
| Evidence coverage / validation pass rate | 83.3% / 90.0% |
| Runtime, whole pipeline | ~18 s (almost all of it reading the 5,000-row sheet) |

Full output: `tests/stress_results.txt`. Bugs this test exposed and that are now fixed and covered by regression tests: wrong-year answers auto-filled, calculations borrowing another year's input, merged title rows breaking Excel header detection, comparative-year sentences ("compared with X in FY 2022-23") missed, `INR crore` / `count` units missed, Word-table year headers lost, numbered questions ("3. Describe...") mapping to *Scope 3*, and unresolved conflicts being written into the buyer's Answer column.

### 9.3 Test-suite

`pytest -q` runs 18 offline tests (units, extraction, full 12-agent pipeline, conflicts, duplicates, calculations, fault injection + resume, report generation, accuracy scores, registry) plus API smoke tests (health, 12 agents, demo run, lineage, downloads) when `fastapi` and `httpx` are installed.

## 10. Limitations (honest)

1. LLM OFF: extraction works for "metric name ... number unit" phrasing and well-structured tables. Free-form prose, unusual synonyms and complex PDF layouts need LLM mode (set `ANTHROPIC_API_KEY`).
2. Metric catalogue is 13 built-in metrics, extendable without code via `taxonomy_extra.json` (see `taxonomy_extra.example.json`). Questions outside the catalogue go through retrieval + LLM (LLM mode) or are returned as *not found*.
3. Emission factors are **seed values** (grid 0.716 tCO2/MWh, diesel 2.68 kgCO2e/L) and must be verified against the official CEA / IPCC / DEFRA publication before real use; add official versions through `POST /api/emission_factors`.
4. Scope 1 is diesel only (marked PARTIAL); market-based Scope 2 is a simplification.
5. Compliance rules are sample rules, not legal advice.
6. SQLite, single machine, no login or multi-user separation: add authentication before exposing real data publicly.
7. Web agents depend on DuckDuckGo HTML and on target sites' robots.txt; results change over time.
8. Ingestion speed is dominated by per-row database writes (about 17 s for 5,000 rows).

## 11. API

`GET /api/health`, `GET /api/agents`, `POST/GET /api/documents`, `POST/GET /api/runs`, `GET /api/runs/{id}` (+ `/answers /conflicts /calculations /compliance /monitoring /audit /report /filled`), `POST /api/runs/{id}/resume`, `GET /api/answers/{id}/lineage`, `POST /api/answers/{id}/decision`, `POST /api/conflicts/{id}/resolve`, `GET/POST /api/emission_factors`, `POST /api/eval`, `POST /api/demo`.

## 12. Repository layout

```
app.py                      backend + agents + engines + UI (single file)
compliance_rules.json       editable compliance rules
taxonomy_extra.example.json add metrics without code changes
schema.sql                  database schema
dataset/                    sample evidence, blank questionnaire, ground truth
tests/                      pytest suite, stress test, stress results
docs/                       architecture diagram (png + svg)
Dockerfile, render.yaml     container + cloud deployment
requirements*.txt, .env.example
```

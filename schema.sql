CREATE TABLE IF NOT EXISTS documents(id INTEGER PRIMARY KEY, filename TEXT, kind TEXT, path TEXT, sha TEXT, dup_of INT,
  company TEXT, year INT, source_url TEXT, retrieved_at TEXT, status TEXT, note TEXT, uploaded_at TEXT);
CREATE TABLE IF NOT EXISTS evidence(id INTEGER PRIMARY KEY, doc_id INT, text TEXT, loc TEXT, is_primary INT,
  content_hash TEXT, dup_of INT);
CREATE TABLE IF NOT EXISTS metrics(id INTEGER PRIMARY KEY, evidence_id INT, doc_id INT, metric_key TEXT, raw_name TEXT,
  value REAL, unit TEXT, norm_value REAL, norm_unit TEXT, year INT, facility TEXT, confidence REAL, estimated INT,
  loc TEXT, method TEXT);
CREATE TABLE IF NOT EXISTS questions(id INTEGER PRIMARY KEY, doc_id INT, ref TEXT, text TEXT);
CREATE TABLE IF NOT EXISTS runs(id INTEGER PRIMARY KEY, objective TEXT, status TEXT, params TEXT, plan TEXT,
  fault_agent TEXT, fault_mode TEXT, current_step TEXT, started_at TEXT, ended_at TEXT);
CREATE TABLE IF NOT EXISTS tasks(id INTEGER PRIMARY KEY, run_id INT, agent TEXT, status TEXT, input TEXT, output TEXT,
  retries INT DEFAULT 0, error TEXT, started_at TEXT, ended_at TEXT);
CREATE TABLE IF NOT EXISTS answers(id INTEGER PRIMARY KEY, run_id INT, question_id INT, answer TEXT, metric_id INT,
  evidence_id INT, calc_id INT, confidence REAL, status TEXT, method TEXT, rationale TEXT, validated INT DEFAULT 0,
  independent_sources INT DEFAULT 0, alternatives TEXT);
CREATE TABLE IF NOT EXISTS llm_calls(id INTEGER PRIMARY KEY, run_id INT, task_id INT, agent TEXT, model TEXT,
  tokens_in INT, tokens_out INT, latency_ms INT, cost REAL, error TEXT, ts TEXT);
CREATE TABLE IF NOT EXISTS emission_factors(id INTEGER PRIMARY KEY, key TEXT, value REAL, unit TEXT, source TEXT,
  version TEXT, added_at TEXT);
CREATE TABLE IF NOT EXISTS calculations(id INTEGER PRIMARY KEY, run_id INT, name TEXT, year INT, formula TEXT,
  inputs TEXT, factor_id INT, result REAL, unit TEXT, evidence_ids TEXT, note TEXT);
CREATE TABLE IF NOT EXISTS conflicts(id INTEGER PRIMARY KEY, run_id INT, metric_key TEXT, year INT, metric_a INT,
  metric_b INT, reason TEXT, status TEXT, resolution TEXT);
CREATE TABLE IF NOT EXISTS compliance_findings(id INTEGER PRIMARY KEY, run_id INT, rule_id TEXT, framework TEXT,
  description TEXT, status TEXT, detail TEXT);
CREATE TABLE IF NOT EXISTS approvals(id INTEGER PRIMARY KEY, run_id INT, answer_id INT, conflict_id INT, action TEXT,
  actor TEXT, note TEXT, ts TEXT);
CREATE TABLE IF NOT EXISTS agent_registry(name TEXT PRIMARY KEY, description TEXT, input_schema TEXT,
  output_schema TEXT, tools TEXT, status TEXT, last_error TEXT);
CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY, run_id INT, ts TEXT, actor TEXT, event TEXT, detail TEXT);

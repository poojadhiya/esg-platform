"""
Test-suite for the ESG platform.

    pytest -q                      # everything (API tests are skipped if fastapi/httpx are missing)
    python tests/test_app.py       # same tests without pytest (no API tests)

Every test runs on its own throw-away SQLite database. No network, no API key needed.
"""
import os, sys, json, time, tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import app  # noqa: E402


# ---------------------------------------------------------------- helpers
def fresh():
    tmp = tempfile.mkdtemp()
    app.DB_PATH = os.path.join(tmp, "test.db")
    app.OUT = Path(tmp) / "outputs"  # isolate generated reports too (run ids restart at 1 on every fresh DB)
    app.OUT.mkdir(exist_ok=True)
    app.init_db()
    app.register_all()
    app.INDEXES.clear()
    return Path(app.DB_PATH).parent


def run_on(files, questionnaire_text=None, q_name="q.csv", extra_params=None, fault=("", "")):
    tmp = fresh()
    ids = []
    for name, text in files.items():
        p = tmp / name
        p.write_text(text, encoding="utf-8")
        ids.append(app.register_document(p, "evidence"))
    if questionnaire_text:
        q = tmp / q_name
        q.write_text(questionnaire_text, encoding="utf-8")
        ids.append(app.register_document(q, "questionnaire"))
    params = {"doc_ids": ids, **(extra_params or {})}
    rid = app.X("INSERT INTO runs(objective,status,params,fault_agent,fault_mode,started_at) VALUES(?,?,?,?,?,?)",
                ("test", "queued", json.dumps(params), fault[0], fault[1], app.now()))
    return rid, ids, tmp


def answers(rid):
    return app.Q("SELECT a.*, q.text qtext FROM answers a JOIN questions q ON q.id=a.question_id WHERE a.run_id=?", (rid,))


# ---------------------------------------------------------------- units + extraction
def test_units():
    assert to_base(1, "MWh")[1] == 1000
    assert abs(to_base(1, "GJ")[1] - 277.7778) < 1e-3
    assert to_base(5, "kL")[1] == 5 and to_base(2000, "litres")[1] == 2
    assert to_base(3, "tCO2e")[0] == "emissions"
    assert to_base(1, "INR crore")[0] == "currency"
    assert to_base(1, "weird")[0] is None


def to_base(v, u):
    return app.to_base(v, u)


def test_regex_extraction():
    m = app.regex_metrics("Total electricity consumption (A) for FY 2023-24 was 1,200 MWh. Scope 1 emissions: 350 tCO2e.")
    keys = {x["key"]: x for x in m}
    assert keys["electricity_consumption"]["value"] == 1200 and keys["electricity_consumption"]["year"] == 2024
    assert keys["scope1_emissions"]["value"] == 350
    assert "renewable_electricity" not in keys
    r = app.regex_metrics("Electricity consumption from renewable sources 500 MWh")
    assert {x["key"] for x in r} == {"renewable_electricity"}


def test_comparative_year_is_extracted():
    m = app.regex_metrics("During FY 2023-24 the total electricity consumption stood at 48,210 MWh, compared with 46,500 MWh in FY 2022-23.")
    vals = {(x["value"], x["year"]) for x in m if x["key"] == "electricity_consumption"}
    assert (48210.0, 2024) in vals and (46500.0, 2023) in vals


def test_inr_crore_and_count_units():
    m = app.regex_metrics("Revenue from operations | 8,450 | INR crore", 2024)
    assert any(x["key"] == "revenue" and x["value"] == 8450 for x in m)
    m = app.regex_metrics("Total employees | 9,120 | count", 2024)
    assert any(x["key"] == "total_employees" and x["value"] == 9120 for x in m)


def test_question_numbering_does_not_become_scope():
    assert app.label_key("1. Describe board oversight") is None
    c = app.clean_question("3. Describe the board oversight of climate risks [3]")
    assert "3" not in c
    assert "scope 3" in app.clean_question("Provide scope 3 emissions").lower()


def test_merged_title_row_does_not_break_header():
    import openpyxl
    tmp = fresh()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Plant ESG data"
    ws.merge_cells("A1:E1")
    ws.append([])
    ws.append(["Parameter", "Unit", "FY 2022-23", "FY 2023-24"])
    ws.append(["Total water withdrawal", "kL", 100, 200])
    p = tmp / "w.xlsx"
    wb.save(p)
    did = app.register_document(p, "evidence", "X", 2024)
    app.ingest_document(did)
    got = {(r["value"], r["year"]) for r in app.Q("SELECT value,year FROM metrics WHERE metric_key='water_withdrawal'")}
    assert got == {(100.0, 2023), (200.0, 2024)}


def test_long_format_year_column():
    rid, ids, _ = run_on({"l.csv": "Indicator,Value,Unit,Year\nTotal waste generated,1840,tonnes,2023\n"})
    app.ingest_document(ids[0])
    m = app.Q1("SELECT * FROM metrics WHERE metric_key='waste_generated'")
    assert m and m["year"] == 2023


def test_taxonomy_extra_json():
    old_base, old_tax = app.BASE, dict(app.TAXONOMY)
    try:
        tmp = Path(tempfile.mkdtemp())
        (tmp / "taxonomy_extra.json").write_text(json.dumps({"lost_time_injuries": {"label": "Lost time injuries", "dim": "count", "kw": ["lost time injuries"]}}))
        app.BASE = tmp
        assert app.load_taxonomy_extra() == 1
        m = app.regex_metrics("Lost time injuries 14 count in FY 2023-24")
        assert any(x["key"] == "lost_time_injuries" and x["value"] == 14 for x in m)
    finally:
        app.BASE = old_base
        app.TAXONOMY.clear()
        app.TAXONOMY.update(old_tax)
        app.TAX_INDEX = None


# ---------------------------------------------------------------- full pipeline
def test_pipeline_calc_and_conflict():
    rid, ids, tmp = run_on(
        {"a.txt": "Annual report FY 2023-24.\n\nTotal electricity consumption: 1,000 MWh.\n\nTotal water withdrawal 5,000 kL.",
         "b.txt": "Supplier sheet FY 2023-24.\n\nTotal electricity consumption 1,200 MWh (estimated)."},
        "S.No,Question\n1,What is the total electricity consumption in FY 2023-24?\n2,Provide total water withdrawal (in kilolitres)?\n3,Provide total waste generated (in tonnes)?\n")
    dup = app.register_document(tmp / "a.txt", "evidence")  # same file again
    assert app.Q1("SELECT dup_of FROM documents WHERE id=?", (dup,))["dup_of"] == ids[0]
    app.set_params(rid, {"doc_ids": ids + [dup]})
    assert app.run_workflow(rid)["status"] == "completed"
    c = app.Q1("SELECT * FROM calculations WHERE run_id=? AND name='scope2_location'", (rid,))
    assert abs(c["result"] - 1000 * app.get_factor("grid_india_location")["value"]) < 1e-6
    conf = app.Q("SELECT * FROM conflicts WHERE run_id=? AND metric_key='electricity_consumption'", (rid,))
    assert conf and "estimated" in conf[0]["reason"]
    ans = answers(rid)
    assert any(x["status"] == "conflict" for x in ans)
    water = next(x for x in ans if "water" in x["qtext"].lower())
    assert water["status"] == "auto_filled" and "5,000" in water["answer"] and water["evidence_id"]
    assert next(x for x in ans if "waste" in x["qtext"].lower())["status"] == "not_found"
    comp = {r["rule_id"]: r["status"] for r in app.Q("SELECT * FROM compliance_findings WHERE run_id=?", (rid,))}
    assert comp["BRSR-P6-E9"] == "missing_disclosure" and comp["IFRS-S2-29a3"] == "not_applicable"
    assert app.Q1("SELECT COUNT(*) n FROM evidence WHERE doc_id=?", (dup,))["n"] == 0  # duplicate not re-counted
    assert len(app.Q("SELECT DISTINCT agent FROM tasks WHERE run_id=?", (rid,))) == 12  # all 12 agents really executed


def test_unit_conversion_in_answer():
    rid, *_ = run_on({"a.txt": "FY 2023-24 Diesel consumption 85,000 litres."},
                     "S.No,Question\n1,Provide diesel consumption in FY 2023-24 (in kilolitres).\n")
    app.run_workflow(rid)
    a = answers(rid)[0]
    assert "85,000 litres" in a["answer"] and "85 kL" in a["answer"]


def test_wrong_year_is_never_auto_filled():
    """Regression: asking for FY 2021-22 used to return the FY 2024 value as 'auto_filled'."""
    rid, *_ = run_on({"a.txt": "FY 2023-24 Total water withdrawal 500 kL."},
                     "S.No,Question\n1,Provide total water withdrawal in FY 2021-22 (in kilolitres)?\n")
    app.run_workflow(rid)
    a = answers(rid)[0]
    assert a["status"] == "needs_review" and "NOT FOUND" in a["rationale"] and a["confidence"] <= 0.4


def test_calculation_never_borrows_another_year():
    """Regression: FY2023 diesel emissions used to be computed from the FY2024 diesel figure."""
    rid, *_ = run_on({"a.txt": "FY 2023-24 Diesel consumption 10 kL.\n\nFY 2022-23 Total electricity consumption 1,000 MWh."})
    app.run_workflow(rid)
    rows = {(c["name"], c["year"]) for c in app.Q("SELECT * FROM calculations WHERE run_id=?", (rid,))}
    assert ("scope1_diesel_only", 2024) in rows and ("scope1_diesel_only", 2023) not in rows
    assert ("scope2_location", 2023) in rows and ("scope2_location", 2024) not in rows


def test_unrelated_numbered_question_is_not_mapped_to_a_metric():
    rid, *_ = run_on({"a.txt": "FY 2023-24 Scope 1 emissions 350 tCO2e."},
                     "S.No,Question\n1,Describe the board oversight of climate related risks and opportunities?\n")
    app.run_workflow(rid)
    assert answers(rid)[0]["status"] == "not_found"


def test_run_with_questionnaire_only_does_not_crash():
    """Regression: no evidence at all made Hybrid.search call max([]) and the esg_mapping agent failed 3x."""
    tmp = fresh()
    q = tmp / "q.csv"
    q.write_text("S.No,Question\n1,Provide total water withdrawal in FY 2023-24?\n2,Describe your climate governance?\n")
    qid = app.register_document(q, "questionnaire")
    rid = app.X("INSERT INTO runs(objective,status,params,started_at) VALUES(?,?,?,?)", ("t", "queued", json.dumps({"doc_ids": [qid]}), app.now()))
    assert app.run_workflow(rid)["status"] == "completed"
    assert {a["status"] for a in answers(rid)} == {"not_found"}


def test_fault_recovery_and_resume():
    rid, ids, _ = run_on({"a.txt": "FY 2023-24 Total water withdrawal 100 kL."}, fault=("calculation", "hard"))
    assert app.run_workflow(rid)["status"] == "failed"
    assert app.Q1("SELECT status FROM tasks WHERE run_id=? AND agent='document_extraction'", (rid,))["status"] == "done"
    assert app.Q1("SELECT retries FROM tasks WHERE run_id=? AND agent='calculation' ORDER BY id DESC", (rid,))["retries"] >= 2
    app.X("UPDATE runs SET fault_agent='', fault_mode='' WHERE id=?", (rid,))
    assert app.run_workflow(rid)["status"] == "completed"
    assert app.Q1("SELECT COUNT(*) n FROM tasks WHERE run_id=? AND agent='document_extraction'", (rid,))["n"] == 1  # not re-run


def test_transient_fault_self_heals():
    rid, *_ = run_on({"a.txt": "FY 2023-24 Total water withdrawal 100 kL."}, fault=("rag", "once"))
    assert app.run_workflow(rid)["status"] == "completed"
    assert app.Q1("SELECT retries FROM tasks WHERE run_id=? AND agent='rag'", (rid,))["retries"] == 1


def test_report_fills_buyer_answer_column_but_not_conflicts():
    import openpyxl
    tmp = fresh()
    ev = tmp / "a.txt"
    ev.write_text("FY 2023-24 Total water withdrawal 500 kL.\n\nFY 2023-24 Total electricity consumption 1,000 MWh.")
    ev2 = tmp / "b.txt"
    ev2.write_text("FY 2023-24 Total electricity consumption 1,300 MWh (estimated).")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["S.No", "Question", "Answer"])
    ws.append([1, "Provide total water withdrawal in FY 2023-24 (in kilolitres)?", None])
    ws.append([2, "What is the total electricity consumption in FY 2023-24?", None])
    qf = tmp / "q.xlsx"
    wb.save(qf)
    ids = [app.register_document(ev, "evidence"), app.register_document(ev2, "evidence"), app.register_document(qf, "questionnaire")]
    rid = app.X("INSERT INTO runs(objective,status,params,started_at) VALUES(?,?,?,?)", ("t", "queued", json.dumps({"doc_ids": ids}), app.now()))
    app.run_workflow(rid)
    out = openpyxl.load_workbook(next(app.OUT.glob(f"run{rid}_filled_*.xlsx"))).active
    assert out["C2"].value and "500" in out["C2"].value          # buyer's Answer column filled
    assert "CONFLICT" in str(out["C3"].value)                     # unresolved conflict never presented as final


def test_evaluate_reports_all_four_scores():
    rid, ids, tmp = run_on({"a.txt": "FY 2023-24 Total water withdrawal 5,000 kL."},
                           "S.No,Question\n1,Provide total water withdrawal in FY 2023-24 (in kilolitres)?\n2,Provide total waste generated?\n")
    app.run_workflow(rid)
    (tmp / "m.csv").write_text("metric_key,value,unit,year\nwater_withdrawal,5000,kL,2024\n")
    (tmp / "a.csv").write_text("question_contains,expected_value,expected_unit\ntotal water withdrawal,5,kL\n".replace(",5,kL", ",5000,kL"))
    r = app.evaluate(rid, tmp / "m.csv", tmp / "a.csv")
    assert r["extraction_accuracy_recall"] == 1.0 and r["autofill_accuracy"] == 1.0
    assert r["evidence_coverage"] == 0.5 and r["validation_pass_rate"] == 1.0


def test_agent_registry_has_schemas_for_all_12():
    fresh()
    reg = app.Q("SELECT * FROM agent_registry")
    assert len(reg) == 12
    assert all(r["description"] and json.loads(r["input_schema"]) is not None and json.loads(r["tools"]) is not None for r in reg)


# ---------------------------------------------------------------- API smoke tests (need fastapi + httpx)
def _client():
    import pytest
    pytest.importorskip("fastapi")
    pytest.importorskip("httpx")
    from fastapi.testclient import TestClient
    fresh()
    return TestClient(app.create_app())


def test_api_health_and_agents():
    c = _client()
    assert c.get("/api/health").json()["ok"] is True
    assert len(c.get("/api/agents").json()) == 12
    assert "TraceESG" in c.get("/").text


def test_api_demo_runs_to_completion_with_conflicts():
    c = _client()
    rid = c.post("/api/demo").json()["run_id"]
    for _ in range(90):
        if c.get(f"/api/runs/{rid}").json()["status"] in ("completed", "failed"):
            break
        time.sleep(0.5)
    assert c.get(f"/api/runs/{rid}").json()["status"] == "completed"
    ans = c.get(f"/api/runs/{rid}/answers").json()
    assert len(ans) == 14 and sum(a["status"] == "not_found" for a in ans) == 1
    assert len(c.get(f"/api/runs/{rid}/conflicts").json()) >= 1
    assert c.get(f"/api/answers/{ans[0]['id']}/lineage").status_code == 200
    assert c.get(f"/api/runs/{rid}/filled").status_code == 200
    assert c.get(f"/api/runs/{rid}/report").status_code == 200


if __name__ == "__main__":
    n = 0
    for name, fn in list(globals().items()):
        if name.startswith("test_") and not name.startswith("test_api"):
            fn()
            n += 1
            print("PASS", name)
    print(f"{n} tests passed (API tests need pytest + fastapi + httpx)")

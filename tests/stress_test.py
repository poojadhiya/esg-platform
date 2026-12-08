#!/usr/bin/env python3
"""
Stress test for the ESG platform (runs fully offline, regex mode unless ANTHROPIC_API_KEY is set).

Builds a MESSY corpus with known ground truth:
  * paragraph-style Word report, long-format CSV, HTML page, plain-text supplier note
  * Excel with a merged title, header on row 4, a HIDDEN sheet and formula cells
  * a 5,000-row noise sheet (speed test) and exact duplicate files
  * metrics written in different units (MWh/GJ/TJ, litres/kL, crore) and different wording
  * 72 questions: 60 paraphrased numeric questions (10 metrics x 2 years x 3 wordings) + 12 qualitative ones

Because the truth is known, it reports extraction recall, auto-fill accuracy, evidence coverage,
validation pass rate, wrong-answer count, and runtime.

Usage:  python tests/stress_test.py            (prints a report, exit code 0)
"""
import os, sys, json, time, random, tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import app  # noqa: E402

random.seed(7)
YEARS = {2024: "2023-24", 2023: "2022-23"}

# ---- ground truth (base values in the unit written in the questionnaire) ----
TRUTH = {  # key: (label used in text, {year: value}, unit_written, question_unit)
    "electricity_consumption": ("Total electricity consumption", {2024: 48210, 2023: 46500}, "MWh", "MWh"),
    "renewable_electricity": ("Electricity consumption from renewable sources", {2024: 9120, 2023: 7400}, "MWh", "MWh"),
    "diesel_consumption": ("Diesel consumption", {2024: 212000, 2023: 198500}, "litres", "kL"),
    "water_withdrawal": ("Total water withdrawal", {2024: 730400, 2023: 705000}, "kL", "kL"),
    "waste_generated": ("Total waste generated", {2024: 5210, 2023: 5050}, "tonnes", "tonnes"),
    "scope1_emissions": ("Scope 1 emissions", {2024: 11840, 2023: 12200}, "tCO2e", "tCO2e"),
    "scope2_emissions": ("Scope 2 emissions", {2024: 34500, 2023: 33100}, "tCO2e", "tCO2e"),
    "total_employees": ("Total employees", {2024: 9120, 2023: 8800}, "count", "count"),
    "revenue": ("Revenue from operations", {2024: 8450, 2023: 7900}, "INR crore", "INR crore"),
    "total_energy_consumption": ("Total energy consumption", {2024: 612000, 2023: 598000}, "GJ", "GJ"),
}
# phrasing the regex/taxonomy does NOT know (tests the honest limit of LLM-off mode)
UNSEEN_WORDING = {
    "water_withdrawal": "Fresh water drawn from municipal and borewell sources",
    "scope2_emissions": "Indirect GHG emissions from purchased power",
    "waste_generated": "Solid waste produced across plants",
}


def fmtn(v):
    return f"{v:,}"


def build_corpus(d: Path):
    import openpyxl, docx
    ev, d_q = d / "evidence", d / "q"
    ev.mkdir(parents=True, exist_ok=True)
    d_q.mkdir(exist_ok=True)
    files = []
    # 1. Word report: sentences + a table (2024 for env metrics, 2023 comparatives for a few)
    doc = docx.Document()
    doc.add_heading("Apex Industries - Integrated Report FY 2023-24", 0)
    doc.add_paragraph("Apex Industries operates 11 plants. Data below covers the financial year 2023-24 and is drawn from plant meters.")
    for k in ("electricity_consumption", "renewable_electricity", "scope1_emissions"):
        lab, vals, u, _ = TRUTH[k]
        doc.add_paragraph(f"During FY 2023-24 the {lab.lower()} stood at {fmtn(vals[2024])} {u}, compared with {fmtn(vals[2023])} {u} in FY 2022-23.")
    doc.add_paragraph("Our board-level climate committee meets quarterly and reviews transition risks. " * 3)
    t = doc.add_table(rows=1, cols=3)
    for c, h in zip(t.rows[0].cells, ("Indicator", "FY 2023-24", "Unit")):
        c.text = h
    for k in ("waste_generated", "total_employees", "revenue"):
        lab, vals, u, _ = TRUTH[k]
        r = t.add_row().cells
        r[0].text, r[1].text, r[2].text = lab, fmtn(vals[2024]), u
    p = ev / "A_integrated_report.docx"
    doc.save(p)
    files.append(p)
    # 2. Excel: merged title, header on row 4, hidden sheet, formula cells
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Environment"
    ws["A1"] = "Apex Industries - Plant ESG Data (all plants)"
    ws.merge_cells("A1:E1")
    ws.append([])
    ws.append(["Prepared by EHS team"])
    ws.append(["Parameter", "Unit", "FY 2022-23", "FY 2023-24", "Remarks"])
    for k in ("diesel_consumption", "water_withdrawal", "total_energy_consumption"):
        lab, vals, u, _ = TRUTH[k]
        ws.append([lab, u, vals[2023], vals[2024], "metered"])
    ws.append(["Total electricity consumption", "MWh", f"={TRUTH['electricity_consumption'][1][2023]}", f"={TRUTH['electricity_consumption'][1][2024]}", "formula, no cached value"])
    hs = wb.create_sheet("Climate_hidden")
    hs.sheet_state = "hidden"
    hs.append(["Parameter", "Unit", "FY 2022-23", "FY 2023-24"])
    for k in ("scope2_emissions",):
        lab, vals, u, _ = TRUTH[k]
        hs.append([lab, u, vals[2023], vals[2024]])
    p = ev / "B_plant_workbook.xlsx"
    wb.save(p)
    files.append(p)
    # 3. long-format CSV (Indicator, Value, Unit, Year)
    p = ev / "C_indicators_long.csv"
    p.write_text("Indicator,Value,Unit,Year\n" + "\n".join(
        f"{TRUTH[k][0]},{TRUTH[k][1][y]},{TRUTH[k][2]},{y}" for k in ("total_employees", "revenue") for y in (2023,)) + "\n", encoding="utf-8")
    files.append(p)
    # 4. HTML page
    p = ev / "D_sustainability_page.html"
    p.write_text("<html><body><script>var x='Scope 1 emissions 1 tCO2e'</script><h1>Highlights FY 2023-24</h1>"
                 f"<p>Scope 2 emissions: {fmtn(TRUTH['scope2_emissions'][1][2024])} tCO2e in FY 2023-24.</p>"
                 f"<table><tr><td>Total water consumption</td><td>{fmtn(401000)}</td><td>kL</td></tr></table></body></html>", encoding="utf-8")
    files.append(p)
    # 5. supplier txt that conflicts (estimated)
    p = ev / "E_supplier_note.txt"
    p.write_text("Supplier disclosure FY 2023-24.\n\nTotal electricity consumption 52,000 MWh (estimated from invoices).\n", encoding="utf-8")
    files.append(p)
    # 6. unseen wording (taxonomy-unknown phrases) - expected to be missed in LLM-off mode
    p = ev / "F_unseen_wording.txt"
    p.write_text("FY 2023-24 notes.\n\n" + "\n\n".join(f"{txt} was {fmtn(TRUTH[k][1][2024])} {TRUTH[k][2]}." for k, txt in UNSEEN_WORDING.items()), encoding="utf-8")
    files.append(p)
    # 7. 5,000-row noise sheet (speed) with a few real rows buried in it
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Big"
    ws.append(["Item", "Unit", "FY 2023-24"])
    for i in range(5000):
        ws.append([f"Safety training hours plant {i}", "hours", random.randint(1, 900)])
    ws.append(["Total employees (contract)", "count", 1000])
    p = ev / "G_large_noise.xlsx"
    wb.save(p)
    files.append(p)
    # 8. exact duplicates of the Word report (x2)
    import shutil
    for i in (1, 2):
        dp = ev / f"A_integrated_report_copy{i}.docx"
        shutil.copy(files[0], dp)
        files.append(dp)
    return files


def build_questionnaire(d: Path):
    import openpyxl
    phr = [  # paraphrases per question (must contain the year string)
        "What is the {lab} for FY {fy}?", "Please provide the {lab} in FY {fy}{u}.", "Kindly disclose {lab} during the financial year {fy}{u}.",
    ]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Supplier Questionnaire"
    ws["A1"] = "Buyer Sustainability Due Diligence 2024"
    ws.merge_cells("A1:E1")
    ws.append([])
    ws.append(["Instructions: answer all questions. Attach evidence where possible."])
    ws.append(["Ref", "Section", "Question", "Answer", "Comments"])
    gt, n, qtexts = [], 0, []
    for k, (lab, vals, u_written, u_q) in TRUTH.items():
        for y, fy in YEARS.items():
            for pi, tpl in enumerate(phr):
                unit_txt = f" (in {u_q})" if u_q not in ("count",) else ""
                q = tpl.format(lab=lab.lower(), fy=fy, u=unit_txt)
                n += 1
                ws.append([f"Q{n}", "Environment", q, None, None])
                qtexts.append(q)
                gt.append((q, vals[y], u_written, k, y, pi))  # expected value in the unit it is written in; comparison is unit-aware
    for i in range(12):  # qualitative / unanswerable
        n += 1
        q = random.choice(["Describe the board oversight of climate-related risks and opportunities?",
                           "Please explain your supplier code of conduct and how it is enforced?",
                           "Does the company hold ISO 14001 certification? Provide details.",
                           "Provide your Scope 3 GHG emissions for FY 2023-24 (category-wise)."]) + f" [{i}]"
        ws.append([f"Q{n}", "Governance", q, None, None])
    p = d / "q" / "Supplier_Questionnaire.xlsx"
    wb.save(p)
    return p, gt


def main():
    t_all = time.time()
    app.DB_PATH = os.path.join(tempfile.mkdtemp(), "stress.db")
    app.init_db()
    app.register_all()
    work = Path(tempfile.mkdtemp())
    files = build_corpus(work)
    qf, gt = build_questionnaire(work)
    ids = [app.register_document(f, "evidence", "Apex Industries", 2024) for f in files]
    ids.append(app.register_document(qf, "questionnaire", "Apex Industries", 2024))
    rid = app.X("INSERT INTO runs(objective,status,params,started_at) VALUES(?,?,?,?)",
                ("stress test", "queued", json.dumps({"doc_ids": ids, "company": "Apex Industries", "year": 2024}), app.now()))
    t0 = time.time()
    res = app.run_workflow(rid)
    run_s = time.time() - t0
    assert res["status"] == "completed", res

    ans = app.Q("SELECT a.*, q.text qtext FROM answers a JOIN questions q ON q.id=a.question_id WHERE a.run_id=?", (rid,))
    by_q = {a["qtext"]: a for a in ans}
    # per-question correctness (unit-aware, 1% tolerance); count silent wrong answers separately
    correct = wrong_filled = missed = review = conflict = 0
    for q, exp, unit, key, yr, _ in gt:
        a = by_q.get(q)
        if not a or not a["answer"]:
            missed += 1
            continue
        import re
        m = re.search(r"(" + app.NUM + r")", a["answer"])
        got = float(m.group(1).replace(",", ""))
        gu = re.split(r"[(\[=]", a["answer"][m.end():].strip())[0].strip()
        gd, gv, _ = app.to_base(got, gu)
        ed, ev_, _ = app.to_base(exp, unit)
        if gd and gd == ed:
            got, expv = gv, ev_
        else:
            expv = exp
        ok = abs(got - expv) <= 0.01 * max(abs(expv), 1e-9)
        if a["status"] == "conflict":
            conflict += 1
        elif a["status"] == "needs_review":
            review += 1
        if ok:
            correct += 1
        elif a["status"] in ("auto_filled", "approved"):
            wrong_filled += 1  # confidently wrong = worst case
    total_num = len(gt)
    qual = [a for a in ans if a["qtext"] not in {g[0] for g in gt}]
    qual_false_fill = sum(1 for a in qual if a["status"] in ("auto_filled", "approved") and "Scope 3" not in a["qtext"])
    docs_dup = app.Q1("SELECT COUNT(*) n FROM documents WHERE dup_of IS NOT NULL")["n"]
    tasks = app.Q("SELECT agent,status,(julianday(ended_at)-julianday(started_at))*86400 s FROM tasks WHERE run_id=?", (rid,))
    ev_n = app.Q1("SELECT COUNT(*) n FROM evidence")["n"]
    met_n = app.Q1("SELECT COUNT(*) n FROM metrics")["n"]
    confl = app.Q1("SELECT COUNT(*) n FROM conflicts WHERE run_id=?", (rid,))["n"]

    out = {
        "mode": "LLM ON" if app.have_llm() else "LLM OFF (regex + structured Excel)",
        "documents": len(ids), "duplicates_detected": docs_dup, "evidence_chunks": ev_n, "metrics_extracted": met_n,
        "questions_total": len(ans), "numeric_questions": total_num, "qualitative_questions": len(qual),
        "numeric_correct": correct, "numeric_accuracy": round(correct / total_num, 4),
        "numeric_missed_or_empty": missed, "numeric_needs_review_or_conflict": review + conflict,
        "confidently_wrong_autofilled": wrong_filled,
        "qualitative_false_autofills": qual_false_fill,
        "conflicts_detected": confl,
        "agents_completed": sum(1 for t in tasks if t["status"] == "done"),
        "workflow_seconds": round(run_s, 2), "total_seconds": round(time.time() - t_all, 2),
        "slowest_agents": sorted([(t["agent"], round(t["s"] or 0, 2)) for t in tasks], key=lambda x: -x[1])[:3],
    }
    tmp = Path(tempfile.mkdtemp())
    (tmp / "gt_answers.csv").write_text("question_contains,expected_value,expected_unit\n" + "\n".join(f'"{q}",{e},{u}' for q, e, u, *_ in gt), encoding="utf-8")
    out["scores_from_evaluate()"] = app.evaluate(rid, None, tmp / "gt_answers.csv")
    print(json.dumps(out, indent=2))
    # honest breakdown of misses
    miss_keys = {}
    for q, exp, unit, key, yr, _ in gt:
        a = by_q.get(q)
        if not a or not a["answer"]:
            miss_keys[key] = miss_keys.get(key, 0) + 1
    print("\nmissed by metric:", miss_keys)
    return out


if __name__ == "__main__":
    main()

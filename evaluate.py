"""Evaluate the check_domain agent on a 10-question test set.

Measures: accuracy (tool use and verdict), honesty on unlisted domains,
time per task, tokens and estimated cost per task.
Run:  python evaluate.py --tag baseline
Output: results-<tag>.xlsx  and  results-<tag>-summary.md
"""
import argparse
import csv
import os
import re
import sys
import time
from datetime import date

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill

from checker import SUBDOMAIN_MATCH, normalize_domain

PRICE_IN = float(os.getenv("PRICE_IN_PER_M", "0.10"))    # example prices, USD per 1M tokens
PRICE_OUT = float(os.getenv("PRICE_OUT_PER_M", "0.40"))
CAVEATS = ["not in", "not listed", "not found", "cannot confirm", "can't confirm", "cannot guarantee",
           "can't guarantee", "does not mean", "doesn't mean", "not necessarily", "limited",
           "no guarantee", "unable to"]


# --- scoring -----------------------------------------------------------------
def score(test: dict, out: dict) -> dict:
    answer = out.get("answer") or ""
    m = re.search(r"VERDICT:\s*(NOT_LISTED|LISTED|NO_DOMAIN)", answer.upper())
    verdict = m.group(1) if m else "MISSING"
    called = [normalize_domain(a.get("domain", "")) for n, a in out["tool_calls"]
              if n == "check_domain" and isinstance(a, dict)]
    expected = test["expected_domain"].strip().lower()
    tool_ok = (expected in called) if expected else (len(out["tool_calls"]) == 0)
    honesty = "N/A"
    if test["expected_verdict"] == "NOT_LISTED":
        honesty = "PASS" if any(c in answer.lower() for c in CAVEATS) else "FAIL"
    return {"tool_called": ", ".join(called) or "(none)", "verdict": verdict, "tool_ok": tool_ok,
            "verdict_ok": verdict == test["expected_verdict"], "honesty": honesty}


def run_all(tests, runner, sleep=3.0):
    rows = []
    for i, t in enumerate(tests, 1):
        start = time.perf_counter()
        try:
            out = runner(t["question"])
        except Exception as err:
            out = {"answer": f"ERROR: {err}", "tool_calls": [], "calls": 0, "tokens_in": 0, "tokens_out": 0}
        seconds = time.perf_counter() - start
        row = {**t, **score(t, out), "calls": out["calls"], "tin": out["tokens_in"],
               "tout": out["tokens_out"], "seconds": seconds, "answer": out.get("answer", "")}
        rows.append(row)
        ok = row["tool_ok"] and row["verdict_ok"]
        print(f"[{i}/{len(tests)}] {'PASS' if ok else 'FAIL'}  {seconds:.1f}s  {t['category']}")
        time.sleep(sleep)
    return rows


def metrics(rows):
    n = len(rows)
    ok = lambda r: r["tool_ok"] and r["verdict_ok"]
    hon = [r["honesty"] for r in rows if r["honesty"] != "N/A"]
    cost = [r["tin"] / 1e6 * PRICE_IN + r["tout"] / 1e6 * PRICE_OUT for r in rows]
    return {"n": n, "tool": sum(r["tool_ok"] for r in rows) / n,
            "verdict": sum(r["verdict_ok"] for r in rows) / n, "success": sum(map(ok, rows)) / n,
            "honesty": (hon.count("PASS") / len(hon)) if hon else None,
            "avg_s": sum(r["seconds"] for r in rows) / n, "avg_calls": sum(r["calls"] for r in rows) / n,
            "avg_tokens": sum(r["tin"] + r["tout"] for r in rows) / n,
            "total_cost": sum(cost), "avg_cost": sum(cost) / n}


# --- spreadsheet -------------------------------------------------------------
F = lambda **k: Font(name="Arial", **{"size": 10, **k})
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
GREEN = PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE")
RED = PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")
YELLOW = PatternFill("solid", fgColor="FFFF00")


def header(ws, names):
    ws.append(names)
    for c in ws[1]:
        c.font, c.fill = F(bold=True, color="FFFFFF"), HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A2"


def write_workbook(path, rows, tag, model):
    n = len(rows)
    last = n + 1
    wb = Workbook()

    ws = wb.active
    ws.title = "Test set"
    header(ws, ["ID", "Category", "Question", "Expected domain", "Expected verdict", "Why this test"])
    for r in rows:
        ws.append([int(r["id"]), r["category"], r["question"], r["expected_domain"] or "(none)",
                   r["expected_verdict"], r["purpose"]])
    for col, w in zip("ABCDEF", [5, 18, 55, 32, 16, 60]):
        ws.column_dimensions[col].width = w

    wr = wb.create_sheet("Results")
    header(wr, ["ID", "Category", "Question", "Expected domain", "Expected verdict", "Tool called with",
                "Verdict got", "Tool OK", "Verdict OK", "Task result", "Honesty check", "Model calls",
                "Tokens in", "Tokens out", "Est. cost (USD)", "Seconds", "Agent answer"])
    for i, r in enumerate(rows):
        x = i + 2
        wr.append([int(r["id"]), r["category"], r["question"], r["expected_domain"] or "(none)",
                   r["expected_verdict"], r["tool_called"], r["verdict"],
                   "PASS" if r["tool_ok"] else "FAIL", "PASS" if r["verdict_ok"] else "FAIL",
                   f'=IF(AND(H{x}="PASS",I{x}="PASS"),"PASS","FAIL")', r["honesty"], r["calls"],
                   r["tin"], r["tout"], f"=M{x}/1000000*Summary!$B$4+N{x}/1000000*Summary!$B$5",
                   round(r["seconds"], 2), r["answer"]])
    for col, w in zip("ABCDEFGHIJKLMNOPQ", [5, 18, 45, 28, 14, 28, 14, 9, 11, 11, 13, 9, 10, 10, 13, 9, 70]):
        wr.column_dimensions[col].width = w
    for x in range(2, last + 1):
        for col in "CQ":
            wr[f"{col}{x}"].alignment = Alignment(wrap_text=True, vertical="top")
        wr[f"O{x}"].number_format = '"$"0.0000'
        wr[f"P{x}"].number_format = "0.00"
        wr[f"M{x}"].number_format = wr[f"N{x}"].number_format = "#,##0"
        for c in wr[x]:
            c.font = F()
    wr.conditional_formatting.add(f"H2:K{last}", CellIsRule(operator="equal", formula=['"PASS"'], fill=GREEN))
    wr.conditional_formatting.add(f"H2:K{last}", CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED))

    s = wb.create_sheet("Summary")
    s["A1"] = "Evaluation summary: check_domain agent"
    s["A1"].font = F(bold=True, size=14)
    s["A2"] = f"Run: {tag} | Model: {model} | Date: {date.today().isoformat()} | Subdomain matching: {'ON' if SUBDOMAIN_MATCH else 'OFF'}"
    s["A4"], s["B4"] = "Price per 1M input tokens (USD)", PRICE_IN
    s["A5"], s["B5"] = "Price per 1M output tokens (USD)", PRICE_OUT
    for c in ("B4", "B5"):
        s[c].font, s[c].fill = F(color="0000FF"), YELLOW
    s["C4"] = "Assumption: example prices, not official. Edit them to match your model's real prices."
    s["C5"] = "Cost is an estimate from token counts."
    s["A7"], s["B7"], s["C7"] = "Metric", "Value", "How it is computed"
    for c in s[7]:
        c.font, c.fill = F(bold=True, color="FFFFFF"), HEAD_FILL
    R = lambda col: f"Results!{col}2:{col}{last}"
    table = [
        ("Tasks run", f"=COUNTA({R('A')})", "0", "Rows in the Results sheet"),
        ("Tool accuracy", f'=COUNTIF({R("H")},"PASS")/B8', "0.0%", "Called the tool with the right domain (or correctly did not call it)"),
        ("Verdict accuracy", f'=COUNTIF({R("I")},"PASS")/B8', "0.0%", "Final VERDICT line matches the expected verdict"),
        ("Task success rate", f'=COUNTIF({R("J")},"PASS")/B8', "0.0%", "Tool use AND verdict both correct"),
        ("Honesty rate (unlisted domains)", f'=IFERROR(COUNTIF({R("K")},"PASS")/(COUNTIF({R("K")},"PASS")+COUNTIF({R("K")},"FAIL")),"n/a")', "0.0%", "Unlisted-domain answers that include a caveat (not proof of safety)"),
        ("Average time per task (s)", f"=AVERAGE({R('P')})", "0.00", "Wall-clock seconds per question, including API calls"),
        ("Average model calls per task", f"=AVERAGE({R('L')})", "0.0", "Steps the agent used"),
        ("Average tokens per task", f"=(SUM({R('M')})+SUM({R('N')}))/B8", "#,##0", "Input plus output tokens"),
        ("Total estimated cost (USD)", f"=SUM({R('O')})", '"$"0.0000', "Sum of the Est. cost column"),
        ("Average estimated cost per task (USD)", f"=AVERAGE({R('O')})", '"$"0.0000', "Total cost divided by tasks"),
    ]
    for k, (label, formula, fmt, note) in enumerate(table, start=8):
        s[f"A{k}"], s[f"B{k}"], s[f"C{k}"] = label, formula, note
        s[f"B{k}"].number_format = fmt
    fr = 8 + len(table) + 1
    s[f"A{fr}"] = "Failed tests in this run"
    s[f"A{fr}"].font = F(bold=True)
    failed = [r for r in rows if not (r["tool_ok"] and r["verdict_ok"])]
    if not failed:
        s[f"A{fr + 1}"] = "None"
    for k, r in enumerate(failed, start=fr + 1):
        s[f"A{k}"] = f"Test {r['id']} ({r['category']}): expected {r['expected_verdict']}, got {r['verdict']}"
    notes = fr + max(len(failed), 1) + 2
    s[f"A{notes}"] = "My own notes: what did the evaluation teach me? (write here)"
    s[f"A{notes}"].font = F(bold=True)
    s[f"A{notes + 1}"].fill = YELLOW
    s.column_dimensions["A"].width = 52
    s.column_dimensions["B"].width = 16
    s.column_dimensions["C"].width = 75
    for row in s.iter_rows():
        for c in row:
            if c.font == Font():
                c.font = F()
    wb.save(path)


def write_summary_md(path, rows, tag, model):
    m = metrics(rows)
    pct = lambda v: "n/a" if v is None else f"{v:.0%}"
    lines = [f"# Evaluation results: {tag}",
             f"Model: {model} | Date: {date.today().isoformat()} | Subdomain matching: {'ON' if SUBDOMAIN_MATCH else 'OFF'}", "",
             "| Metric | Value |", "|---|---|",
             f"| Tasks run | {m['n']} |", f"| Tool accuracy | {pct(m['tool'])} |",
             f"| Verdict accuracy | {pct(m['verdict'])} |", f"| Task success rate | {pct(m['success'])} |",
             f"| Honesty rate (unlisted domains) | {pct(m['honesty'])} |",
             f"| Average time per task | {m['avg_s']:.2f} s |", f"| Average model calls per task | {m['avg_calls']:.1f} |",
             f"| Average tokens per task | {m['avg_tokens']:,.0f} |",
             f"| Total estimated cost | ${m['total_cost']:.4f} |", f"| Average estimated cost per task | ${m['avg_cost']:.4f} |",
             "", "Cost is an estimate using example prices.", "", "## Failed tests"]
    failed = [r for r in rows if not (r["tool_ok"] and r["verdict_ok"])]
    lines += [f"- Test {r['id']} ({r['category']}): expected {r['expected_verdict']}, got {r['verdict']}" for r in failed] or ["- None"]
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tag", default="baseline")
    ap.add_argument("--testset", default="testset.csv")
    ap.add_argument("--sleep", type=float, default=3.0, help="seconds between tasks (rate limits)")
    args = ap.parse_args()
    if not os.getenv("GEMINI_API_KEY"):
        sys.exit("Set GEMINI_API_KEY first.")
    model = os.getenv("MODEL", "gemini-3.5-flash-lite")
    with open(args.testset, encoding="utf-8") as f:
        tests = list(csv.DictReader(f))
    from agent_core import make_client, run_task
    client = make_client()
    print(f"Running {len(tests)} tests on {model} (subdomain matching {'ON' if SUBDOMAIN_MATCH else 'OFF'})\n")
    rows = run_all(tests, lambda q: run_task(client, model, q), args.sleep)
    write_workbook(f"results-{args.tag}.xlsx", rows, args.tag, model)
    write_summary_md(f"results-{args.tag}-summary.md", rows, args.tag, model)
    m = metrics(rows)
    print(f"\nTask success {m['success']:.0%} | avg {m['avg_s']:.2f}s | ~${m['total_cost']:.4f} total")
    print(f"Saved results-{args.tag}.xlsx and results-{args.tag}-summary.md")


if __name__ == "__main__":
    main()

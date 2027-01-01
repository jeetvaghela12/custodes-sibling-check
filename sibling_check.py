"""
Sibling check for the corrected SpreadsheetBench 2 tasks in Halluminate/Custodes.

Idea
----
The 100 "debugging" tasks are built from 10 workbooks, 10 tasks per workbook.
Each task has a different seeded error, but the finished workbook should be the same.
In the original benchmark all 10 tasks of a workbook share ONE answer file.
After the corrections most tasks have their own answer file.

So we can ask a simple question:
    if I hand in the correct answer of task A, does the grader of its sibling task B accept it?
Before the corrections the reply is always yes, because it is the same file.

What this script does
---------------------
1. Cross grading: every answer file is graded by the grader of every sibling task.
2. Hard conflicts: cells where two siblings have the same prompt and the same starting cell,
   both graders look at the cell, and the two answer files still want a different formula AND a different value.

It only reads the files in the repo. It does not recalculate a workbook.

Usage
-----
    git clone --depth 1 --filter=blob:none --sparse https://github.com/Halluminate/Custodes
    git -C Custodes sparse-checkout set tasks/spreadsheetbench2
    pip install openpyxl==3.1.5
    python sibling_check.py Custodes
"""
import csv
import datetime
import hashlib
import itertools
import json
import os
import re
import sys
from collections import defaultdict
from concurrent.futures import ProcessPoolExecutor

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.datetime import to_excel

ERRORS = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NULL!", "#N/A", "#NUM!"}
TOLERANCE = 0.01          # the grader allows 1 percent on numbers
REGRESSION_PASS = 0.998   # the grader allows 0.2 percent of the unchanged cells to differ
WORKERS = 1               # raise this if the computer has 16 GB of memory or more


# ---------- reading files ----------

def sha(path):
    with open(path, "rb") as f:
        return hashlib.sha1(f.read()).hexdigest()


def pick(task_dir, rel):
    """The corrected file if there is one, else the original file."""
    corrected = os.path.join(task_dir, "corrected", rel)
    return corrected if os.path.exists(corrected) else os.path.join(task_dir, "original", rel)


def read_cells(path, values):
    """{sheet: {cell: value}}. values=True gives stored results, values=False gives formulas."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=values)
    book = {}
    for name in wb.sheetnames:
        ws = wb[name]
        cells = {}
        if hasattr(ws, "iter_rows"):
            ws.reset_dimensions()
            for row in ws.iter_rows():
                for c in row:
                    v = getattr(c, "value", None)
                    if v is not None:
                        cells[c.coordinate] = plain(v)
        book[name] = cells
    wb.close()
    return book


def plain(v):
    """Array formulas and data tables come back as objects. Turn them into text."""
    if type(v).__name__ == "DataTableFormula":
        return "DATATABLE " + str(getattr(v, "ref", ""))
    return getattr(v, "text", v) if hasattr(v, "text") else v


def graded_cells(answer_position, sheets):
    """Turn "'LBO'!B1:V70,'WACC'!B2:C9" into a set of (sheet, cell)."""
    parts, cur, quoted = [], "", False
    for ch in answer_position:
        if ch == "'":
            quoted = not quoted
        if ch == "," and not quoted:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    out = set()
    for part in (p.strip() for p in parts if p.strip()):
        sheet, rng = part.rsplit("!", 1) if "!" in part else (sheets[0], part)
        sheet, rng = sheet.strip("'").strip(), rng.strip("'").strip()
        match = [s for s in sheets if s.strip().lower() == sheet.lower()]
        if not match:
            continue
        c1, r1, c2, r2 = range_boundaries(rng)
        for col in range(c1, c2 + 1):
            letter = get_column_letter(col)
            out.update((match[0], letter + str(r)) for r in range(r1, r2 + 1))
    return out


# ---------- comparing cells (same rules as the public grader, a little more forgiving on spaces) ----------

def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def clean(v):
    if isinstance(v, (datetime.datetime, datetime.date)):
        return float(to_excel(v))
    if isinstance(v, str):
        t = re.sub(r"\s+", " ", v).strip()
        if not t:
            return None
        try:
            return float(t)
        except ValueError:
            return t
    return v


def same_value(a, b):
    a, b = clean(a), clean(b)
    if a is None and b is None:
        return True
    a = 0 if a is None and is_num(b) else a
    b = 0 if b is None and is_num(a) else b
    if is_num(a) and is_num(b):
        if a == b:
            return True
        if a == 0 or b == 0:
            return abs(a - b) <= TOLERANCE
        return abs(a - b) / max(abs(a), abs(b)) <= TOLERANCE
    return type(a) is type(b) and a == b


def same_formula(a, b):
    def norm(f):
        f = f.replace("$", "").replace(" ", "").upper()
        return "=" + f[2:] if f.startswith("=+") else f
    fa, fb = isinstance(a, str) and a.startswith("="), isinstance(b, str) and b.startswith("=")
    if fa and fb:
        return norm(a) == norm(b)
    if fa or fb:
        return False
    return same_value(a, b)


def is_error(v):
    return isinstance(v, str) and v in ERRORS


# ---------- one workbook family ----------

class Task:
    def __init__(self, folder):
        self.name = os.path.basename(folder)
        with open(pick(folder, "grading.json"), encoding="utf-8") as f:
            p = json.load(f)["verifications"][0]["parameters"]
        with open(os.path.join(folder, "original", "grading.json"), encoding="utf-8") as f:
            p0 = json.load(f)["verifications"][0]["parameters"]
        self.mode = p["mode"]
        self.position = p["answer_position"]
        self.answer = pick(folder, p["gt_path"])
        self.start = pick(folder, p["reference_path"])
        self.original_answer = os.path.join(folder, "original", p0["gt_path"])
        with open(pick(folder, "prompt.md"), encoding="utf-8") as f:
            self.prompt = re.sub(r"\*\*Input File:\*\*.*", "", f.read())   # only the file name differs


def check_family(args):
    name, folders = args
    tasks = [t for t in map(Task, folders) if t.mode == "values"]
    one_answer = len({sha(t.original_answer) for t in tasks}) == 1
    cache = {}

    def load(path):
        key = sha(path)
        if key not in cache:
            cache[key] = (read_cells(path, True), read_cells(path, False))
        return cache[key]

    grades, conflicts = [], []
    for b in tasks:                                   # the grader of task b
        b_val, b_for = load(b.answer)
        s_val, s_for = read_cells(b.start, True), read_cells(b.start, False)
        b.cells = graded_cells(b.position, list(b_val))
        b.start_formulas = s_for
        for a in tasks + [None]:                      # the answer of task a (None = the original answer file)
            a_val, a_for = load(a.answer if a else b.original_answer)
            good = {"changed": 0, "unchanged": 0}
            total = {"changed": 0, "unchanged": 0}
            for sheet, cell in b.cells:
                want, want_f = b_val[sheet].get(cell), b_for[sheet].get(cell)
                had, had_f = s_val.get(sheet, {}).get(cell), s_for.get(sheet, {}).get(cell)
                got, got_f = a_val.get(sheet, {}).get(cell), a_for.get(sheet, {}).get(cell)
                unchanged = same_formula(had_f, want_f) if is_error(had) or is_error(want) else same_value(had, want)
                ok = same_formula(want_f, got_f) if is_error(want) or is_error(got) else same_value(want, got)
                kind = "unchanged" if unchanged else "changed"
                total[kind] += 1
                good[kind] += ok
            passed = (good["changed"] == total["changed"] and
                      good["unchanged"] >= REGRESSION_PASS * total["unchanged"])
            grades.append(dict(workbook=name, answer_from=a.name if a else "ORIGINAL ANSWER", graded_by=b.name,
                               same_prompt="" if a is None else a.prompt == b.prompt, accepted=passed,
                               changed_cells_ok=f"{good['changed']}/{total['changed']}",
                               unchanged_cells_ok=f"{good['unchanged']}/{total['unchanged']}"))

    pairs = bad = bad_num = 0
    for a, b in itertools.combinations(tasks, 2):
        if a.prompt != b.prompt:
            continue
        pairs += 1
        (av, af), (bv, bf) = load(a.answer), load(b.answer)
        found = []
        for sheet, cell in a.cells & b.cells:
            fa, fb = af.get(sheet, {}).get(cell), bf.get(sheet, {}).get(cell)
            va, vb = av.get(sheet, {}).get(cell), bv.get(sheet, {}).get(cell)
            start = a.start_formulas.get(sheet, {}).get(cell)
            if str(fa).startswith("DATATABLE") or str(fb).startswith("DATATABLE"):
                continue
            if same_formula(fa, fb) or same_value(va, vb):
                continue
            if start != b.start_formulas.get(sheet, {}).get(cell):
                continue
            numeric = is_num(clean(va)) or is_num(clean(vb))
            found.append(dict(workbook=name, task_a=a.name, task_b=b.name, cell=f"{sheet}!{cell}",
                              kind="number" if numeric else "text", start=start, a_wants=fa, a_value=va,
                              b_wants=fb, b_value=vb))
        bad += bool(found)
        bad_num += any(x["kind"] == "number" for x in found)
        conflicts += sorted(found, key=lambda x: x["cell"])
    return name, one_answer, [t.name for t in tasks], grades, conflicts, pairs, bad, bad_num


def by_cell(conflicts):
    """One row per cell: what it starts as, and which tasks want which value."""
    cells = {}
    for c in conflicts:
        row = cells.setdefault((c["workbook"], c["cell"]), {"kind": c["kind"], "start": c["start"], "wants": []})
        for task, formula, value in ((c["task_a"], c["a_wants"], c["a_value"]), (c["task_b"], c["b_wants"], c["b_value"])):
            for group in row["wants"]:
                if same_value(group["value"], value):
                    break
            else:
                group = {"value": value, "formula": formula, "tasks": set()}
                row["wants"].append(group)
            group["tasks"].add(task.rsplit("_", 1)[1])
    widest = max(len(r["wants"]) for r in cells.values())
    out = []
    for (workbook, cell), r in sorted(cells.items()):
        groups = sorted(r["wants"], key=lambda g: -len(g["tasks"]))
        line = dict(workbook=workbook, cell=cell, kind=r["kind"], starting_cell=r["start"], different_values=len(groups))
        for n in range(widest):
            g = groups[n] if n < len(groups) else None
            line[f"answer_{n + 1}_tasks"] = "task " + ", ".join(sorted(g["tasks"])) if g else ""
            line[f"answer_{n + 1}_value"] = g["value"] if g else ""
            line[f"answer_{n + 1}_formula"] = g["formula"] if g else ""
        out.append(line)
    return out


def main():
    repo = sys.argv[1] if len(sys.argv) > 1 else "Custodes"
    root = os.path.join(repo, "tasks", "spreadsheetbench2")
    families = defaultdict(list)
    for d in sorted(os.listdir(root)):
        if d.startswith("debugging-"):
            families[d.rsplit("_", 1)[0]].append(os.path.join(root, d))

    all_grades, all_conflicts, totals = [], [], [0, 0, 0]
    with ProcessPoolExecutor(WORKERS) as ex:
        for name, one, tasks, grades, conflicts, pairs, bad, bad_num in ex.map(check_family, families.items()):
            own = [g for g in grades if g["answer_from"] == g["graded_by"]]
            sib = [g for g in grades if g["answer_from"] not in (g["graded_by"], "ORIGINAL ANSWER")]
            same = [g for g in sib if g["same_prompt"]]
            print(f"{name}: one shared answer at the start: {one} | own answer accepted {sum(g['accepted'] for g in own)}/{len(own)}"
                  f" | sibling answer accepted {sum(g['accepted'] for g in sib)}/{len(sib)}"
                  f" (same prompt {sum(g['accepted'] for g in same)}/{len(same)})"
                  f" | same-prompt pairs in conflict {bad}/{pairs}, on a number {bad_num}/{pairs}", flush=True)
            all_grades += grades
            all_conflicts += conflicts
            totals = [x + y for x, y in zip(totals, (pairs, bad, bad_num))]

    sib = [g for g in all_grades if g["answer_from"] not in (g["graded_by"], "ORIGINAL ANSWER")]
    same = [g for g in sib if g["same_prompt"]]
    orig = [g for g in all_grades if g["answer_from"] == "ORIGINAL ANSWER"]
    print("\nTOTAL")
    print(f"  sibling answer accepted: {sum(g['accepted'] for g in sib)}/{len(sib)}")
    print(f"  sibling answer accepted, same prompt: {sum(g['accepted'] for g in same)}/{len(same)}")
    print(f"  original answer accepted: {sum(g['accepted'] for g in orig)}/{len(orig)}")
    print(f"  same-prompt pairs with a hard conflict: {totals[1]}/{totals[0]}  (on a number: {totals[2]}/{totals[0]})")
    accepted = {(g["answer_from"], g["graded_by"]): g["accepted"] for g in all_grades}
    in_conflict = {(c["task_a"], c["task_b"]) for c in all_conflicts}
    print(f"    of these, each grader rejects the other task's answer: {sum(not accepted[a, b] and not accepted[b, a] for a, b in in_conflict)}")
    print(f"  tasks in at least one hard conflict: {len({t for c in all_conflicts for t in (c['task_a'], c['task_b'])})}")

    for fname, data in (("cross_grading.csv", all_grades), ("conflict_cells.csv", by_cell(all_conflicts))):
        with open(fname, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(data[0]))
            w.writeheader()
            # a leading quote keeps Excel from running the formulas in the list
            w.writerows({k: ("'" + v if isinstance(v, str) and v and v[0] in "=+-@" else v) for k, v in r.items()} for r in data)
    print("  wrote cross_grading.csv and conflict_cells.csv")


if __name__ == "__main__":
    main()

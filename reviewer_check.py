"""
Compare the corrected answer files in Halluminate/Custodes with SpreadsheetBench 2 Verified.

SpreadsheetBench 2 Verified (December 2026) is the version of the benchmark that people reviewed task by task.
It starts from the same workbooks, so it can be used as a reference.

Part 1: conflict cells
    sibling_check.py finds cells where two tasks of the same workbook want different answers.
    This part looks up which answer the reviewed version has.

Part 2: all changes
    It lists every change that Custodes or the reviewed version made to an answer file, and where each change is found.
    The same change copied along a row or column, or repeated in sibling tasks, is counted once.

It only reads files. It does not recalculate a workbook.

Usage
-----
    python reviewer_check.py Custodes verified/spreadsheetbench-v2-verified
"""
import csv
import json
import os
import re
import sys
from collections import Counter, defaultdict
from concurrent.futures import ProcessPoolExecutor

from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

from sibling_check import WORKERS, Task, graded_cells, is_error, read_cells, same_formula, same_value, sha

CATEGORIES = {"debugging": "Debugging", "financial-model": "Financial_Model", "template": "Template"}
REFERENCE = re.compile(r"(?<![A-Za-z_.])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\d(A-Za-z_])")


# ---------- small helpers ----------

def no_prefix(f):
    """Excel writes newer functions as _xlfn.NAME. It is the same function."""
    return re.sub(r"_xlfn\.|_xlws\.", "", f, flags=re.I) if isinstance(f, str) else f


def same_cell(a, b):
    """a and b are (formula, value). A cell that only shows an error is not the same as one that works."""
    return same_formula(no_prefix(a[0]), no_prefix(b[0])) and is_error(a[1]) == is_error(b[1])


def is_change(new, old):
    """The formula or constant is different, and the result is different too."""
    return not same_cell(new, old) and not same_value(new[1], old[1])


def same_answer(a, b, old):
    """Two answers agree if the cell is the same, or if both changed it and the result is the same."""
    return same_cell(a, b) or (is_change(a, old) and is_change(b, old) and same_value(a[1], b[1]))


def shape(f, cell):
    """The formula relative to its own cell, so the same formula copied along a row looks the same."""
    if not (isinstance(f, str) and f.startswith("=")):
        return "typed value, row " + re.sub("[A-Z]", "", cell)
    col, row = re.match(r"([A-Z]+)(\d+)", cell).groups()

    def move(m):
        try:
            c = column_index_from_string(m.group(2))
        except ValueError:
            return m.group(0)
        c = f"C{c}" if m.group(1) else f"C[{c - column_index_from_string(col)}]"
        return c + (f"R{m.group(4)}" if m.group(3) else f"R[{int(m.group(4)) - int(row)}]")
    return REFERENCE.sub(move, no_prefix(f).upper()).replace(" ", "")


def data_table_cells(book):
    """Results inside a data table depend on the program that saved the file, so they are left out."""
    out = set()
    for sheet, cells in book.items():
        for cell, f in cells.items():
            if isinstance(f, str) and f.startswith("DATATABLE ") and ":" in f:
                c1, r1, c2, r2 = range_boundaries(f.split(" ", 1)[1])
                out.update((sheet, get_column_letter(c) + str(r)) for c in range(c1, c2 + 1) for r in range(r1, r2 + 1))
            elif isinstance(f, str) and re.match(r"=\{?\+?(TABLE|MULTIPLE\.OPERATIONS)\(", f.upper()):
                out.add((sheet, cell))
    return out


class Book:
    def __init__(self, path):
        self.formulas, self.values = read_cells(path, False), read_cells(path, True)
        self.tables = data_table_cells(self.formulas)

    def __getitem__(self, key):
        sheet, cell = key
        return self.formulas.get(sheet, {}).get(cell), self.values.get(sheet, {}).get(cell)


def short(tasks):
    return ", ".join(t.name.rsplit("_", 1)[1] for t in tasks)


# ---------- one workbook ----------

def check_workbook(args):
    folders, reviewed_path, in_reviewed = args
    tasks = [t for t in map(Task, folders) if t.mode == "values"]
    if not tasks:
        return None
    old, reviewed = Book(tasks[0].original_answer), Book(reviewed_path)
    skip = old.tables | reviewed.tables
    for t in tasks:
        t.book = Book(t.answer)
        t.cells = graded_cells(t.position, list(t.book.values))
        skip |= t.book.tables
    name = tasks[0].name.rsplit("_", 1)[0] if len(folders) > 1 else tasks[0].name

    # Part 1: only debugging tasks with the same workbook and the same prompt
    conflicts, compared = [], []
    if name.startswith("debugging"):
        prompt = Counter(t.prompt for t in tasks).most_common(1)[0][0]
        compared = [t for t in tasks if t.prompt == prompt]
        for t in compared:
            t.start_formulas = read_cells(t.start, False)
        for key in sorted(set().union(*(t.cells for t in compared)) - skip):
            graded = [t for t in compared if key in t.cells]
            answers = [(t, t.book[key]) for t in graded]
            if all(same_cell(a, answers[0][1]) for _, a in answers):
                continue
            start = {t.name: t.start_formulas.get(key[0], {}).get(key[1]) for t in graded}
            if not any(not same_formula(a[0], b[0]) and not same_value(a[1], b[1]) and start[s.name] == start[t.name]
                       for n, (s, a) in enumerate(answers) for t, b in answers[n + 1:]):
                continue
            agree = [t for t, a in answers if same_answer(a, reviewed[key], old[key])]
            if not is_change(reviewed[key], old[key]):
                found = "original answer"
            else:
                found = "a fix that some Custodes tasks have" if agree else "another fix"
            conflicts.append(dict(workbook=name, cell="!".join(key), reviewed_version_has=found,
                                  original_value=old[key][1], reviewed_value=reviewed[key][1],
                                  original_formula=old[key][0], reviewed_formula=reviewed[key][0],
                                  tasks_with_reviewed_answer=short(agree),
                                  tasks_with_other_answer=short([t for t in graded if t not in agree])))

    # Part 2: only tasks that are in both versions
    both = [t for t in tasks if t.name in in_reviewed]
    groups = defaultdict(lambda: dict(cells=[], tasks=set(), verdicts=Counter()))
    for key in set().union(*(t.cells for t in both)) - skip if both else ():
        graded = [t for t in both if key in t.cells]
        rev_changed = is_change(reviewed[key], old[key])
        found_in = []
        for t in graded:
            if not is_change(t.book[key], old[key]):
                continue
            if same_answer(t.book[key], reviewed[key], old[key]):
                verdict = "same"
                found_in.append(t)
            else:
                verdict = "different" if rev_changed else "kept original"
            g = groups["custodes", key[0], shape(old[key][0], key[1]), shape(t.book[key][0], key[1])]
            g["cells"].append((key, old[key], t.book[key]))
            g["tasks"].add(t.name)
            g["verdicts"][verdict] += 1
        if rev_changed:
            g = groups["reviewed", key[0], shape(old[key][0], key[1]), shape(reviewed[key][0], key[1])]
            g["cells"].append((key, old[key], reviewed[key]))
            g["tasks"].update(t.name for t in found_in)
            g["verdicts"]["in Custodes" if found_in else "not in Custodes"] += 1

    changes = []
    for (side, sheet, _, _), g in groups.items():
        cells = sorted({"!".join(k) for k, _, _ in g["cells"]})
        key, before, after = min(g["cells"], key=lambda x: (len(x[0][1]), x[0][1]))
        changes.append(dict(workbook=name, changed_by="Custodes" if side == "custodes" else "reviewed version",
                            first_cell="!".join(key), cells=len(cells),
                            other_side="in Custodes" if g["verdicts"]["in Custodes"] else g["verdicts"].most_common(1)[0][0],
                            formula_before=before[0], formula_after=after[0], value_before=before[1], value_after=after[1],
                            custodes_tasks=", ".join(sorted(t.rsplit("-", 1)[1] for t in g["tasks"]))))
    return name, [t.name for t in compared], conflicts, len(both), sorted(changes, key=lambda c: (c["changed_by"], c["first_cell"]))


# ---------- all workbooks ----------

def save(path, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]))
        w.writeheader()
        # a leading quote keeps Excel from running the formulas in the list
        w.writerows({k: ("'" + v if isinstance(v, str) and v and v[0] in "=+-@" else v) for k, v in r.items()} for r in rows)


def main():
    repo = sys.argv[1] if len(sys.argv) > 1 else "Custodes"
    verified = sys.argv[2] if len(sys.argv) > 2 else "verified/spreadsheetbench-v2-verified"
    root = os.path.join(repo, "tasks", "spreadsheetbench2")

    reviewed = {}                                                   # task name -> reviewed answer file
    for prefix, folder in CATEGORIES.items():
        with open(os.path.join(verified, folder, "dataset.json"), encoding="utf-8") as f:
            for r in json.load(f):
                reviewed[f"{prefix}-{r['id']}"] = os.path.join(verified, folder, r["golden_response_path"])

    workbooks = defaultdict(list)                                   # tasks that had the same answer file at the start
    for d in sorted(os.listdir(root)):
        if d.rsplit("-", 1)[0] in CATEGORIES:
            folder = os.path.join(root, d)
            workbooks[sha(Task(folder).original_answer)].append(folder)
    jobs = []
    for folders in workbooks.values():
        names = [os.path.basename(f) for f in folders]
        paths = {reviewed[n] for n in names if n in reviewed}
        if len(paths) > 1:
            sys.exit(f"{names[0]}: the reviewed version has more than one answer file for this workbook")
        if paths:
            jobs.append((folders, paths.pop(), {n for n in names if n in reviewed}))
    print(f"workbooks in both versions: {len(jobs)}, each has one answer file in the reviewed version", flush=True)

    conflicts, compared, in_both, changes = [], 0, 0, []
    with ProcessPoolExecutor(WORKERS) as ex:
        for n, result in enumerate(ex.map(check_workbook, jobs), 1):
            if result:
                compared += len(result[1])
                conflicts += result[2]
                in_both += result[3]
                changes += result[4]
            if n % 10 == 0 or n == len(jobs):
                print(f"  {n}/{len(jobs)} workbooks done", flush=True)

    found = Counter(c["reviewed_version_has"] for c in conflicts)
    behind = {(c["workbook"], t) for c in conflicts if c["reviewed_version_has"] == "a fix that some Custodes tasks have"
              for t in c["tasks_with_other_answer"].split(", ") if t}
    print("\nPART 1: conflict cells in the debugging tasks")
    print(f"  conflict cells: {len(conflicts)}")
    for k in ("a fix that some Custodes tasks have", "original answer", "another fix"):
        print(f"    reviewed version has {k}: {found[k]}")
    print(f"  tasks that still want an old answer in these cells: {len(behind)} of {compared}")

    ours = [c for c in changes if c["changed_by"] == "Custodes"]
    theirs = [c for c in changes if c["changed_by"] != "Custodes"]
    side = Counter(c["other_side"] for c in ours)
    print(f"\nPART 2: changes to the answer files, {in_both} tasks that are in both versions")
    print(f"  changes in Custodes: {len(ours)}")
    for k, text in (("same", "the reviewed version has the same change"), ("kept original", "the reviewed version kept the original"),
                    ("different", "the reviewed version has a different change")):
        print(f"    {text}: {side[k]} ({100 * side[k] / len(ours):.0f}%)")
    print(f"  changes in the reviewed version: {len(theirs)}")
    print(f"    also in at least one Custodes task: {sum(c['other_side'] == 'in Custodes' for c in theirs)}")

    save("reviewed_conflicts.csv", conflicts)
    save("changes.csv", changes)
    print("\nwrote reviewed_conflicts.csv and changes.csv")


if __name__ == "__main__":
    main()

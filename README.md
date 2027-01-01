# Custodes sibling check

Checks whether benchmark tasks made from the same workbook, with the same prompt, also want the same right answer.

I ran it on the corrected SpreadsheetBench 2 tasks in [Halluminate/Custodes](https://github.com/Halluminate/Custodes) (commit ffb7c10). I then compared the result with [SpreadsheetBench 2 Verified](https://spreadsheetbench.github.io/blog/spreadsheetbench-2-verified/), where about 20 people reviewed the benchmark task by task.

## Results

### 1. Tasks from the same workbook want different answers

The 100 debugging tasks are made from 10 workbooks. Each task has a different seeded error, but the finished workbook should be the same. In the original benchmark, the 10 tasks of a workbook share one answer file. In Custodes, most of them now have their own.

| | |
|---|---|
| Pairs of tasks with the same workbook and the same prompt | 204 |
| Pairs that want different answers for the same cell | 146 (72%) |
| Of these 146, pairs where each grader rejects the other task's answer | 127 |

### 2. The right fix is usually already there

These pairs disagree on 174 cells. I looked up each cell in the reviewed version, which has one answer file per workbook.

| The reviewed version has | Cells |
|---|---|
| a fix that some Custodes tasks already have | 150 |
| the original answer | 18 |
| another fix | 6 |

So most fixes look right, but they did not reach every task of the workbook. 52 of the 69 compared tasks still want an old answer in at least one of these cells.

### 3. All changes to the answer files

For the 226 tasks that are in both versions:

| Changes in Custodes | 167 |
|---|---|
| The reviewed version has the same change | 117 (70%) |
| The reviewed version kept the original | 47 (28%) |
| The reviewed version has a different change | 3 (2%) |

The reviewed version has 459 changes. 104 of them are also in at least one Custodes task.

## Examples

| Cell | Some tasks want | Other tasks want | Reviewed version |
|---|---|---|---|
| debugging-08, EBT, `Operating Model + DCF!F28` | 52.55 (task 01) | 91.74 (tasks 05 to 10) | 52.55 |
| debugging-02, cash purchase value, `Synergies!Q17` | 8,194.88 (tasks 06, 07, 08, 10) | 32,779.50 (tasks 01, 05, 09) | 8,194.88 |
| debugging-07, vitamins revenue 2022, `Margin Analysis!C22` | 5,862,000 (tasks 08, 10) | 5,682,000 (tasks 01, 03, 05, 06, 07) | 5,862,000 |

In the first example, all of these tasks start with `=F20-F26`. Task 01 wants `=F20-F23-F26`, which also takes off the interest expense.

## Suggested check

If two tasks have the same workbook and the same prompt, their answer files should agree on every cell that both graders check.

Without this, one of the two graders will reject a good answer.

## How to run

```bash
pip install -r requirements.txt

git clone --depth 1 --filter=blob:none --sparse https://github.com/Halluminate/Custodes
git -C Custodes sparse-checkout set tasks/spreadsheetbench2
python sibling_check.py Custodes

curl -L -o verified.zip https://huggingface.co/datasets/KAKA22/SpreadsheetBench-v2/resolve/main/spreadsheetbench-v2-verified.zip
python -m zipfile -e verified.zip verified
python reviewer_check.py Custodes verified/spreadsheetbench-v2-verified
```

Each script takes about 5 to 10 minutes. No API key is needed.

## Files

| File | What it has |
|---|---|
| `sibling_check.py` | Finds cells where two tasks of the same workbook want different answers |
| `reviewer_check.py` | Compares the answer files with the reviewed version |
| `conflict_cells.csv` | The 174 cells, and which task wants which answer |
| `cross_grading.csv` | Every answer file graded by the grader of every sibling task |
| `reviewed_conflicts.csv` | The same 174 cells, with the answer of the reviewed version |
| `changes.csv` | Every change in Custodes and in the reviewed version |

## Method

- Two tasks are compared only if they have the same workbook and the same prompt. Only the input file name may differ.
- A cell is a conflict if both graders check it, it starts the same in both tasks, and the two answer files have a different formula and a different value.
- Numbers within 1 percent count as equal, as in the public grader.
- The same change copied along a row or column, or repeated in sibling tasks, is counted once.
- Results inside Excel data tables are left out, because they depend on the program that saved the file.

## Limits

- Only tasks graded on cell values are included. In the debugging group that is 79 of 100.
- The grader code of Custodes is not in the repo, so I followed the rules of the public SpreadsheetBench 2 grader.
- The scripts use the values stored in the files. They do not recalculate the workbooks.
- The reviewed version is a reference, not a proof. It came out after Custodes, and I do not know if the reviewers had seen it.
- Some fix notes in Custodes mention a sibling task, so some fixes were already shared on purpose.

## Data

The workbooks belong to SpreadsheetBench 2 and Custodes. They are not copied here.

# Build an agent to find silent Excel errors with Gemini 4 Hydrogen

This independent write-up is intended for personal study and non-commercial use only.

Northstar Retail’s Q4 budget says it has **$43,700 left**. The formulas run and the totals look plausible. Repair three cells, however, and the same business is **$24,100 over budget**. This guide follows the money back to those cells. You can practice on the author’s actual four-sheet workbook with Python and a simulated model response.

Based on Khalid Abdelaty’s DataCamp tutorial, published November 16, 2026. All linked sources were accessed November 30, 2026. [Original article](https://www.datacamp.com/tutorial/gemini-4-hydrogen-api) · [Author’s project](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api)

## 1. Why a working formula can give the wrong answer

Suppose a supplier pays a rebate when purchases **reach** $120,000. Excel can calculate both `spend > threshold` and `spend >= threshold`. Only the second comparison includes a customer who spent exactly $120,000. At a 4% rate, that one character is worth $4,800. An Excel error scan would find nothing wrong with either formula.

An **agent** here is a language model that chooses what to inspect next and can request a small set of Python functions, called **tools**. Give it this job when an unexpected number has several plausible causes across worksheets and you have written rules to check its explanation. For a known, recurring calculation, a direct test of the rule is simpler. If the supplier contract leaves “qualifying spend” undefined, the next step is to ask the contract owner. More model reasoning cannot settle the policy.

### Follow one dollar through the workbook

| Worksheet | What to look for |
| --- | --- |
| `Transactions` | Q3 purchase records. Adding the amounts for vendor ParcelPoint gives $120,000. |
| `Assumptions` | The contract terms. Row 11 gives ParcelPoint’s $120,000 threshold and 4% rate. The written rules also identify exceptions, including a fixed-price lease. |
| `Forecast` | The calculation. Row 20 brings spend, threshold and rate together. Cell E20 calculates the rebate. |
| `Summary` | The decision. Rebates reduce net spend. B17 gives remaining budget and B18 turns its sign into a status. |

Read `Forecast!E20` as “column E, row 20 on the Forecast sheet.” Here is how the three repairs change **remaining budget**, starting from the working file. You can check the signs by asking whether each repair increases or decreases net spending. [Working workbook](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/northstar_q4_budget.xlsx) · [Workbook rules and construction](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/build_workbook.py)

| Cell | Repair | Change in remaining budget |
| --- | --- | ---: |
| `Summary!B13` | Extend the sum through B11 to include payment processing. | −$93,600 |
| `Forecast!D14` | Use Technology’s 4% growth assumption for cloud hosting. The old reference used Marketing’s 18%. | +$21,000 |
| `Forecast!E20` | Include a vendor that reaches its threshold exactly. | +$4,800 |

The numbers reconcile to $43,700 − $93,600 + $21,000 + $4,800 = **−$24,100**. Two other cells look unusual for good reason. A lease with zero growth (`Forecast!E6`) and advertising capped at $165,000 (`Forecast!E8`) both follow written rules. Copying the formula from a neighboring row into either cell would introduce a new error. [Recorded proposals and results](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/evidence/run_20261113T132136Z.json)

## 2. Build the investigation one step at a time

The **harness** is the Python program around the model. It controls which tools can run and what they can change. The **evaluator** is a separate program that computes expected answers from transactions and rules. It can catch a wrong answer even if the model explains it persuasively.

```mermaid
flowchart TD
    A["Working workbook + question"] --> B["Gemini inventories the file and suggests suspects"]
    B --> C["Python reads exact cells and follows references"]
    C -->|Evidence| B
    B --> D["Python tries a proposed formula on a temporary copy"]
    D -->|Calculation result| B
    B --> E["Record tested proposals and freeze the list"]
    E --> F["Apply proposals to a fresh workbook copy"]
    F --> G["Compare recalculated outputs with independent rules"]
    H["Scenarios withheld from Gemini"] --> G
    G --> I["Give the reviewer changed cells and test results"]
```

| Step | Input | What you do and what comes out |
| --- | --- | --- |
| 1. Prepare the case | Working `.xlsx`, written rules, important output cells | Identify the decision to check, such as `Summary!B18`. Give the agent access to the working file. Keep the known-correct workbook and the evaluator’s scenarios outside its tools. |
| 2. Ask for an inventory, then a diagnosis | Workbook bytes and an opening question, followed by a question about the rules | First ask which sheets and outputs the model can see. In a second turn, ask which numbers conflict with the rules. Keep tools disabled for both turns. The model can form a lead from a **cached value**, the possibly outdated result saved when the file was last calculated. |
| 3. Gather evidence | A sheet and range for `inspect_cells`, or a cell for `trace_dependencies` | Inspection returns formula text and saved values. A **dependency** is a cell that another formula uses. Tracing `Forecast!E20` leads back to spend, threshold and rate. The original tool caps each inspection at 120 cells. |
| 4. Try a repair | A cell, its old formula and one proposed replacement | `test_formula_patch` recalculates a copy and reports its outputs. A formula can pass this check and still violate the contract. Python restricts edits to eligible formula cells and protects the two valid exceptions. |
| 5. Record and apply | The exact candidate that passed the trial | `submit_repair` records it. After the investigation, freeze the list. Apply it to a fresh copy only if each old formula still matches what the agent inspected. Compare the copy with the original for unexpected edits. |
| 6. Grade the result | Repaired copy, changed inputs, independent rules | Recalculate the summary for each scenario and compare with the expected numbers. A passing report shows which cells changed and whether each scenario passed. Have the workbook owner review the business meaning. |

**Function calling** is how a model asks Python to run a named tool with arguments. For example, Gemini asks to inspect `Forecast!B20:E20`, Python validates the range and returns the cells, and Gemini chooses its next step. In the Interactions API (Google’s interface for multi-turn requests), Python pairs each tool result with its call ID and uses `previous_interaction_id` to continue the conversation. The author’s dispatcher sends the tool definitions and system instructions again on each turn. It treats text found in workbook cells as data. [Author’s tool implementations](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/tools.py) · [Google function calling](https://aistudio.google.com/docs/function-calling) · [Interactions API](https://aistudio.google.com/docs/interactions-overview)

## 3. Hand Gemini the four-sheet workbook

Use the working file named `northstar_q4_budget.xlsx` in the project root. The `evaluation/` folder holds the answer key. The `evidence/` folder contains a completed run. Only the working file belongs in the opening message. Sending that message to Google would transmit the workbook’s contents, so use the public practice file for this exercise.

### Set up the offline lab

In Windows PowerShell, start in a folder where you can create a new directory. Install Git and uv if needed. **uv** is a tool for installing Python and creating an isolated environment for a project. These setup commands download the public project and any missing packages. After setup, the three lab scripts run locally without a key, Excel or LibreOffice. The commit ID pins the workbook and the calculation code to a specific revision. [uv installation](https://docs.astral.sh/uv/getting-started/installation/) · [uv Python environments](https://docs.astral.sh/uv/pip/environments/)

```powershell
git clone https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api.git northstar-study
Set-Location northstar-study
git checkout --detach 463770cbd3fd8aff7d95470956abb02ab7c80dc6
uv venv --python 3.12.14 .venv
uv pip install --python .\.venv\Scripts\python.exe openpyxl==3.1.5 et-xmlfile==2.0.0
```

### Prepare the opening message locally

Save the following as `handoff.py` beside the workbook. **Base64** is a reversible way to put the workbook’s bytes in a text field. The **MIME type** tells the receiving API that those bytes represent an Excel workbook. A path like `C:\Budgets\Q4.xlsx` by itself would give a remote service only the name of a file on your computer.

```python
import base64
from pathlib import Path

from openpyxl import load_workbook

WORKING = Path("northstar_q4_budget.xlsx")


def workbook_input(path):
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return [
        {"type": "text", "text": "Which sheets and budget outputs can you identify?"},
        {
            "type": "document",
            "mime_type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "data": encoded,
        },
    ]


if __name__ == "__main__":
    book = load_workbook(WORKING, read_only=True)
    print("Local tabs:", ", ".join(book.sheetnames))
    book.close()
    document = workbook_input(WORKING)[1]
    decoded = base64.b64decode(document["data"], validate=True)
    if decoded != WORKING.read_bytes():
        raise ValueError("Workbook bytes changed during encoding")
    print(f"{len(decoded):,} workbook bytes; {len(document['data']):,} Base64 characters")
```

```powershell
.\.venv\Scripts\python.exe handoff.py
```

```text
Local tabs: Summary, Forecast, Assumptions, Transactions
13,573 workbook bytes; 18,100 Base64 characters
```

At this point you have prepared the exact kind of message the author sent. For a **live** first turn, the author used the `google-genai==3.3.0` Python SDK (Google’s client library) and an AI Studio API key. The connection point is shown below for reference. Calling this function sends the file and can incur a charge. The offline lab never calls it.

```python
def ask_gemini_for_inventory():
    import os
    from google import genai
    from handoff import WORKING, workbook_input

    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
    reply = client.interactions.create(
        model="gemini-4-hydrogen",
        input=workbook_input(WORKING),
    )
    return reply.output_text
```

**What reaches the model?** In the November 16 article, Gemini reported no visible formulas, yet described some data beyond the first tab. The author could not establish exactly what Google had parsed. Google announced expanded spreadsheet processing on November 18. Its current Gemini 4 documentation lists sheet names, values and formulas across tabs by default. For your own run, compare the model’s inventory with local sheet names and the exact formula from `inspect_cells`. The byte check above verifies packaging only. [Article’s upload observation](https://www.datacamp.com/tutorial/gemini-4-hydrogen-api) · [Google release notes](https://aistudio.google.com/docs/changelog#11-18-2026) · [Google’s spreadsheet input defaults](https://aistudio.google.com/docs/document-processing#office-documents)

## 4. Work one repair by hand, then run it

**Does ParcelPoint earn its rebate?** In `Forecast!B20:E20`, the four cells mean spend, threshold, rate and rebate. The inputs are $120,000, $120,000 and 4%. The saved formula asks whether spending **exceeds** the threshold and returns $0. The contract pays at equality, so the expected rebate is $120,000 × 0.04 = **$4,800**.

Save this original teaching script as `study_rebate.py` in the same folder. The **mock** is a function that returns a fixed proposal in place of a model response. It lets you practice inspection, a restricted edit and verification without using Gemini. The author’s `formula_engine.py` reads the real workbook and calculates the affected formulas. The three example answers are supplied independently from the contract. The lab changes only in-memory copies. [Author’s calculation engine](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/formula_engine.py) · [How openpyxl handles formulas](https://openpyxl.readthedocs.io/en/stable/simple_formulae.html)

```python
import argparse

from formula_engine import Workbook

TARGET = ("Forecast", "E20")


def mock_model(use_shortcut):
    condition = "B20>C20-1" if use_shortcut else "B20>=C20"
    return TARGET, "=IF(B20>C20,B20*D20,0)", f"=IF({condition},B20*D20,0)"


def run(use_shortcut):
    source = Workbook.from_xlsx("northstar_q4_budget.xlsx")
    target, old_formula, candidate = mock_model(use_shortcut)
    if target != TARGET or source.raw(*target) != old_formula:
        raise ValueError("Unexpected target or original formula")

    print(f"Original rebate: {source.value(*target):,.2f}")
    print(f"Candidate: {candidate}")
    trial = source.copy()
    trial.set(*target, candidate)

    # Each row gives a threshold, a rate and an independently expected rebate.
    cases = [
        ("At threshold", 120_000, 0.04, 4_800),
        ("Fifty cents short", 120_000.50, 0.04, 0),
        ("New contract rate", 119_000, 0.025, 3_000),
    ]
    passed = True
    for name, threshold, rate, expected in cases:
        case = trial.copy()
        case.set("Assumptions", "B11", threshold)
        case.set("Assumptions", "C11", rate)
        actual = round(case.value(*target), 2)
        verdict = "PASS" if actual == expected else "FAIL"
        print(f"{verdict} {name}: got {actual:,.2f}, expected {expected:,.2f}")
        if actual != expected:
            passed = False
    return 0 if passed else 1


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--shortcut", action="store_true")
    raise SystemExit(run(parser.parse_args().shortcut))
```

```powershell
.\.venv\Scripts\python.exe study_rebate.py
```

```text
Original rebate: 0.00
Candidate: =IF(B20>=C20,B20*D20,0)
PASS At threshold: got 4,800.00, expected 4,800.00
PASS Fifty cents short: got 0.00, expected 0.00
PASS New contract rate: got 3,000.00, expected 3,000.00
```

The last two tests change the actual contract inputs on `Assumptions`. With a $120,000.50 threshold, $120,000 of purchases qualifies for $0. With a $119,000 threshold and a 2.5% rate, the same purchases qualify for $3,000. A formula that always returns $4,800 would pass the first row and fail the other two.

### Try a convincing mistake

Someone suggests subtracting a dollar from the threshold and keeping the strict `>` comparison. Run the same test against that proposal.

```powershell
.\.venv\Scripts\python.exe study_rebate.py --shortcut
```

The equality and new-rate checks pass. The middle line is `FAIL Fifty cents short: got 4,800.00, expected 0.00`, and the program exits with code 1. The shortcut compares $120,000 with $119,999.50 and grants the rebate early. Replace the shortcut with `B20>=C20`; rerunning without `--shortcut` exercises that fix. In a real audit, preserve the failing case for the next time someone edits the formula.

### Replay the whole budget offline

To see how a one-cell repair becomes a verified workbook, save this as `replay.py` next to the other scripts. It applies the **three recorded proposals** to an in-memory copy, then runs the author’s independent scoring functions against all seven scenarios. The model cannot revise its answers during this replay.

```python
import json
from pathlib import Path

from evaluator import HIDDEN_SCENARIOS, compare
from formula_engine import Workbook

log = Path("evidence/run_20261113T132136Z.json")
record = json.loads(log.read_text(encoding="utf-8"))
working = Workbook.from_xlsx("northstar_q4_budget.xlsx")
repaired = working.copy()
for patch in record["frozen_proposals"]["proposals"]:
    target = (patch["sheet"], patch["cell"])
    if repaired.raw(*target) != patch["original_formula"]:
        raise ValueError(f"Original formula differs at {target}")
    repaired.set(*target, patch["replacement_formula"])

for name, book in [("Before", working), ("After", repaired)]:
    print(f"{name}: {book.value('Summary', 'B17'):,.0f} ({book.value('Summary', 'B18')})")

failures = [name for name, changes in HIDDEN_SCENARIOS.items()
            if not compare(repaired, changes)["passed"]]
print(f"Passed {len(HIDDEN_SCENARIOS) - len(failures)} of {len(HIDDEN_SCENARIOS)} scenarios")
if failures:
    raise SystemExit(", ".join(failures))
```

```powershell
.\.venv\Scripts\python.exe replay.py
```

```text
Before: 43,700 (Within budget)
After: -24,100 (Over budget)
Passed 7 of 7 scenarios
```

To inspect a saved example, open the author’s repaired workbook in `evidence/`. For a fresh investigation, `agent.py` manages Gemini’s turns, `tools.py` defines what each turn may do, and `evaluator.py` applies the frozen proposals to a new file and also cross-checks recalculation with LibreOffice. [Author’s repaired workbook](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/evidence/northstar_repaired.xlsx) · [Full evaluator](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/evaluator.py)

**If you choose to run the live agent later**, first approve sending the file and any API charges. The author’s program reads `GEMINI_API_KEY=your-key` from a local `.env` file in the project root. Install the full dependencies with `uv pip install --python .\.venv\Scripts\python.exe -r requirements.txt`, and make LibreOffice’s `soffice` command available on your path. The live entry point is `.\.venv\Scripts\python.exe agent.py`. Its run log includes the tool requests, proposals and evaluation. [Author’s live setup](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/README.md)

## 5. How Codex can help you build it

Open the project folder in Codex. Give it the working file’s path, the rule you care about and an observable result. Codex can read the project, implement a tool, run a test and use a failure message to revise the code. That is how it can “learn” your task during development. No model training is involved in this workflow. For a rule you want future sessions to follow, record it in the project’s `AGENTS.md` and put a runnable example in a test. Codex reads project instructions when it starts. [OpenAI project instructions guide](https://learn.chatgpt.com/docs/agent-configuration/agents-md)

After setup, try giving Codex this task.

> Work in this Northstar study folder. Trace ParcelPoint’s rebate from its transaction rows to Forecast!E20. Show the old formula, the contract rule and the smallest proposed change. Run study_rebate.py with and without --shortcut and explain the differing row. Work on copies, use the local mock, and ask me before sending a workbook or making any paid API call.

You should receive a trace, a proposed edit and observed test output you can check against section 4. If you later use Codex as the **investigator** in place of Gemini, give it an isolated workspace with the working file, written rules and approved tools. Keep the reference workbook, old run logs and evaluator outside its accessible files. Freeze its proposed edits and grade them separately. The results below belong to the recorded Gemini run and its offline replay.

## 6. What the evidence supports

| Label | What happened | What you can conclude |
| --- | --- | --- |
| Author reported | The live Gemini run identified all three planted mistakes, proposed three repairs and left both protected formulas alone. Nine API turns took 98.5 seconds, at an estimated paid cost of about $0.20. | One fictional workbook, with several clues already visible in its saved values. Its success rate and cost do not predict results on your files. [Recorded run](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/evidence/run_20261113T132136Z.json) |
| I ran this | Loaded the working workbook, listed its four tabs, and decoded the prepared message back into the original 13,573 bytes. Ran the rebate mock and the deliberately faulty shortcut. | Packaging succeeded locally. The correct candidate passed 3/3 checks. The shortcut failed the fifty-cent case. |
| I ran this | Replayed the three frozen repairs using the project’s Python calculation engine and evaluator. Compared the published working and repaired files by cell content and number format. | The corrected result was −$24,100 and 7/7 scenarios passed. Only the three target cells changed content. Sheet order and number formats matched. |
| I ran this | Recalculated both published files in desktop Excel 16.0 (build 20625), opened read-only. Then raised the repaired file’s rebate threshold to $120,000.50 in memory and recalculated again. | Excel confirmed +$43,700 before repair and −$24,100 after. With the higher threshold, the rebate fell from $4,800 to $0, taking remaining budget to −$28,900. Both files retained their original bytes. |
| Not tested | A new Gemini request, the server’s current view of an uploaded workbook, a Codex-led replacement investigation, or a local LibreOffice run. Desktop Excel covered the original inputs and the fifty-cent case. | The seven-scenario result comes from the Python evaluator. For a workbook with macros, external links or unsupported formulas, validate those features in the spreadsheet application that will use the file. |

## 7. Practice

**Exercise 1.** You fix only the missing payment-processing category. Starting from $43,700 left, what should the remaining budget show? Why would that still be the wrong final answer?

<details>
<summary>Show answer</summary>

$43,700 − $93,600 = **−$49,900**. The cloud forecast still spends $21,000 too much and the workbook still misses a $4,800 rebate. Correcting those two adds $25,800 back to remaining budget, giving −$24,100.

</details>

**Exercise 2.** A proposed formula always returns $4,800. Design a test that catches it while keeping the vendor eligible. Which input do you change and what rebate should you get?

<details>
<summary>Show answer</summary>

Keep spend and threshold at $120,000. Change the rebate rate to 3% in `Assumptions!C11` on a test copy. Eligibility stays true, so the expected result is $120,000 × 0.03 = **$3,600**. A constant $4,800 fails by $1,200. Add `("Rate only", 120_000, 0.03, 3_600)` to the lab’s cases to try it.

</details>

**Beyond budgets.** A library waives a late fee when a book is returned within two days of its due date. An ordinary row charges $1 per additional day, while a school-closure waiver can legitimately produce $0 for an overdue book. Let the agent trace a questionable fee from returns to policy, preserve the waiver, then test a return exactly two days late ($0) and another three days late ($1). An independent date calculation gives the reviewer an expected result for each.

### Sources and reuse

Khalid Abdelaty created the tutorial, code, synthetic Northstar dataset and recorded run. At the pinned revision I found no license file, no license grant in the README and no separate workbook license. The scripts above are original study examples that import the author’s calculation and scoring functions from a local checkout. Obtain the workbook and those modules directly from the author. [DataCamp article](https://www.datacamp.com/tutorial/gemini-4-hydrogen-api) · [Pinned repository and README](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/tree/463770cbd3fd8aff7d95470956abb02ab7c80dc6) · [Synthetic workbook](https://github.com/KhalidAbdelaty/gemini-4-hydrogen-api/blob/463770cbd3fd8aff7d95470956abb02ab7c80dc6/northstar_q4_budget.xlsx)

# Roadmap: from working agent to a secure control library

Notes for later, written while about 20% of the ~160 controls were
documented to the reviewer's satisfaction. Nothing here is built yet.

## The goal

Move the agent into a secure company environment where:

- every control's information is stored: control ID, objective, numbered
  test steps, special cases;
- PY support examples are stored for each control;
- a run is: pick the control ID from a drop-down, upload the sample
  listing and the CY support, and run.

Today the agent already reads everything from one control record (the
spec). The library mostly changes where that record comes from; the
testing stays the same.

## The control library

- **A structured table, not a document.** One row per control:
  - control ID, objective and numbered test steps;
  - frequency and sample size;
  - owner and special cases;
  - which situation each PY example covers.
  A SharePoint list or a locked-down Excel table is enough to start.
- **More than one PY per control where the situations differ.** For
  example, a JE versus none (MA.55), or vendor set-up versus vendor change.
  The user picks the situation, or the agent suggests the closest one.
- **Save the approved evidence plan per control.** The evidence map (which
  PY evidence served which test step, and how IA used it) is worked out on
  every run today. Once a reviewer confirms it for a control, store it with
  the control: runs become more consistent and slightly cheaper, and it is
  that control's mold.
- **Reviewer notes per control.** Save corrections (e.g. "the Open PO PDF
  is for completeness and accuracy (IPE), not the over-$1K test") and feed
  them into every future run of that control. This is the reference
  library from the earlier to-do list:
  1. a reference file with all controls, test steps and special cases;
  2. PY testing examples for every scenario of a control;
  3. both read on each run.
- **Roll forward each year.** A reviewed, final CY workpaper becomes next
  year's PY in the library. Keep the older years.

## Protecting what already works

- **A known-good set.** For a few controls of each type, keep the inputs and
  a reviewed output. Re-run them after every change to the agent, because a
  fix for one control type can quietly break another. This is the "mold for
  all controls" rule made testable.
- **Track progress in the library.** For each control: comfortable or not
  with the agent's documentation, and the date last verified.

## Security and audit

- **Company data stays inside the company's Azure:**
  - sign-in with company accounts;
  - files in company storage with access controls;
  - the API key in a key vault;
  - logs without file contents.
- **Move the code first.** It moves from the personal GitHub to the
  company's GitHub or Azure DevOps before real data enters the workflow.
  Until then, company workpapers and support never go into the repo.
- **A run record for each run:** who ran it, when, which agent version and
  prompt version, and which input files.
- **The tool itself may be asked about.** External auditors may treat the
  agent as a tool used in control testing. Two things answer that:
  - change control over the agent: the known-good set plus version
    history;
  - a clear record that a human reviews and signs off every conclusion.

## Small things that pay off

- A standard sample listing layout per control: the same column headings
  every year.
- Cost per run per control, to budget all ~160 a year.

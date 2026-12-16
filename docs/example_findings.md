# Findings from examples

What each real example taught us, kept apart from the code. Every entry is
written as a GENERAL lesson -- what it says about PY workpapers or support
packs in general, and what changed in the base because of it. Nothing here
is a rule aimed at one control, and nothing here is client data: no vendor
names, amounts or document numbers. The examples themselves never enter the
repo (it is public); they are used from the session scratchpad only.

Format per finding: **what we saw** -> **what it means in general** ->
**what changed in the base**.

## AP.156 (non-PO invoice approval)

- A blank column in this year's listing (a void date) shifted every later
  value one column left of its heading -> listings drop or reorder columns
  from year to year -> values are matched to the PY's headings by NAME, never
  by position (`agent/ooxml/sample_grid.py`).
- The same listing had two columns with the same heading -> duplicate
  headings are normal in system extracts -> intake keeps both ("Name (2)").
- Our own earlier output was uploaded as the next year's PY -> a previous CY
  workpaper is a valid prior year -> previous generated tabs are recognised
  by their content and replaced, not treated as PY content.
- Opening and saving in Excel renumbered the file's formats -> nothing may be
  looked up by position in styles.xml -> formats are copied from the PY cell
  being replaced.

## CI.9 (extra work invoicing)

- One tab per selection named "1", no population tab, and the selection's
  conclusion boxes for ALL test steps on that one tab -> the unit is the
  selection, not the test step -> one group of tabs per selection, as the PY
  has it.
- The tab carried printer settings; copying it for a second selection
  produced a file Excel refused to open -> copies must take every linked part
  with them -> self-contained copies, plus a final integrity check on every
  file.
- An embedded email was attached as evidence -> PYs embed files, not only
  screenshots -> embedded files are reported as PY support needing a CY
  counterpart.
- Tickmarks were labelled "TM1"/"TM2" and cited in the conclusion text ->
  tickmark styles vary by preparer -> the PY's cited marks are read from the
  PY itself, and every mark cited in CY text must be placed on CY evidence.

## MAR.17 (customer billing review)

- An IA recalculation written in cells beside the data row, with formulas
  -> PYs keep working calculations in cells -> cells other than the record
  are offered to the editor; formulas are never edited and recalculate on
  open.
- Separate Population and Parameters tabs holding last year's data, and a
  divider tab -> PY workbooks contain last-year evidence tabs -> such tabs are
  flagged for replacement (population written back when uploaded).
- A short annotation shape ("Total Amount") beside a tickmark -> not every
  short shape is a tickmark -> marks are recognised only where other text
  cites them, matched with their exact capitals.

## RR.134 (revenue recognition support)

- No testing boxes, no screenshots, no per-selection tabs: two report
  extracts and a selection table -> some PYs are a selection table plus
  reports -> the selection table is updated in place, conclusions go on the
  Summary, and the report tabs are flagged as last year's data.
- The trial's listing matched none of the PY's headings -> when nothing
  matches, the PY's headings must not be overwritten -> the row is left and a
  high flag raised instead.

## From real runs of the mirror engine

- The whole support pack was pasted onto the lead sheet as well as the
  selection tab -> a model offered every exhibit will use them anywhere it
  is allowed to -> evidence is added only to tabs where the PY had
  evidence, each CY document is shown once across the workbook, and
  anything on more than one tab is flagged on the Mirror Check.
- Extra CY support pages (more than the PY had pictures) came out in one
  long column under the PY's pictures, while the PY had its evidence side
  by side -> the same bug had been fixed in the older layout builder but
  came back through the mirror engine's own overflow code -> extra pages
  now continue the PY's picture grid (its column positions, slot size and
  rows, filling its last row first, never on another element), at least two
  across (`continue_grid` in `agent/mirror/apply.py`).

- A fillable PDF form could not be read -> a form keeps its answers in
  fields, not in the page text, and pages render with those fields blank
  unless forms are switched on -> field values are read with their printed
  labels (dynamic XFA forms from their data packet), and every page render
  goes through one form-aware renderer (`agent/ooxml/imaging.py`).
- Approvals arrive as emails -> support is not only PDFs and workbooks ->
  each .msg/.eml is turned into a PDF at upload (headers + body) and its
  readable attachments become support files of their own
  (`agent/extraction/email_convert.py`); unreadable attachments are named
  in a note so the reviewer knows evidence was not seen.

- A run tested last year's support: the conclusion reported last year's
  items as observed -> the only guard checked that cited evidence_ids were
  this year's, never the VALUES reported, and the PY-benchmark prompt drew
  the agent's attention to last year's evidence -> at submit, any date,
  number or name reported as observed that is in the PY workpaper but in
  none of this year's evidence, listing or test step is sent back
  (`_last_year_facts_reported` in `agent/loop.py`); py_comparison is the
  only field where last year's facts may appear.

- A PY with five selection tabs came out with CY support on three; the
  other two were last year's testing, unchanged -> "keep the PY content"
  was the fallback for a failed or partial edit call and for any tab the
  structure reading missed, which keeps the file valid but lets last
  year's work pass for this year's, and after the check tabs were removed
  nothing in the workbook said so -> a failed edit is retried once with
  more room; any tab still showing last year's content (failed edit, PY
  picture not replaced, PY tab with support that no edit touched) is
  coloured red, listed first on the Summary as NOT UPDATED, and named in a
  red message in the app.

- Tabs whose CY support was an Excel workbook kept last year's pictures
  -> the agent read Excel support, but only PDFs and images reached the
  workpaper -> each cited sheet is copied in as real cells on its own tab
  ("CY <sheet>", after the first selection relying on it, once per sheet),
  with formats, widths and merges kept and the relied-on rows highlighted;
  a screenshot pasted in a support workbook stays a picture
  (`agent/mirror/excel_support.py`). The reviewer asked for data, not a
  picture of data. Macro-enabled .xlsm reads like .xlsx; old .xls is
  refused at upload with "save as .xlsx".

## MA.55 (open PO accrual review, branch close workbook)

- The PY was a whole branch close workbook (~60 tabs of last year's
  reports for another branch), with IA's testing written as text boxes
  and tickmarks ON those support tabs. The output kept every PY tab, wrote
  this year's notes over last year's branch data, and added the few cited
  CY sheets beside them -> a PY can hold last year's support as DATA tabs,
  and "keep what you do not understand" leaves last year's work in a CY
  file -> a CY workpaper holds no PY tab: every uploaded CY Excel sheet is
  paired with the PY tab it is this year's version of (same name taken as
  given; the model pairs the rest; code rejects pairs sharing no heading
  words) and replaces that tab's cells in place, keeping IA's drawing,
  which is then rewritten; every other PY tab that is not IA's own testing
  tab is removed and listed on the Summary; unpaired CY sheets are added
  (`agent/mirror/support_swap.py`, `excel_support.replace_cells`).
- The red NOT UPDATED check looked only for pictures, so data-only PY
  tabs passed silently -> it now covers any tab not edited this year.
- Behind all of it: copying the PY and editing it leaves last year's
  content wherever the tool fails to act -> the PY became the MOLD: IA's
  work carries over and is rewritten; last year's evidence never does
  (evidence tabs take their CY version in place or are emptied and kept by
  name; undecided PY pictures are removed); IA's recalculations stay
  formulas, re-pointed at this year's data and checked.
- The next run brought in every CY sheet and kept every PY tab by name:
  93 tabs, ~45 empty, unrelated CY templates, and IA-annotated PY tabs left
  with last year's branch data beside their CY copies -> working tab by
  tab cannot tell evidence the testing needs from the rest of a business
  workbook -> the run now starts by reading the PY for the evidence each
  test step used (and how: the Open PO tab for POs over $1K; the PDF only
  for completeness and accuracy), matches this year's uploads to it, and
  ignores the rest -- in the testing and in the workpaper. The testing
  agent had also never seen IA's PY narratives (they sit in text boxes,
  and the PY was read as cells only); the plan carries them per step.
- 52 of the 64 tabs of the MA.55 workbook were HIDDEN, and every step read
  them as if they were visible -> hidden tabs are back-office material
  (helpers, lookups, old copies), not evidence -> hidden tabs are ignored
  in both years: not read, planned, tested or brought in; a hidden PY tab
  a visible formula uses is kept, still hidden and untouched, and listed.
- The Open PO Report had 1,998 rows and 32 marked for accrual ($18,879.96);
  the agent tested one, and said only the first few rows were retrievable
  -> large tables were cut into 200-row parts and a search shows ~2,000
  characters of each (about five rows of a 30-column report); the agent
  could not filter, total or page, and a title line above the headings was
  taken as the headings -> query_table filters, totals (by code, exactly)
  and pages through a WHOLE table; the inventory states each table's size
  and columns; read_evidence reads a dense page in full; the heading row is
  the first row about as wide as the table; the agent works out the step's
  logic first (what triggers follow-up, counted over the whole report,
  nothing triggered = met by absence); every row a filter selected is
  highlighted in the workpaper.
- The Open PO Download tab showed a mid-report page as a sideways strip,
  and an Open PO page landed on the E1 Evidence tab; no picture showed the
  PDF total agreeing to the report -> (1) only each PDF's first 10 pages
  were offered as pictures, and a report's total is on its LAST page; (2)
  every tab's editor was offered every picture; (3) a landscape report
  printed on portrait pages renders sideways -> every page is offered (a
  very long PDF: first and last 15), shown to the editor by its start AND
  its end; the evidence plan decides which documents may be pictured on
  which tab; pages are turned so their text reads left to right; where a
  tab ties a report to its PDF, the figures (column totals, last row, the
  PDF's last-page ending) are computed by code and handed to the editor.

## RR.134 (second control run end to end)

- Test 1 lost IA's testing table: its evidence this year was a PDF, so the
  tab's cells were cleared as "last year's report" -> the evidence map says
  what each tab's cells hold; IA's own cells are kept and updated.
- Test 3+5+6's summary boxes were not completed: IA's recalculations read
  another tab whose layout changed this year (0, #DIV/0!, #REF!) and the
  editor could not see that tab -> the editor is shown it with what each
  formula read last year; every cross-tab formula on IA's tabs is checked
  and listed; a tab a formula reads is never deleted.
- CTC: TM A was placed but hidden behind a screenshot added after it, and a
  9-inch hole sat under a shorter page -> pictures at the back; gaps
  closed. RRR: the % Comp tick was missing -> the page text the editor read
  was cut to its first 1,500 characters; values matched however written and
  by row/column; an unplaced tick stays beside its page and is listed.
- Found on the way: tabs swapped for this year's sheet were shown to the
  editor with text cells as index numbers ("14" for "PO-2002") -- the
  shared strings were saved only at the end; now saved before re-reading.

- A run the reviewer was 99% happy with: "Cost to Complete % per the MA
  (71.56%) was not compared to the Cost at Completion report" beside a row
  showing 71.6%, 71.0% and a 0.6% difference -- 71.0% was a formula result
  Excel calculated on open, which the editor never saw -> formulas are
  calculated in code first and the text is written (and checked) from the
  results.

## Account reconciliation (an umbrella control over many accounts)

- Tested on a different account than the PY's: the plan looked for this
  year's version of last year's account-specific support tabs, found none,
  and kept them empty and amber, while the testing of what did match was
  fine -> evidence is matched by what it proves; "equivalent" evidence comes
  in in this year's own form (the rec workbook's tabs that explain it,
  hidden ones included, or a PDF); IA's Lead and Rec tabs mirror the PY as
  before. Following the rec's links was deliberately NOT built into the
  code: links are facts shown to the planner, which decides -- support can
  as well be a PDF.

- AR.343 (Other Current Assets rec, a different account than the PY's):
  the build crashed -- the plan called the evidence on IA's 'Approval' tab
  "equivalent" and it was removed as if business support -> IA's testing
  tabs are always kept. The backup builder then named three tabs 'Approval
  row_1' (one sample, three steps) -> unique tab names. The testing tied
  none of the 10 reconciling items to the Support-T workbook's supporting
  tabs, which last year's testing did for each item ("Refer tab 'Insurance
  Premiums', cell AO101") -> procedures planned and performed (above).

## Across all four

- The first versions decided structure from tab names and shape text; each
  example broke a different guess -> structure, element meaning and tickmark
  roles are read from the PY by the model and verified in code
  (`docs/mirror_engine.md`).

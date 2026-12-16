# The mirror engine: the PY is the document, the model only edits it

`agent/mirror/`. Preferred path for every CY workpaper; the earlier
builders remain as fallbacks only.

## The mold (agreed after MA.55)

The PY is the MOLD for a CY workpaper, not its content. Copying the PY and
editing it meant that anything the tool failed to touch stayed last year's
-- whole report tabs, screenshots, sign-offs, data. The defaults are now
turned around:

- **IA's work carries over** by default -- text boxes, wording, legends,
  tickmark styles, layout and formulas -- rewritten where the year's facts
  appear. IA's recalculations stay formulas; the editor re-points their
  references at this year's data and code checks each one (every tab it
  names exists; a single cell it reads on another tab is not empty).
- **Last year's evidence never carries over.** A PY picture or embedded
  file the editor does not replace is removed. Every PY tab that is not
  IA's own testing tab (`selection`, `edit`, the selection table) is
  evidence: it takes its CY version in place, same name and position,
  with IA's notes and tickmarks kept and rewritten (`support_swap.py`,
  `excel_support.replace_cells`); with no CY version uploaded it is
  emptied, kept by name so formulas and links still work, coloured amber
  and listed on the Summary. A tab mixing evidence and IA's notes (a
  business sign-off with IA's note box on it) is evidence, with IA's
  shapes carried over.
- **Only the evidence the testing needs comes in.** The evidence map
  (`agent/evidence_map.py`) is made BEFORE testing from the PY: per test
  step, IA's PY narrative and the evidence it used -- where it sat, how IA
  used it, testing or IPE -- and this year's upload for each; uploads no
  step needs are ignored. The workpaper then holds IA's testing tabs, the
  mapped PY evidence tabs (taking this year's sheet as cells, or showing
  this year's PDF as pictures, or -- not uploaded -- kept empty, amber, and
  listed on the Follow Up tab), and CY sheets the testing relied on. Every
  other PY tab is left out. A Follow Up tab lists missing support,
  support requests, exceptions, tabs not updated, formulas to check and
  ignored uploads. CY formulas stay live wherever every sheet they refer
  to came in (renamed to the tabs they landed on), values otherwise.
  Tickmarks on a data tab can be placed on a cell (`{"cell": "F12"}`).
- **Last year's PROCEDURES are done again, not its conclusion copied.**
  The evidence plan lists, per step, what IA did (read from its notes,
  boxes and tickmarks: "agreed each reconciling item to the supporting tab
  holding it -- 'Refer tab X, cell Y'"), for every item or a sample. The
  testing agent performs each one (`find_amount` finds figures across all
  of this year's support at once, with sheet and cell), reports each in
  `py_procedures`, and a conclusion resting on the PY is sent back if it
  skipped one. A real run concluded "same type of document as PY" and tied
  none of a rec's items. In the workpaper, the editor can REPEAT one of
  IA's marks for each further item (`"action": "repeat"`): last year boxed
  and noted two items; this year has ten.
- **Evidence is matched by what it proves.** The plan says, per evidence
  item, what it proves ("the support agrees to the rec's balance per
  support") and whether this year's is the SAME document as last year's or
  an EQUIVALENT one -- different in form, proving the same thing (a
  control over many accounts tested on another account). Same is the
  default and works as before. Equivalent: last year's document is only an
  example; the planner picks whatever in this year's upload proves it (a
  PDF, sheets -- hidden ones too, if needed -- an email), helped by facts
  the code reads (hidden sheets marked, which sheets each sheet's formulas
  use, other files they use) but bound by none of them. Last year's
  business support tab is left out (not kept empty and amber); this year's
  sheets come in as cells where it stood, documents as pictures on a tab
  named for them. IA's own tabs are kept and rewritten as always. Follow Up
  lists what nothing this year proves, by what it proves, and linked files
  that were not uploaded.
- **IA's cells are never cleared.** The evidence map says what each
  evidence tab's CELLS hold (`py_cells`): the report itself (replaced by
  this year's sheet, or cleared when this year's is a PDF), IA's own
  testing (a selection table, a recalculation, notes), or both. IA's cells
  are kept and updated by the editor; this year's sheet for such a tab
  comes in as its own tab beside it. Unsaid, a PDF this year means the
  cells were IA's; a sheet or nothing uploaded means the report.
- **IA's formulas read this year's data.** An editor re-pointing formulas
  is shown each tab they read as it is now, with what each formula read
  last year (row label, column heading). After the build EVERY formula on
  IA's tabs that reads another tab is checked: the tab exists, the cell
  read is not empty, a cell used in arithmetic holds a number, a range is
  not wholly empty, no #REF! -- problems go on Follow Up. A PY tab a kept
  formula reads is never deleted (it stays, red, listed).
- **IA's formulas are calculated before the text beside them is written.**
  Excel only recalculates on open, so an editor never knew what a formula
  would show (a comment said a comparison was "not made" beside formulas
  that made it). `agent/mirror/formula_values.py` calculates the workbook
  as it stands (pycel; only the cells asked for and what they read): each
  editor sees "last year showed X; this year it calculates to Y"; after
  formulas are re-pointed, one short check corrects only text that
  contradicts the new results; the checks flag errors (#DIV/0!), zeros
  where last year had a figure, and formulas it cannot calculate (never
  guessed); the results are stored in the file as its cached values.
- **Marks stay on top and in sight.** Pictures are written at the back of
  the drawing so no page covers a tickmark. A CY page shorter than last
  year's slot closes the gap: what sat under the slot moves up. A value is
  found however it is written (80 / 80% / 80.00), never inside another
  number, and by its row and column when it repeats. A tickmark whose
  value is still not found is left beside its page and listed on Follow Up.

## Why

Every earlier renderer GENERATED a workpaper and then tried to make it look
like the PY. Each new control exposed another way it did not -- a tab per
test step instead of per selection, values under the wrong headings, the
builder's own wording instead of the PY's -- and every fix was specific to
the control that exposed it. Mirroring cannot be bolted onto generation.

## What every PY seen so far has in common

Measured on CI.9, MAR.17, RR.134 and AP.156:

| | CI.9 | MAR.17 | AP.156 | RR.134 |
|---|---|---|---|---|
| Lead tab: one text box -- description, steps, references | yes | yes | yes | -- |
| One tab per selection, headings + the item's row | yes | yes | yes | table |
| Exhibit screenshots in slots, red frames around them | yes | yes | yes | -- |
| Tickmark label + red box pairs ("TM 1", "TM2", "A") | yes | yes | yes | -- |
| One conclusion box per test step, fixed house wording | yes | yes | yes | -- |
| Note box, IA recalculation cells, embedded email | yes | yes | -- | -- |

RR.134 is the selection-table variant: no per-item tabs and no testing
documentation; the selections are rows on one tab.

## Principle: no rules about what a workpaper contains

Two questions only: **does CY mirror PY**, and **does the CY support mirror
the PY support**. Code copies, edits and checks; it never decides what a
tab, shape or cell MEANS. That is read from the PY by the model and checked
against the workbook by code. A first version did decide things -- a tab
named "1" is one selection, a "TM 1" text is a tickmark, a box with no
label is deleted -- and each was wrong for some PY (two tabs per selection,
boxes without labels, a lead sheet in cells).

## How

1. **structure.py** -- one model call: how is this PY organised? Which tabs
   document which PY selection (one tab or several), which tabs carry
   control-wide narrative to update (lead sheets, in boxes OR cells), which
   hold last year's population / parameters / other evidence, the heading
   and record rows of each selection tab, and CY tab names in the PY's own
   convention. Code verifies every name and grouping against the workbook;
   if the reading cannot be trusted, tab-name patterns are used as a
   FLAGGED fallback.
2. **inventory.py** -- plain code: every element with its exact XML, as it
   physically is (text shape, outline, frame, connector, group, picture,
   embedded object) and every cell. No meanings.
3. **rewrite.py** -- one model call per tab that needs CY content. The
   model sees every element (its text with formats marked, what it sits on
   -- read from the PY by OCR -- and its nearest neighbour), every picture
   and what it showed, the cells, the CY facts and ALL uploaded CY support
   pages. Per element it decides keep / replace / remove / place (on a CY
   exhibit value, on a data-row heading, or beside another element) /
   connect (re-draw an arrow). Per picture: which CY exhibit, and a crop if
   the PY showed only part of a page. It also compares support: each PY
   document against its CY counterpart (same / partial / missing).
   Anything it does not address is KEPT and flagged, never deleted.
4. **apply.py** -- plain code carrying out those decisions in a copy of the
   PY: text boxes keep anchor, fill, outline, fonts and paragraph settings;
   exhibits are fitted (and cropped) into PY slots with frames resized;
   shapes are moved; arrows re-drawn; cells take the kind of value the PY
   cell held. Each CY selection gets the same group of tabs a PY selection
   had. An uploaded CY population is written under the PY's headings.
5. **verify.py** -- the **mirror check** and **support check** (shown in the app
   after a run; not written into the workbook, at the reviewer's request):
   - structure: every PY text element accounted for; lead-ins the PY set
     apart by FORMAT (bold "Test Step 1:") kept
   - leftovers, the safety net: every number and date (any format) from the
     PY's working tabs, and every value of its record rows, looked for in
     every cell and shape of the CY working tabs; present and not a CY fact
     = left over, wherever it is. Capitalised phrases that also appear on
     the PY's own documents are candidates the final model pass judges
     (person vs job title is a judgment)
   - placement: anything that could not be placed or was not decided on
   - tickmarks: across all of a selection's tabs, every mark CITED in CY
     text ("See TM2", "per A") must be PLACED on the CY evidence, and a mark
     the PY cited must still be cited. The PY's marks are read from the PY
     itself -- a short shape whose exact text is cited inside other PY text
     -- so any convention works ("TM 2", "A", "^"). The edit call declares
     each tickmark, the value it marks and what cites it; when a value is
     not found on the page, a short second-look call reads the page lines
     and picks the exact text; the final model pass checks each placed
     value is what the citing sentence says it marks
   - support: the model's PY-vs-CY document comparison
   - PY data: tabs still holding last year's population/parameters/reports
   - a final model pass comparing PY and CY text item by item

Failure is never a lost workpaper: a failed call keeps the PY tab as it was
and says so; an engine failure falls back to the layout builder, then the
standalone layout.

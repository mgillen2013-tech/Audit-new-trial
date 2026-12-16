from __future__ import annotations

import pytest

from agent.schemas import (
    EvidenceItem,
    FlagExceptionInput,
    RequestAdditionalSupportInput,
    SearchCySupportInput,
)
from agent.tools import ToolContext, flag_exception, locate_value, request_additional_support, search_cy_support


@pytest.fixture
def ctx() -> ToolContext:
    items = [
        EvidenceItem(
            evidence_id="ev_001",
            source_file="Recon.xlsx",
            source_type="excel_cell",
            location="Sheet1!C4",
            extracted_text="Accrual recalculation ties to GL export with no variance.",
            extraction_confidence=1.0,
            preview_ref="Recon.xlsx!Sheet1!C4",
        ),
        EvidenceItem(
            evidence_id="ev_002",
            source_file="POs.xlsx",
            source_type="excel_table",
            location="Sheet1!A1:D5",
            extracted_table=[["PO", "Amount"], ["48213", "12450"]],
            extraction_confidence=1.0,
            preview_ref="POs.xlsx!Sheet1!A1:D5",
        ),
        EvidenceItem(
            evidence_id="ev_003",
            source_file="scan.pdf",
            source_type="image_ocr",
            location="scan.pdf p.1",
            extraction_confidence=0.0,
            preview_ref="scan.pdf p.1",
        ),
    ]
    return ToolContext(evidence_items=items)


def test_search_finds_relevant_item(ctx: ToolContext):
    out = search_cy_support(SearchCySupportInput(query="accrual GL reconciliation"), ctx)
    assert out.results
    assert out.results[0].evidence_id == "ev_001"
    assert "ev_001" in ctx.evidence_ids_returned_by_search


def test_search_no_match_returns_empty(ctx: ToolContext):
    out = search_cy_support(SearchCySupportInput(query="zzz nonexistent zzz"), ctx)
    assert out.results == []


def test_search_respects_evidence_types_filter(ctx: ToolContext):
    out = search_cy_support(
        SearchCySupportInput(query="accrual PO amount", evidence_types=["excel_table"]), ctx
    )
    assert all(r.evidence_id != "ev_001" for r in out.results)


def test_search_unindexable_ocr_placeholder_is_not_a_match(ctx: ToolContext):
    out = search_cy_support(SearchCySupportInput(query="scan.pdf"), ctx)
    assert all(r.evidence_id != "ev_003" for r in out.results)


def test_flag_exception_records_and_returns_id(ctx: ToolContext):
    out = flag_exception(
        FlagExceptionInput(
            test_step_id="TS-4.2", description="Missing approval", evidence_ids=["ev_002"], severity="high"
        ),
        ctx,
    )
    assert out.exception_id in ctx.exceptions
    assert ctx.exceptions[out.exception_id].severity == "high"


def test_request_additional_support_records_and_returns_id(ctx: ToolContext):
    out = request_additional_support(
        RequestAdditionalSupportInput(test_step_id="TS-4.2", description="Need clearer scan", reason="illegible"),
        ctx,
    )
    assert out.request_id in ctx.support_requests
    assert ctx.support_requests[out.request_id].reason == "illegible"


# --------------------------------------------------------------------------
# Response size -- the single largest recurring cost in a run, since results
# land in the conversation and are re-sent on every subsequent turn.
# --------------------------------------------------------------------------


def _big_ctx(n_items: int) -> ToolContext:
    return ToolContext(
        evidence_items=[
            EvidenceItem(
                evidence_id=f"ev_{i:03d}",
                source_file="big.xlsx",
                source_type="excel_table",
                location=f"Sheet1!A{i}",
                extracted_text="accrual " + ("x" * 5_000),
                extraction_confidence=1.0,
                preview_ref="p",
            )
            for i in range(1, n_items + 1)
        ]
    )


def test_search_response_is_budgeted_as_a_whole_not_per_result():
    # top_k=8 x a 2,000-char snippet cap was ~4,000 tokens parked in
    # history permanently. The budget is shared across results instead.
    ctx = _big_ctx(8)
    out = search_cy_support(SearchCySupportInput(query="accrual", top_k=8), ctx)
    total = sum(len(r.snippet) for r in out.results)
    assert len(out.results) == 8
    assert total <= 8_000, f"one search returned {total} chars"


def test_a_targeted_search_still_returns_near_full_text():
    # The incentive has to run the right way: ask precisely, get more.
    ctx = _big_ctx(8)
    narrow = search_cy_support(SearchCySupportInput(query="accrual", top_k=2), ctx)
    broad = search_cy_support(SearchCySupportInput(query="accrual", top_k=8), ctx)
    assert len(narrow.results[0].snippet) > len(broad.results[0].snippet)


def test_top_k_is_bounded():
    # Unbounded, one call could park arbitrarily much in the conversation.
    with pytest.raises(Exception):
        SearchCySupportInput(query="accrual", top_k=500)


def test_locate_value_is_strict_about_digits_loose_about_punctuation(ctx: ToolContext):
    # "11,193.00" printed and "11193.00" in the model's head are the same
    # number -- being strict there would send it hunting for another anchor
    # when the one it had was fine. A DIFFERENT number must still miss.
    from agent.schemas import LocateValueInput

    ids = list(ctx._evidence_by_id)
    target = ctx._evidence_by_id[ids[0]]
    target.extracted_text = "Invoice 35713082 paid 11,193.00 on 02/11/2026"

    assert locate_value(LocateValueInput(evidence_id=ids[0], value="11193.00"), ctx).found
    assert locate_value(LocateValueInput(evidence_id=ids[0], value="11,193.00"), ctx).found
    assert not locate_value(LocateValueInput(evidence_id=ids[0], value="11,194.00"), ctx).found


# --------------------------------------------------------------------------
# Whole tables: a search shows a few rows; query_table sees every row
# --------------------------------------------------------------------------


def _big_report(path):
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Open PO Report"
    ws.append(["Run date 08/01/2026"])
    ws.append(["PO Order #", "Vendor Name", "Total Amount", "Accrual Required ?", "Accrual Amount", "Explanation",
               "Transaction Date"])
    import datetime as _dt
    for i in range(450):
        flagged = i % 15 == 3            # 30 rows need an accrual, spread over the whole report
        ws.append([f"PO{7000 + i}", f"Vendor {i % 7}", 100.0 + i, "Y" if flagged else "N",
                   round(50 + i * 0.5, 2) if flagged else None, "" if i % 50 == 0 else "August",
                   _dt.date(2026, 7, 1 + i % 28)])
    wb.save(path)
    return path


def _ctx_for(tmp_path, with_files=True):
    from agent.extraction import extract_many
    from agent.tools import ToolContext

    book = _big_report(tmp_path / "close.xlsx")
    items = extract_many([book])
    return ToolContext(evidence_items=items, base_dir=tmp_path if with_files else None), items


def test_a_filter_sees_every_row_and_totals_exactly(tmp_path):
    from agent.schemas import QueryTableInput
    from agent.tools import query_table

    ctx, items = _ctx_for(tmp_path)
    table = next(i for i in items if i.source_type == "excel_table").evidence_id
    out = query_table(QueryTableInput(table=table, filters=[{"column": "Accrual Required ?", "op": "=", "value": "Y"}],
                                      columns=["PO Order #", "Accrual Amount"], total=["Accrual Amount"]), ctx)
    expected = [i for i in range(450) if i % 15 == 3]
    assert out.rows_in_table == 450 and out.rows_matched == len(expected) == 30
    assert out.totals == {"Accrual Amount": round(sum(round(50 + i * 0.5, 2) for i in expected), 2)}
    assert [r["PO Order #"] for r in out.rows] == [f"PO{7000 + i}" for i in expected]
    # Rows far down the report carry the evidence_id of the part covering them,
    # which can now be cited.
    last = out.rows[-1]
    assert last["evidence_id"] in ctx.evidence_ids_returned_by_search and last["evidence_id"] != table
    assert ctx.relied_rows[("close.xlsx", "Open PO Report")] == {3 + i for i in expected}


def test_counting_nothing_paging_dates_and_unknown_columns(tmp_path):
    from agent.schemas import QueryTableInput
    from agent.tools import query_table

    ctx, items = _ctx_for(tmp_path)
    table = next(i for i in items if i.source_type == "excel_table").evidence_id
    q = lambda **kw: query_table(QueryTableInput(table=table, **kw), ctx)  # noqa: E731
    assert q(filters=[{"column": "Total Amount", "op": ">", "value": "1000"}]).rows_matched == 0   # nothing triggers
    page = q(columns=["PO Order #"], offset=440, limit=50)
    assert page.rows_matched == 450 and [r["PO Order #"] for r in page.rows][0] == "PO7440" and len(page.rows) == 10
    assert q(filters=[{"column": "Explanation", "op": "blank"}]).rows_matched == 9
    assert q(filters=[{"column": "Transaction Date", "op": ">=", "value": "07/27/2026"}]).rows_matched == sum(1 + i % 28 >= 27 for i in range(450))
    assert "no column matches" in q(filters=[{"column": "Approver", "op": "blank"}]).note


def test_without_the_file_the_extracted_parts_are_used(tmp_path):
    from agent.schemas import QueryTableInput
    from agent.tools import query_table

    ctx, items = _ctx_for(tmp_path, with_files=False)
    table = next(i for i in items if i.source_type == "excel_table").evidence_id
    out = query_table(QueryTableInput(table=table,
                                      filters=[{"column": "Accrual Required ?", "op": "=", "value": "Y"}]), ctx)
    assert out.rows_matched == 30


def test_read_evidence_reads_a_long_item_in_pieces():
    from agent.schemas import EvidenceItem, ReadEvidenceInput
    from agent.tools import ToolContext, read_evidence

    item = EvidenceItem(evidence_id="ev_0001", source_file="r.pdf", source_type="pdf_text", location="r.pdf p.1",
                        extracted_text="line\n" * 3000, extraction_confidence=1.0, preview_ref="r.pdf p.1")
    ctx = ToolContext(evidence_items=[item])
    first = read_evidence(ReadEvidenceInput(evidence_id="ev_0001"), ctx)
    assert len(first.text) == 8000 and first.next_offset == 8000 and first.total_chars == 15000
    rest = read_evidence(ReadEvidenceInput(evidence_id="ev_0001", offset=8000), ctx)
    assert rest.next_offset is None and "ev_0001" in ctx.evidence_ids_returned_by_search


def test_a_report_title_above_the_headings_is_not_taken_for_them(tmp_path):
    from agent.extraction import extract_excel

    items = extract_excel(_big_report(tmp_path / "r.xlsx"))
    title = items[0]
    assert title.source_type == "excel_cell" and "Run date 08/01/2026" in title.extracted_text
    table = next(i for i in items if i.source_type == "excel_table")
    assert table.extracted_table[0][:4] == ["PO Order #", "Vendor Name", "Total Amount", "Accrual Required ?"]
    assert table.location.startswith("Open PO Report!A2")


# --- tying items to support: find_amount ------------------------------------


def _support_t(path):
    """A rec workbook shaped like the OneStream Support-T export: the rec
    and the tabs that support its items."""
    import openpyxl

    wb = openpyxl.Workbook()
    rec = wb.active
    rec.title = "Reconciliation"
    rec.append(["Item Name", "Amount"])
    rec.append(["Rebates receivable", 1038747.67])
    rec.append(["Cash receipts", -129073.11])
    rec.append(["Unsupported item", 5555.55])
    reb = wb.create_sheet("Rebate Detail")
    for _ in range(40):
        reb.append(["", ""])
    reb.append(["Vendor total", 1038747.67])
    cash = wb.create_sheet("Cash")
    cash.append(["Receipts", 129073.11])
    wb.save(path)
    return path


def test_find_amount_ties_each_item_to_the_tab_and_cell_that_holds_it(tmp_path):
    from agent.extraction import extract_excel
    from agent.schemas import FindAmountInput
    from agent.tools import find_amount

    _support_t(tmp_path / "support.xlsx")
    ctx = ToolContext(evidence_items=extract_excel(tmp_path / "support.xlsx"), base_dir=tmp_path)
    out = find_amount(FindAmountInput(amounts=["1,038,747.67", "(129,073.11)", "5555.55"]), ctx)
    rebate, cash, none = out.results
    assert {h.location for h in rebate.hits} == {"Reconciliation!B2", "Rebate Detail!B41"}
    assert {(h.location, h.sign) for h in cash.hits} == {("Reconciliation!B3", "same"), ("Cash!B1", "opposite")}
    assert [h.location for h in none.hits] == ["Reconciliation!B4"]       # only on the rec itself
    assert all(h.evidence_id in ctx.evidence_ids_returned_by_search for r in out.results for h in r.hits)
    assert 41 in ctx.relied_rows[("support.xlsx", "Rebate Detail")]       # marked in the workpaper's copy
    assert find_amount(FindAmountInput(amounts=["n/a"]), ctx).results[0].note.endswith("not a number")

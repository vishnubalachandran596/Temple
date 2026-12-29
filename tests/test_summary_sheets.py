"""Export carries a Period summary sheet and one sheet per month, with donations as their own income section
and opening/closing balances."""
import io
import zipfile

import openpyxl

from app_helpers import load_app
from test_donations import books


HEAD = ("Item name", "Type", "Cash count", "Cash amount", "Bank count", "Bank amount",
        "Total count", "Total amount")


def _wb(app, st):
    data = app.build_workbook(app.state_for_export(st), for_export=True)
    return openpyxl.load_workbook(io.BytesIO(data if isinstance(data, bytes) else data.to_bytes()))


def _flat(ws):
    return [str(c) for row in ws.iter_rows(values_only=True) for c in row if c is not None]


def test_export_has_period_and_month_sheets_with_donation_section():
    app, _ = load_app()
    st = books(app)
    wb = _wb(app, st)
    names = wb.sheetnames
    assert "Period summary" in names and len(names) > 5
    ws = wb["Period summary"]
    cells = [[c for c in r] for r in ws.iter_rows(values_only=True)]
    flat = [str(c) for r in cells for c in r if c is not None]
    assert "Income" in flat and "Expenses" in flat and "Donation" in flat and "Total income" in flat
    # income 30 (cash) + donations 575.5 -> 605.5 ; closing cash 100+30+75.5, bank 1000+500
    opening = next(r for r in cells if r[0] == "Opening")
    closing = next(r for r in cells if r[0] == "Closing")
    assert (opening[3], opening[5], opening[7]) == (100, 1000, 1100)
    assert (closing[3], closing[5], closing[7]) == (205.5, 1500, 1705.5)
    assert next(r for r in cells if r[0] == "Total income")[7] == 605.5
    assert ws.max_column == 8
    assert ws.column_dimensions["D"].width >= 15 and ws.column_dimensions["H"].width >= 15
    assert ws.page_setup.fitToWidth == 1 and ws.sheet_properties.pageSetUpPr.fitToPage


def test_export_period_summary_includes_months_without_days():
    """Yearly export: Period summary lists each month; day pivots belong on month sheets only."""
    app, _ = load_app()
    st = books(app)
    wb = _wb(app, st)
    period = _flat(wb["Period summary"])
    assert "Oct-26" in period
    human_days = [d for d in period if d.endswith("2026") and " " in d and d[:1].isdigit()]
    assert not human_days, f"unexpected day sections on Period summary: {human_days}"


def _row_index(rows, text):
    return next(i for i, r in enumerate(rows) if r and r[0] == text)


def test_export_month_sheet_is_one_income_and_one_expense_table_per_block():
    """One row per item with a Type and each account's count and amount; each active day repeats it below."""
    app, _ = load_app()
    st = books(app)
    ws = _wb(app, st)["Oct-26"]
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    assert _row_index(rows, "Oct-26") < _row_index(rows, "1 Oct 2026")
    assert _row_index(rows, "1 Oct 2026") < _row_index(rows, "2 Oct 2026") < _row_index(rows, "3 Oct 2026")
    days = app.dates_with_rows(st, "2026-10-01", "2026-10-31")
    month = rows[:_row_index(rows, "1 Oct 2026")]
    assert [r[0] for r in month if r[0] in ("Income", "Expenses")] == ["Income", "Expenses"]
    assert HEAD in month
    assert next(r for r in month if r[0] == "Archana") == ("Archana", "Pooja", 1, 30, None, None, 1, 30)
    general = next(r for r in month if r[0] == "General")
    assert general[1] == "Donation" and general[3] == 75.5 and general[5] == 500 and general[7] == 575.5
    # 2 Oct is only the bank donation: the cash cells are blank there, not 0.
    day2 = rows[_row_index(rows, "2 Oct 2026"):_row_index(rows, "3 Oct 2026")]
    assert next(r for r in day2 if r[0] == "General") == ("General", "Donation", None, None, 1, 500, 1, 500)
    assert sum(1 for r in rows if r[0] == "Opening") == 1 + len(days)


def test_monthly_print_uses_the_same_single_tables_and_stacks_days():
    app, _ = load_app()
    st = books(app)
    raw = app.account_pivot_workbook(st, {
        "sheet": "Pivots",
        "title": "Pivots",
        "layout": "accounts",
        "blocks": [
            {"caption": "Oct-26", "from": "2026-10-01", "to": "2026-10-31"},
            {"caption": "2 Oct 2026", "from": "2026-10-02", "to": "2026-10-02"},
        ],
    })
    wb = openpyxl.load_workbook(io.BytesIO(raw))
    rows = [tuple(r) for r in wb.active.iter_rows(values_only=True)]
    assert _row_index(rows, "Oct-26") < _row_index(rows, "2 Oct 2026")
    assert HEAD in rows
    day = _row_index(rows, "2 Oct 2026")
    general = next(r for r in rows[day:] if r[0] == "General")
    assert general == ("General", "Donation", None, None, 1, 500, 1, 500)


def test_pivot_payload_month_block_has_days_year_block_does_not():
    """API pivots: monthBlocks carry days for the UI monthly view; yearly uses months only."""
    app, _ = load_app()
    st = books(app)
    payload = app.pivot_payload(st)
    oct = payload["monthBlocks"].get("2026-10") or {}
    assert oct.get("days") and "2026-10-02" in oct["days"]
    assert "days" not in payload["yearBlock"]

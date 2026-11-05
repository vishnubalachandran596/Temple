"""Export carries a Period summary sheet and one sheet per month, with donations as their own income section
and opening/closing balances."""
import io
import zipfile

import openpyxl

from licence_helpers import Signer, load_app
from test_donations import books


def _wb(app, st):
    data = app.build_workbook(app.state_for_export(st), for_export=True)
    return openpyxl.load_workbook(io.BytesIO(data if isinstance(data, bytes) else data.to_bytes()))


def test_export_has_period_and_month_sheets_with_donation_section():
    app, _ = load_app(Signer())
    st = books(app)
    wb = _wb(app, st)
    names = wb.sheetnames
    assert "Period summary" in names and len(names) > 5
    ws = wb["Period summary"]
    cells = [[c for c in r] for r in ws.iter_rows(values_only=True)]
    flat = [str(c) for r in cells for c in r if c is not None]
    assert "Donations" in flat and "Total income" in flat and "Closing cash" in flat
    # income 30 (cash) + donations 575.5 -> 605.5 ; closing cash 100+30+75.5, bank 1000+500
    row = next(r for r in cells if r[0] == "Closing cash")
    assert row[1] == 205.5 and row[3] == 1500
    # Totals stay in columns A–B. Columns E–F used to print as their own page.
    i = next(i for i, r in enumerate(cells) if r[0] == "Closing cash")
    assert cells[i + 1][0] == "Closing" and cells[i + 1][1] == 1705.5
    assert ws.max_column == 4
    # B and D hold cash/bank totals (100,000,000.00). C is the line amount (1,000,000.00).
    assert ws.column_dimensions["B"].width >= 18
    assert ws.column_dimensions["C"].width >= 15
    assert ws.column_dimensions["D"].width >= 18
    open_i = next(i for i, r in enumerate(cells) if r[0] == "Opening cash")
    assert cells[open_i + 1][0] == "Opening" and cells[open_i + 1][1] == 1100
    assert ws.page_setup.fitToWidth == 1 and ws.sheet_properties.pageSetUpPr.fitToPage
    inc = next(r for r in cells if r[0] == "Total income")
    assert inc[2] == 605.5

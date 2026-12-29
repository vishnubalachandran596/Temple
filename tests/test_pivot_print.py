"""Pivot print spec: nested tables like the on-screen pivots (server print_workbook_bytes)."""
import io

from openpyxl import load_workbook

from app_helpers import load_app
from test_donations import books


def test_print_pivot_month_includes_day_table_captions():
    app, _ = load_app()
    st = books(app)
    tables = [
        {"caption": "Oct-26 — Opening", "headers": ["Account", "Amount"], "rows": [["Cash", 100]], "numCols": [1]},
        {"caption": "1 Oct 2026 — Opening", "headers": ["Account", "Amount"], "rows": [["Cash", 100]], "numCols": [1]},
        {"caption": "2 Oct 2026 — Opening", "headers": ["Account", "Amount"], "rows": [["Cash", 100]], "numCols": [1]},
    ]
    raw = app.print_workbook_bytes({
        "sheet": "Pivots",
        "title": "Pivots · Oct-26",
        "subtitle": "Temple",
        "tables": tables,
    })
    ws = load_workbook(io.BytesIO(raw)).active
    caps = [c for row in ws.iter_rows(values_only=True) for c in row if isinstance(c, str) and "—" in c]
    assert any("Oct-26" in c for c in caps)
    assert any("1 Oct" in c or "2 Oct" in c for c in caps)

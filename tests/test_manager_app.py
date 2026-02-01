import pandas as pd

import manager_app


def test_format_date_value_handles_multiple_formats():
    assert manager_app._format_date_value("2025-10-18") == "18.10.2025"
    assert manager_app._format_date_value("18/10/2025") == "18.10.2025"
    assert manager_app._format_date_value("") == ""
    assert manager_app._format_date_value("invalid") == "invalid"


def test_normalize_row_preserves_existing_columns():
    existing = pd.DataFrame(columns=["Name", "Telefon", "Extra"])
    record = {"Name": "John", "Telefon": "123", "Unknown": "value"}

    normalized = manager_app._normalize_row(
        record,
        manager_app.EMPLOYEE_BASE_COLUMNS,
        existing,
    )

    assert normalized["Name"] == "John"
    assert normalized["Telefon"] == "123"
    assert normalized["Unknown"] == "value"
    assert "Extra" in normalized


def test_collect_doc_context_formats_dates():
    row = pd.Series({"Name": "John Doe", "Anfang": "2025-01-01"})

    ctx = manager_app._collect_doc_context(row, ["Anfang"])

    assert ctx["Name"] == "John Doe"
    assert ctx["Anfang"] == "01.01.2025"
    assert ctx["ctx"]["Anfang"] == "01.01.2025"
    assert manager_app.to_safe_key("Anfang") in ctx

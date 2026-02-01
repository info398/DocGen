import pandas as pd

from data_access import (
    CUSTOMER_BASE_COLUMNS,
    EMPLOYEE_BASE_COLUMNS,
    load_customers,
    load_employees,
    save_employees,
)


def test_load_employees_creates_workbook(tmp_path):
    path = tmp_path / "employees.xlsx"
    df = load_employees(path)

    assert path.exists()
    assert list(df.columns)[: len(EMPLOYEE_BASE_COLUMNS)] == EMPLOYEE_BASE_COLUMNS


def test_load_customers_converts_aliases(tmp_path):
    path = tmp_path / "customers.xlsx"
    source = pd.DataFrame(
        {
            "Firma": ["ACME GmbH"],
            "Stra\u00dfe": ["Hauptstrasse 1"],
            "N\u00e4chster_Schritt": ["Telefontermin"],
            "Vertragsstatus": ["2025-01-15"],
            "SLA": ["Premium"],
            "Pipeline_Status": ["2025-02-01"],
        }
    )
    source.to_excel(path, index=False)

    df = load_customers(path)

    assert "Strasse" in df.columns
    assert df.loc[0, "Strasse"] == "Hauptstrasse 1"
    assert "Naechster_Schritt" in df.columns
    assert df.loc[0, "Naechster_Schritt"] == "Telefontermin"
    assert "Vertragsdatum" in df.columns
    assert df.loc[0, "Vertragsdatum"] == "2025-01-15"
    assert "Verguetung" in df.columns
    assert df.loc[0, "Verguetung"] == "Premium"
    assert "Unterschriftsdatum" in df.columns
    assert df.loc[0, "Unterschriftsdatum"] == "2025-02-01"


def test_save_employees_adds_missing_columns(tmp_path):
    path = tmp_path / "employees.xlsx"
    partial = pd.DataFrame([{"Name": "Jane Doe", "Telefon": "12345"}])

    ok, message = save_employees(partial, path)
    assert ok, message
    reloaded = load_employees(path)

    for column in EMPLOYEE_BASE_COLUMNS:
        assert column in reloaded.columns
    assert reloaded.loc[0, "Name"] == "Jane Doe"
    assert reloaded.loc[0, "Telefon"] == "12345"

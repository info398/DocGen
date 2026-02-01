"""Utility functions for reading and writing Excel workbooks used by the managers."""
from __future__ import annotations

from pathlib import Path
from typing import Dict, Iterable, List, Tuple

import pandas as pd

EMPLOYEE_DEFAULT_PATH = Path("Platzhalter_Perso-Basic.xlsx")
CUSTOMER_DEFAULT_PATH = Path("kunden.xlsx")

EMPLOYEE_BASE_COLUMNS: List[str] = [
    "Name",
    "Strasse",
    "PLZ",
    "Stadt",
    "Land",
    "Geburtsdatum",
    "Geburtsort",
    "Telefon",
    "E-Mail",
    "Steuer-ID",
    "Sozialversicherungsnr.",
    "Arbeitsvertrag",
    "Anfang",
    "Ende",
    "Stundenlohn",
    "Urlaub_Jahresanspruch",
    "Urlaub_Genommen",
]

CUSTOMER_BASE_COLUMNS: List[str] = [
    "Firma",
    "Ansprechpartner",
    "E-Mail",
    "Telefon",
    "Adresse",
    "PLZ",
    "Stadt",
    "Land",
    "Vertragsdatum",
    "Verguetung",
    "Aktiv",
    "Unterschriftsdatum",
    "Ticket_Status",
    "Letzter_Kontakt",
    "Naechster_Schritt",
    "Notizen",
]

EMPLOYEE_COLUMN_ALIASES: Dict[str, str] = {
    "Stra\u00dfe": "Strasse",
}

CUSTOMER_COLUMN_ALIASES: Dict[str, str] = {
    "Stra\u00dfe": "Strasse",
    "N\u00e4chster_Schritt": "Naechster_Schritt",
    "Vertragsstatus": "Vertragsdatum",
    "SLA": "Verguetung",
    "Pipeline_Status": "Unterschriftsdatum",
    "Verg\u00fctung": "Verguetung",
}


class WorkbookError(Exception):
    """Base exception for workbook operations."""


def _normalize_dataframe(df: pd.DataFrame, base_columns: Iterable[str]) -> pd.DataFrame:
    """Ensure DataFrame contains the base columns and order them to the front."""
    df = df.copy()
    for column in base_columns:
        if column not in df.columns:
            df[column] = ""
    df = df.fillna("")
    base_cols = list(base_columns)
    extra_cols = [col for col in df.columns if col not in base_cols]
    return df[base_cols + extra_cols]


def _ensure_parent(path: Path) -> None:
    if not path.parent.exists():
        path.parent.mkdir(parents=True, exist_ok=True)


def load_records(
    path: Path,
    base_columns: Iterable[str],
    aliases: Dict[str, str] | None = None,
) -> pd.DataFrame:
    """Load a workbook, creating it if necessary."""
    path = Path(path)
    try:
        if path.exists():
            df = pd.read_excel(path, dtype=str).fillna("")
            if aliases:
                df = df.rename(columns=aliases)
        else:
            df = pd.DataFrame(columns=list(base_columns))
            _ensure_parent(path)
            df.to_excel(path, index=False)
    except Exception as exc:  # pragma: no cover - bubbled up to UI
        raise WorkbookError(f"Cannot load workbook '{path}': {exc}") from exc
    return _normalize_dataframe(df, base_columns)


def save_records(df: pd.DataFrame, path: Path, base_columns: Iterable[str]) -> Tuple[bool, str]:
    """Persist records while ensuring base columns exist."""
    path = Path(path)
    try:
        ordered = _normalize_dataframe(df, base_columns)
        _ensure_parent(path)
        ordered.to_excel(path, index=False)
        return True, ""
    except PermissionError as exc:  # pragma: no cover - user feedback in UI
        return False, f"Keine Schreibrechte fuer '{path}'. Bitte Datei schliessen und erneut versuchen. ({exc})"
    except Exception as exc:  # pragma: no cover - user feedback in UI
        return False, f"Fehler beim Speichern von '{path}': {exc}"


def load_employees(path: Path | None = None) -> pd.DataFrame:
    return load_records(
        path or EMPLOYEE_DEFAULT_PATH,
        EMPLOYEE_BASE_COLUMNS,
        EMPLOYEE_COLUMN_ALIASES,
    )


def save_employees(df: pd.DataFrame, path: Path | None = None) -> Tuple[bool, str]:
    return save_records(df, path or EMPLOYEE_DEFAULT_PATH, EMPLOYEE_BASE_COLUMNS)


def load_customers(path: Path | None = None) -> pd.DataFrame:
    return load_records(
        path or CUSTOMER_DEFAULT_PATH,
        CUSTOMER_BASE_COLUMNS,
        CUSTOMER_COLUMN_ALIASES,
    )


def save_customers(df: pd.DataFrame, path: Path | None = None) -> Tuple[bool, str]:
    return save_records(df, path or CUSTOMER_DEFAULT_PATH, CUSTOMER_BASE_COLUMNS)


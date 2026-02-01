"""Streamlit multi-tab application to manage employees and customers."""
from __future__ import annotations

import base64
import io
import os
import re
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Set

import pandas as pd
import streamlit as st

from data_access import (
    CUSTOMER_BASE_COLUMNS,
    CUSTOMER_DEFAULT_PATH,
    EMPLOYEE_BASE_COLUMNS,
    EMPLOYEE_DEFAULT_PATH,
    WorkbookError,
    load_customers,
    load_employees,
    save_customers,
    save_employees,
)
from ui_components import data_table_editor, record_form, render_status_badge

try:
    from docgen_core import (
        list_unsafe_placeholders,
        render_save_docx,
        to_safe_key,
        export_pdf_docx2pdf,
        export_pdf_soffice,
        get_last_pdf_error,
        pdf_capabilities,
    )

    DOC_ENGINE = True
except Exception:  # pragma: no cover - optional dependency
    DOC_ENGINE = False

TEMPLATE_ROOT = Path("templates")
CUSTOMER_TEMPLATE_SUBDIR = TEMPLATE_ROOT / "customers"
EMPLOYEE_DATE_COLUMNS = ["Geburtsdatum", "Arbeitsvertrag", "Anfang", "Ende"]
CUSTOMER_DATE_COLUMNS = ["Letzter_Kontakt", "Naechster_Schritt", "Vertragsdatum", "Unterschriftsdatum"]
LOGO_PATH_DEFAULT = Path("C:/DocGen/Logo_AVORIX.png")
DOCUMENT_OUTPUT_ROOT = Path("dokumente_output")

TICKET_STATUSES = ["Offen", "In Arbeit", "Geschlossen"]

EMPLOYEE_FORM_FIELDS = [
    {"key": "Name", "label": "Name"},
    {"key": "Strasse", "label": "Strasse"},
    {"key": "PLZ", "label": "PLZ"},
    {"key": "Stadt", "label": "Stadt"},
    {"key": "Land", "label": "Land"},
    {"key": "Geburtsdatum", "label": "Geburtsdatum"},
    {"key": "Geburtsort", "label": "Geburtsort"},
    {"key": "Telefon", "label": "Telefon"},
    {"key": "E-Mail", "label": "E-Mail"},
    {"key": "Steuer-ID", "label": "Steuer-ID"},
    {"key": "Sozialversicherungsnr.", "label": "Sozialversicherungsnr."},
    {"key": "Arbeitsvertrag", "label": "Arbeitsvertrag"},
    {"key": "Anfang", "label": "Startdatum"},
    {"key": "Ende", "label": "Enddatum"},
    {"key": "Stundenlohn", "label": "Stundenlohn"},
    {"key": "Urlaub_Jahresanspruch", "label": "Urlaub (Jahresanspruch)"},
    {"key": "Urlaub_Genommen", "label": "Urlaub (genommen)"},
]

CUSTOMER_FORM_FIELDS = [
    {"key": "Firma", "label": "Firma"},
    {"key": "Ansprechpartner", "label": "Ansprechpartner"},
    {"key": "E-Mail", "label": "E-Mail"},
    {"key": "Telefon", "label": "Telefon"},
    {"key": "Adresse", "label": "Adresse"},
    {"key": "PLZ", "label": "PLZ"},
    {"key": "Stadt", "label": "Stadt"},
    {"key": "Land", "label": "Land"},
    {"key": "Vertragsdatum", "label": "Vertragsdatum", "placeholder": "TT.MM.JJJJ"},
    {"key": "Verguetung", "label": "Verguetung"},
    {
        "key": "Aktiv",
        "label": "Kundenstatus",
        "type": "select",
        "options": ["Aktiv", "Inaktiv"],
        "default": "Aktiv",
    },
    {"key": "Unterschriftsdatum", "label": "Unterschriftsdatum", "placeholder": "TT.MM.JJJJ"},
    {
        "key": "Ticket_Status",
        "label": "Ticket-Status",
        "type": "select",
        "options": TICKET_STATUSES,
        "default": "Offen",
    },
    {"key": "Letzter_Kontakt", "label": "Letzter Kontakt"},
    {"key": "Naechster_Schritt", "label": "Naechster Schritt", "type": "text_area"},
    {"key": "Notizen", "label": "Notizen", "type": "text_area"},
]


def _ensure_session_defaults() -> None:
    st.session_state.setdefault("employee_excel_path", str(EMPLOYEE_DEFAULT_PATH))
    st.session_state.setdefault("customer_excel_path", str(CUSTOMER_DEFAULT_PATH))
    st.session_state.setdefault("document_output_root", str(DOCUMENT_OUTPUT_ROOT))


def _render_app_header() -> None:
    logo_html = ""
    if LOGO_PATH_DEFAULT.exists():
        try:
            encoded = base64.b64encode(LOGO_PATH_DEFAULT.read_bytes()).decode("utf-8")
            logo_html = f'<img src="data:image/png;base64,{encoded}" alt="AVORIX Logo">'
        except Exception:
            pass

    st.markdown(
        f"""
        <style>
            .manager-header {{
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 1.5rem;
                margin-bottom: 1.5rem;
            }}
            .manager-header h1 {{
                margin: 0;
                font-size: 2.8rem;
            }}
            .manager-header-right {{
                display: flex;
                align-items: center;
                gap: 1rem;
            }}
            .manager-header-right img {{
                height: 12rem;
                width: auto;
            }}
            .manager-header-year {{
                font-size: 3rem;
                font-weight: 700;
            }}
        </style>
        <div class="manager-header">
            <h1>Manager Suite</h1>
            <div class="manager-header-right">
                {logo_html}
                <span class="manager-header-year">2025</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _get_employee_path() -> Path:
    return Path(st.session_state.get("employee_excel_path", str(EMPLOYEE_DEFAULT_PATH)))


def _get_customer_path() -> Path:
    return Path(st.session_state.get("customer_excel_path", str(CUSTOMER_DEFAULT_PATH)))


def _load_frame(loader, path: Path, fallback_columns: Iterable[str]) -> pd.DataFrame:
    try:
        return loader(path)
    except WorkbookError as exc:
        st.error(str(exc))
        return pd.DataFrame(columns=list(fallback_columns))


def _normalize_row(record: Dict[str, str], columns: Iterable[str], existing: pd.DataFrame) -> Dict[str, str]:
    normalized = {col: record.get(col, "") for col in existing.columns}
    for col in columns:
        normalized.setdefault(col, record.get(col, ""))
    for key, value in record.items():
        normalized.setdefault(key, value)
    return {k: str(v or "") for k, v in normalized.items()}


def _format_dates_for_display(df: pd.DataFrame, columns: Iterable[str]) -> pd.DataFrame:
    """Return a copy of df with the given columns formatted as dd.mm.yyyy strings."""
    formatted = df.copy()
    for column in columns:
        if column in formatted.columns:
            formatted[column] = formatted[column].astype(str).map(_format_date_value)
    return formatted


def _sanitize_filename(text: str, default: str = "document") -> str:
    """Return a filesystem-safe filename component."""
    cleaned = re.sub(r"[\\/:*?\"<>|]+", "_", text.strip())
    cleaned = re.sub(r"\s+", "_", cleaned)
    cleaned = cleaned.strip("._")
    return cleaned or default


def _store_generated_files(
    persist_root: Path,
    context_label: str,
    display_id: str,
    docx_path: Path,
    pdf_path: Path | None,
) -> Path | None:
    """Copy generated documents into a persistent folder structure."""
    try:
        context_slug = "mitarbeiter" if context_label.lower().startswith("mit") else "kunden"
        safe_segment = _sanitize_filename(to_safe_key(display_id) or display_id.replace(" ", "_"))
        base_dir = (persist_root / context_slug / safe_segment).resolve()
        generated_dir = base_dir / "generiert"
        generated_dir.mkdir(parents=True, exist_ok=True)

        def copy_with_suffix(source: Path) -> None:
            target = generated_dir / source.name
            if target.exists():
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                target = generated_dir / f"{source.stem}_{stamp}{source.suffix}"
            shutil.copy2(source, target)

        if docx_path.exists():
            copy_with_suffix(docx_path)
        if pdf_path and pdf_path.exists():
            copy_with_suffix(pdf_path)
        return base_dir
    except Exception as exc:  # pragma: no cover - user feedback
        st.warning(f"Konnte Dokument nicht sichern fuer {display_id}: {exc}")
        return None


def _format_date_value(value: str) -> str:
    """Convert various date inputs into dd.mm.yyyy format."""
    value = (value or "").strip()
    if not value:
        return ""
    if value.lower() in {"nan", "nat"}:
        return ""
    formats = [
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
        "%d.%m.%Y",
        "%d/%m/%Y",
        "%Y/%m/%d",
        "%d.%m.%y",
    ]
    for fmt in formats:
        try:
            return datetime.strptime(value, fmt).strftime("%d.%m.%Y")
        except Exception:  # pragma: no cover - tolerant parsing
            continue
    return value


def _collect_doc_context(row: pd.Series, date_columns: Iterable[str]) -> Dict[str, str]:
    raw = {}
    for key, value in row.items():
        text_value = "" if str(value).lower() == "nan" else str(value)
        if key in date_columns:
            formatted = _format_date_value(text_value)
            raw[key] = formatted or text_value
        else:
            raw[key] = text_value
    ctx = raw.copy()
    for key, value in raw.items():
        ctx[to_safe_key(key)] = value
    ctx["ctx"] = raw
    return ctx


def _list_templates(base_dir: Path) -> List[Path]:
    if not base_dir.exists():
        return []
    return sorted([p for p in base_dir.glob("*.docx") if p.is_file()])


def render_employee_tab() -> None:
    st.subheader("Mitarbeiter")
    path_value = st.text_input(
        "Excel-Datei",
        key="employee_excel_path",
        help="Pfad zur Excel-Datei mit Mitarbeiterdaten.",
    )
    employee_path = Path(path_value or str(EMPLOYEE_DEFAULT_PATH))
    employees = _load_frame(load_employees, employee_path, EMPLOYEE_BASE_COLUMNS)

    if employees.empty:
        st.info("Noch keine Mitarbeiter erfasst. Du kannst unten direkt einen Datensatz anlegen.")

    display_df = _format_dates_for_display(employees, EMPLOYEE_DATE_COLUMNS)
    edited = data_table_editor(display_df, key="employee_table")
    action_cols = st.columns(2)
    with action_cols[0]:
        if st.button("Aenderungen speichern", key="employee_save"):
            ok, message = save_employees(edited, employee_path)
            if ok:
                st.success("Mitarbeiterdaten gespeichert.")
            elif message:
                st.error(message)
    with action_cols[1]:
        if st.button("Excel neu laden", key="employee_reload"):
            st.rerun()

    st.divider()
    st.markdown("### Neuer Mitarbeiter")
    defaults = {}
    new_employee = record_form(EMPLOYEE_FORM_FIELDS, defaults=defaults, form_key="employee_form", submit_label="Mitarbeiter anlegen")
    if new_employee:
        if not new_employee.get("Name"):
            st.warning("Bitte gib mindestens einen Namen an.")
        else:
            normalized = _normalize_row(new_employee, EMPLOYEE_BASE_COLUMNS, edited)
            updated = pd.concat([edited, pd.DataFrame([normalized])], ignore_index=True)
            ok, message = save_employees(updated, employee_path)
            if ok:
                st.success(f"{normalized['Name']} gespeichert.")
                st.rerun()
            elif message:
                st.error(message)


def render_customer_tab() -> None:
    st.subheader("Kundenstammdaten")
    path_value = st.text_input(
        "Excel-Datei",
        key="customer_excel_path",
        help="Pfad zur Excel-Datei mit Kundendaten.",
    )
    customer_path = Path(path_value or str(CUSTOMER_DEFAULT_PATH))
    customers = _load_frame(load_customers, customer_path, CUSTOMER_BASE_COLUMNS)

    if customers.empty:
        st.info("Noch keine Kunden erfasst. Erfasse unten einen ersten Datensatz.")

    display_df = _format_dates_for_display(customers, CUSTOMER_DATE_COLUMNS)
    edited = data_table_editor(display_df, key="customer_table")
    action_cols = st.columns(2)
    with action_cols[0]:
        if st.button("Aenderungen speichern", key="customer_save"):
            ok, message = save_customers(edited, customer_path)
            if ok:
                st.success("Kundendaten gespeichert.")
            elif message:
                st.error(message)
    with action_cols[1]:
        if st.button("Excel neu laden", key="customer_reload"):
            st.rerun()

    st.divider()
    st.markdown("### Neukunde")
    new_customer = record_form(
        CUSTOMER_FORM_FIELDS,
        defaults={"Aktiv": "Aktiv", "Ticket_Status": "Offen"},
        form_key="customer_form",
        submit_label="Kunden anlegen",
    )
    if new_customer:
        if not new_customer.get("Firma"):
            st.warning("Bitte gib mindestens den Firmennamen an.")
        else:
            normalized = _normalize_row(new_customer, CUSTOMER_BASE_COLUMNS, edited)
            updated = pd.concat([edited, pd.DataFrame([normalized])], ignore_index=True)
            ok, message = save_customers(updated, customer_path)
            if ok:
                st.success(f"{normalized['Firma']} gespeichert.")
                st.rerun()
            elif message:
                st.error(message)


def render_documents_tab() -> None:
    st.subheader("Dokumente")

    employees = _load_frame(load_employees, _get_employee_path(), EMPLOYEE_BASE_COLUMNS)
    customers = _load_frame(load_customers, _get_customer_path(), CUSTOMER_BASE_COLUMNS)

    context = st.radio("Datenquelle", ["Mitarbeiter", "Kunden"], horizontal=True)
    st.text_input(
        "Speicherordner fuer generierte Dokumente",
        key="document_output_root",
        help="Basisordner, in dem Dokumente nach Mitarbeiter bzw. Kunde abgelegt werden.",
    )
    output_root_value = (st.session_state.get("document_output_root") or "").strip()
    persist_root = Path(output_root_value) if output_root_value else None

    if context == "Mitarbeiter":
        source_df = employees
        id_column = "Name"
        templates = _list_templates(TEMPLATE_ROOT)
        date_columns = EMPLOYEE_DATE_COLUMNS
    else:
        source_df = customers
        id_column = "Firma"
        template_base = CUSTOMER_TEMPLATE_SUBDIR if CUSTOMER_TEMPLATE_SUBDIR.exists() else TEMPLATE_ROOT
        templates = _list_templates(template_base)
        date_columns = CUSTOMER_DATE_COLUMNS

    if source_df.empty:
        st.info(f"Keine Datensaetze im Bereich {context}. Erfasse zunaechst Eintraege.")
        st.stop()

    names = sorted([str(v) for v in source_df[id_column].fillna("").tolist() if str(v).strip()])
    selected_records = st.multiselect(f"{context} auswaehlen", names, key="doc_selection")
    if not templates:
        st.warning("Keine DOCX-Vorlagen gefunden. Lege Dateien im Ordner `templates/` bzw. `templates/customers/` ab.")
        st.stop()

    template_labels = [tpl.name for tpl in templates]
    selected_templates = st.multiselect("Vorlagen", template_labels, key="doc_templates")

    col1, col2 = st.columns(2)
    with col1:
        st.checkbox("PDF zusaetzlich erzeugen (docx2pdf/LibreOffice erforderlich)", value=False, key="doc_make_pdf")
    with col2:
        if not DOC_ENGINE:
            st.info("DOCX-Engine nicht geladen. Dokumente koennen nur begrenzt erzeugt werden.")
        else:
            capabilities = pdf_capabilities()
            if not capabilities.get("docx2pdf", False):
                st.caption(
                    "PDF-Konvertierung nutzt Fallbacks. Fuer zuverlaessige Ergebnisse bitte Microsoft Word oder LibreOffice installieren."
                )

    if st.button("Dokumente erzeugen", key="doc_generate"):
        if not selected_records:
            st.error("Bitte mindestens einen Datensatz auswaehlen.")
            st.stop()
        if not selected_templates:
            st.error("Bitte mindestens eine Vorlage auswaehlen.")
            st.stop()

        template_map = {tpl.name: tpl for tpl in templates}
        missing_templates = [name for name in selected_templates if name not in template_map]
        if missing_templates:
            st.error(f"Vorlagen nicht gefunden: {', '.join(missing_templates)}")
            st.stop()

        matched_df = source_df[source_df[id_column].isin(selected_records)].copy()
        if matched_df.empty:
            st.error("Keine passenden Datensaetze gefunden.")
            st.stop()

        make_pdf = st.session_state.get("doc_make_pdf", False) and DOC_ENGINE
        _run_document_generation(
            matched_df,
            [template_map[name] for name in selected_templates],
            id_column=id_column,
            date_columns=date_columns,
            make_pdf=make_pdf,
            context_label=context,
            persist_root=persist_root,
        )


def _run_document_generation(
    df: pd.DataFrame,
    templates: List[Path],
    *,
    id_column: str,
    date_columns: Iterable[str],
    make_pdf: bool,
    context_label: str,
    persist_root: Path | None,
) -> None:
    progress = st.progress(0.0)
    total = len(df)
    created: List[Dict[str, str]] = []
    stored_dirs: Set[Path] = set()
    persist_base = persist_root.expanduser() if persist_root else None

    with tempfile.TemporaryDirectory() as workdir:
        template_cache: Dict[str, str] = {}
        for tpl in templates:
            cached_path = os.path.join(workdir, tpl.name)
            shutil.copyfile(tpl, cached_path)
            template_cache[tpl.name] = cached_path

        output_dir = os.path.join(workdir, "output")
        os.makedirs(output_dir, exist_ok=True)

        for index, (_, row) in enumerate(df.iterrows(), start=1):
            raw_identifier = row.get(id_column)
            display_id = str(raw_identifier).strip() if raw_identifier is not None else ""
            if not display_id:
                display_id = f"{context_label}_{index}"
            safe_display = _sanitize_filename(display_id)
            context_data = _collect_doc_context(row, date_columns)
            for template in templates:
                tpl_path = template_cache[template.name]
                unsafe, _ = list_unsafe_placeholders(tpl_path)
                if unsafe:
                    st.warning(f"Vorlage {template.name} enthaelt unsichere Platzhalter: {', '.join(unsafe)}. Uebersprungen.")
                    continue

                stem = _sanitize_filename(Path(template.name).stem.replace(" ", "_"), default="template")
                safe_name = safe_display or stem
                target_folder = os.path.join(output_dir, stem)
                os.makedirs(target_folder, exist_ok=True)
                docx_target = os.path.join(target_folder, f"{stem}_{safe_name}.docx")
                pdf_target = os.path.join(target_folder, f"{stem}_{safe_name}.pdf")

                try:
                    rendered = render_save_docx(tpl_path, context_data, docx_target)
                except Exception as exc:  # pragma: no cover - safe user feedback
                    st.error(f"{display_id} / {template.name}: Fehler beim Generieren ({exc})")
                    continue

                pdf_path = None
                if make_pdf:
                    ok_pdf = export_pdf_docx2pdf(rendered, pdf_target)
                    if not ok_pdf:
                        fallback_reason = get_last_pdf_error().strip()
                        ok_pdf = export_pdf_soffice(rendered, pdf_target)
                        if not ok_pdf and fallback_reason:
                            st.warning(f"PDF-Konvertierung fehlgeschlagen ({template.name} / {display_id}): {fallback_reason}")
                    if ok_pdf:
                        pdf_path = pdf_target

                created.append({"docx": docx_target, "pdf": pdf_path})
                if persist_base:
                    stored = _store_generated_files(
                        persist_base,
                        context_label,
                        display_id,
                        Path(docx_target),
                        Path(pdf_path) if pdf_path else None,
                    )
                    if stored:
                        stored_dirs.add(stored)

            progress.progress(index / max(total, 1))

        if not created:
            st.warning("Keine Dokumente erzeugt.")
            return

        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
            for item in created:
                archive.write(item["docx"], arcname=os.path.relpath(item["docx"], output_dir))
                if item["pdf"]:
                    archive.write(item["pdf"], arcname=os.path.relpath(item["pdf"], output_dir))
        buffer.seek(0)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        st.download_button(
            "Download ZIP",
            data=buffer.getvalue(),
            file_name=f"{context_label}_Dokumente_{stamp}.zip",
        )
        st.success(f"{len(created)} Dokumente erstellt.")
        if stored_dirs:
            unique_paths = sorted(str(path) for path in stored_dirs)
            joined = ", ".join(unique_paths[:3])
            more = "" if len(unique_paths) <= 3 else " ..."
            st.info(f"Zusatz: Dokumente wurden unter {joined}{more} abgelegt.")


def render_reporting_tab() -> None:
    st.subheader("Reporting")
    employees = _load_frame(load_employees, _get_employee_path(), EMPLOYEE_BASE_COLUMNS)
    customers = _load_frame(load_customers, _get_customer_path(), CUSTOMER_BASE_COLUMNS)

    employee_count = int(employees["Name"].astype(str).str.strip().replace("", pd.NA).dropna().shape[0])
    active_customers = customers["Aktiv"].astype(str).str.lower().isin({"aktiv", "ja", "true", "1"}).sum()
    open_tickets = customers["Ticket_Status"].astype(str).str.lower().isin({"offen", "in arbeit"}).sum()

    cols = st.columns(3)
    for column, (label, value) in zip(
        cols,
        [
            ("Mitarbeiter", employee_count),
            ("Aktive Kunden", active_customers),
            ("Offene Tickets", open_tickets),
        ],
    ):
        with column:
            render_status_badge(label, str(value))

    signature_series = pd.to_datetime(customers["Unterschriftsdatum"], dayfirst=True, errors="coerce")
    contract_series = pd.to_datetime(customers["Vertragsdatum"], dayfirst=True, errors="coerce")

    signature_counts = (
        signature_series.dropna().dt.to_period("M").value_counts().sort_index()
    )
    contract_counts = (
        contract_series.dropna().dt.to_period("M").value_counts().sort_index()
    )

    ticket_counts = (
        customers["Ticket_Status"]
        .astype(str)
        .str.strip()
        .replace("", pd.NA)
        .dropna()
        .value_counts()
        .sort_index()
    )

    chart_cols = st.columns(2)
    with chart_cols[0]:
        st.markdown("#### Unterschriftsdaten je Monat")
        if signature_counts.empty:
            st.caption("Keine Unterschriftsdaten vorhanden.")
        else:
            chart_data = signature_counts.rename("Anzahl").to_frame()
            chart_data.index = chart_data.index.astype(str)
            st.bar_chart(chart_data)
    with chart_cols[1]:
        st.markdown("#### Ticket-Status")
        if ticket_counts.empty:
            st.caption("Keine Ticket-Daten vorhanden.")
        else:
            st.bar_chart(ticket_counts)

    st.markdown("#### Vertragsabschluesse je Monat")
    if contract_counts.empty:
        st.caption("Keine Vertragsdaten vorhanden.")
    else:
        contract_chart = contract_counts.rename("Anzahl").to_frame()
        contract_chart.index = contract_chart.index.astype(str)
        st.line_chart(contract_chart)


    st.markdown("#### Urlaubsuebersicht")
    if employees.empty:
        st.caption("Keine Mitarbeitenden fuer die Urlaubsuebersicht vorhanden.")
    else:
        vacation = employees[["Name", "Urlaub_Jahresanspruch", "Urlaub_Genommen"]].copy()
        vacation["Anspruch"] = pd.to_numeric(vacation["Urlaub_Jahresanspruch"], errors="coerce").fillna(0.0)
        vacation["Genommen"] = pd.to_numeric(vacation["Urlaub_Genommen"], errors="coerce").fillna(0.0)
        vacation["Rest"] = (vacation["Anspruch"] - vacation["Genommen"]).clip(lower=0.0)
        st.dataframe(vacation[["Name", "Anspruch", "Genommen", "Rest"]], use_container_width=True)


def render_pipeline_tab() -> None:
    st.subheader("Vertrags- & Signaturplanung")
    customers = _load_frame(load_customers, _get_customer_path(), CUSTOMER_BASE_COLUMNS)
    if customers.empty:
        st.info("Keine Kunden vorhanden.")
        return

    df = customers.copy()
    df["_contract_dt"] = pd.to_datetime(df["Vertragsdatum"], dayfirst=True, errors="coerce")
    df["_signature_dt"] = pd.to_datetime(df["Unterschriftsdatum"], dayfirst=True, errors="coerce")
    today = pd.Timestamp.today().normalize()

    upcoming = df[df["_signature_dt"] >= today].sort_values("_signature_dt")
    overdue = df[(df["_signature_dt"] < today) & df["_signature_dt"].notna()].sort_values("_signature_dt")
    missing = df[df["_signature_dt"].isna()]

    display_columns = [
        "Firma",
        "Ansprechpartner",
        "Vertragsdatum",
        "Unterschriftsdatum",
        "Verguetung",
        "Ticket_Status",
        "Naechster_Schritt",
        "Notizen",
    ]

    def render_table(container, title: str, data: pd.DataFrame) -> None:
        container.markdown(f"#### {title}")
        if data.empty:
            container.caption("Keine Eintraege.")
            return
        available = [col for col in display_columns if col in data.columns]
        container.dataframe(data[available], use_container_width=True)

    col1, col2 = st.columns(2)
    render_table(col1, "Bevorstehende Unterschriften", upcoming.head(10))
    render_table(col2, "Ueberfaellige Unterschriften", overdue.head(10))

    st.markdown("#### Fehlende Unterschriftsdaten")
    if missing.empty:
        st.caption("Alle Datensaetze besitzen ein Unterschriftsdatum.")
    else:
        available_missing = [col for col in display_columns if col in missing.columns]
        st.dataframe(missing[available_missing], use_container_width=True)

    st.markdown("#### Ticket-Uebersicht")
    ticket_filter = st.multiselect(
        "Status filtern",
        options=TICKET_STATUSES,
        default=TICKET_STATUSES,
    )
    filtered = df[df["Ticket_Status"].isin(ticket_filter)]
    available_columns = [col for col in display_columns if col in filtered.columns]
    st.dataframe(filtered[available_columns], use_container_width=True)

    export_df = filtered.drop(columns=["_contract_dt", "_signature_dt"], errors="ignore")
    csv_bytes = export_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        "CSV exportieren",
        data=csv_bytes,
        file_name="pipeline_export.csv",
        mime="text/csv",
    )


def main() -> None:
    st.set_page_config(page_title="Manager Suite", layout="wide")
    _ensure_session_defaults()

    _render_app_header()

    tabs = st.tabs(
        [
            "Mitarbeiter",
            "Kundenstammdaten",
            "Dokumente",
            "Reporting",
            "Ticket-/Sales-Pipeline",
        ]
    )

    with tabs[0]:
        render_employee_tab()
    with tabs[1]:
        render_customer_tab()
    with tabs[2]:
        render_documents_tab()
    with tabs[3]:
        render_reporting_tab()
    with tabs[4]:
        render_pipeline_tab()


if __name__ == "__main__":  # pragma: no cover - Streamlit entry point
    main()

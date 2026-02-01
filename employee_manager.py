# employee_manager.py
# Streamlit-UI: Mitarbeiter erfassen/pflegen -> Excel wird im Hintergrund gepflegt.
# Optional: Dokumente generieren mit docgen_core
import os, io, zipfile, tempfile, base64, shutil
from pathlib import Path
from datetime import datetime
import streamlit as st
import pandas as pd

from data_access import (
    EMPLOYEE_BASE_COLUMNS,
    EMPLOYEE_DEFAULT_PATH,
    WorkbookError,
    load_employees,
    save_employees,
)

# Import der Doc-Engine (optional, nur für Generierung)
try:
    from docgen_core import (
        load_dataframe_autodates, list_unsafe_placeholders, render_save_docx,
        to_safe_key, export_pdf_docx2pdf, export_pdf_soffice, get_last_pdf_error,
        set_pdf_debug, pdf_capabilities
    )
    DOC_ENGINE = True
except Exception:
    DOC_ENGINE = False

EXCEL_PATH_DEFAULT = str(EMPLOYEE_DEFAULT_PATH)
LOGO_PATH_DEFAULT = "C:\\DocGen\\Logo_AVORIX.png"
TEMPLATE_DIR = Path("templates")
DATE_COLUMNS = ["Geburtsdatum", "Arbeitsvertrag", "Anfang", "Ende"]

# Minimales Schema der Excel
BASE_COLUMNS = EMPLOYEE_BASE_COLUMNS

def ensure_excel(path: str) -> pd.DataFrame:
    try:
        return load_employees(Path(path))
    except WorkbookError as exc:
        st.error(str(exc))
        return pd.DataFrame(columns=BASE_COLUMNS)

def save_excel(df: pd.DataFrame, path: str) -> bool:
    ok, message = save_employees(df, Path(path))
    if not ok and message:
        st.error(message)
    return ok

def render_header():
    """Zeigt Logo und Titel auf einer Linie."""
    logo_html = ""
    if os.path.exists(LOGO_PATH_DEFAULT):
        try:
            with open(LOGO_PATH_DEFAULT, "rb") as logo_file:
                encoded = base64.b64encode(logo_file.read()).decode("utf-8")
            logo_html = f'<img src="data:image/png;base64,{encoded}" alt="Logo">'
        except Exception:
            pass
    st.markdown(
        f"""
        <style>
            .app-header {{
                display: flex;
                align-items: center;
                gap: 1.5rem;
                margin-bottom: 1.5rem;
            }}
            .app-header img {{
                height: 11.4rem;
                width: auto;
            }}
            .app-header h1 {{
                margin: 0;
                font-size: 2.8rem;
            }}
            .app-header-year {{
                margin-left: auto;
                font-size: 3.2rem;
                font-weight: 700;
            }}
        </style>
        <div class="app-header">
            {logo_html}
            <h1>Mitarbeiter-Manager</h1>
            <div class="app-header-year">2025</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

def parse_float(s: str) -> float:
    try:
        s = str(s).replace(",", ".").strip()
        return float(s) if s else 0.0
    except Exception:
        return 0.0

def format_date_value(value: str) -> str:
    """Konvertiert Datumstexte ins Format dd.mm.jjjj, falls möglich."""
    value = (value or "").strip()
    if not value:
        return ""
    known_formats = [
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
        "%d.%m.%Y",
        "%d/%m/%Y",
        "%Y/%m/%d",
    ]
    dt_obj = None
    for fmt in known_formats:
        try:
            dt_obj = datetime.strptime(value, fmt)
            break
        except ValueError:
            continue
    if dt_obj is None:
        try:
            parsed = pd.to_datetime(value, dayfirst=True, errors="coerce")
            if not pd.isna(parsed):
                dt_obj = parsed.to_pydatetime()
        except Exception:
            dt_obj = None
    if dt_obj is None:
        return value
    return dt_obj.strftime("%d.%m.%Y")

st.set_page_config(page_title="Mitarbeiter-Manager", layout="wide")
render_header()

# Seitenwahl
tab1, tab2, tab3, tab4 = st.tabs(["Mitarbeiter pflegen", "Excel import/export", "Dokumente generieren", "Urlaub: Abfrage"])

with tab1:
    st.subheader("Mitarbeiter erfassen und pflegen")
    excel_path = st.text_input("Excel-Datei", value=EXCEL_PATH_DEFAULT, help="Wird bei Bedarf automatisch angelegt.")
    df = ensure_excel(excel_path).copy()

    # Formular zur Neueingabe
    with st.expander("Neuen Mitarbeiter anlegen"):
        with st.form("new_emp"):
            col1, col2, col3 = st.columns(3)
            name = col1.text_input("Name*")
            strasse = col2.text_input("Strasse")
            plz = col3.text_input("PLZ")
            stadt = col1.text_input("Stadt")
            land = col2.text_input("Land", value="Deutschland")
            gebdat = col3.text_input("Geburtsdatum (z. B. 01.02.2000)")
            gebort = col1.text_input("Geburtsort")
            tel = col2.text_input("Telefon")
            email = col3.text_input("E-Mail")
            steuer = col1.text_input("Steuer-ID")
            svnr = col2.text_input("Sozialversicherungsnr.")
            arbeitsvertrag = col3.text_input("Arbeitsvertrag (Datum)")
            anfang = col1.text_input("Einsatz Anfang")
            ende = col2.text_input("Einsatz Ende")
            lohn = col3.text_input("Stundenlohn")
            colu1, colu2 = st.columns(2)
            urlaub_anspruch = colu1.text_input("Jahresurlaub (Tage)", value="0")
            urlaub_genommen = colu2.text_input("Bereits genommen (Tage)", value="0")
            submitted = st.form_submit_button("Anlegen")
            if submitted:
                if not name.strip():
                    st.error("Name ist Pflicht.")
                else:
                    new = {
                        "Name": name.strip(),
                        "Strasse": strasse, "PLZ": plz, "Stadt": stadt, "Land": land,
                        "Geburtsdatum": gebdat, "Geburtsort": gebort, "Telefon": tel, "E-Mail": email,
                        "Steuer-ID": steuer, "Sozialversicherungsnr.": svnr,
                        "Arbeitsvertrag": arbeitsvertrag, "Anfang": anfang, "Ende": ende, "Stundenlohn": lohn,
                        "Urlaub_Jahresanspruch": urlaub_anspruch, "Urlaub_Genommen": urlaub_genommen,
                    }
                    df = pd.concat([df, pd.DataFrame([new])], ignore_index=True)
                    if save_excel(df, excel_path):
                        st.success(f"{name} angelegt.")

    st.subheader("Bestehende Mitarbeiter")
    if df.empty:
        st.info("Keine Einträge vorhanden.")
    else:
        # Editierbare Tabelle mit Resturlaubsberechnung (schreibgeschuetzt)
        df_edit = df.copy()
        def _parse(v: str) -> float:
            try:
                return float(str(v).replace(",", ".") or 0)
            except Exception:
                return 0.0
        df_edit["Urlaub_Rest"] = [
            max(0.0, _parse(a) - _parse(g))
            for a, g in zip(df_edit.get("Urlaub_Jahresanspruch", "0"), df_edit.get("Urlaub_Genommen", "0"))
        ]
        edited = st.data_editor(
            df_edit,
            num_rows="dynamic",
            use_container_width=True,
            disabled=["Urlaub_Rest"],
            key="emp_table",
        )
        if st.button("Änderungen speichern"):
            if "Urlaub_Rest" in edited.columns:
                edited = edited.drop(columns=["Urlaub_Rest"])
            if save_excel(edited, excel_path):
                st.success("Gespeichert.")

with tab2:
    st.subheader("Excel importieren oder herunterladen")
    excel_path = st.text_input("Excel-Datei", value=EXCEL_PATH_DEFAULT, key="excel_tab2")
    df = ensure_excel(excel_path).copy()
    # Download
    buf = io.BytesIO()
    df.to_excel(buf, index=False)
    st.download_button("Excel herunterladen", data=buf.getvalue(), file_name="Platzhalter_Perso-Basic.xlsx")
    # Upload/Replace
    up = st.file_uploader("Excel-Datei ersetzen", type=["xlsx"], key="excel_replace")
    if up and st.button("Ersetzen"):
        with open(excel_path, "wb") as f:
            f.write(up.read())
        st.success("Excel ersetzt.")

with tab3:
    st.subheader("Dokumente generieren")
    if not DOC_ENGINE:
        st.info("Dokument-Engine nicht geladen. Lege docgen_core.py neben diese Datei, um zu generieren.")
    excel_path = st.text_input("Excel-Datei", value=EXCEL_PATH_DEFAULT, key="excel_tab3")
    df = ensure_excel(excel_path).copy()
    st.write(f"{len(df)} Datensätze gefunden.")
    st.dataframe(df.head(10))

    uploaded_templates = st.file_uploader("Neue Vorlagen hochladen (.docx)", type=["docx"], accept_multiple_files=True, key="tpls_gen")
    if uploaded_templates:
        saved = []
        for uf in uploaded_templates:
            target = TEMPLATE_DIR / uf.name
            try:
                with open(target, "wb") as f:
                    f.write(uf.read())
                saved.append(uf.name)
            except Exception as exc:
                st.error(f"{uf.name}: Speichern fehlgeschlagen ({exc})")
        if saved:
            saved_list = ", ".join(saved)
            st.success(f"{len(saved)} Vorlage(n) gespeichert: {saved_list}")

    available_templates = []
    for p in TEMPLATE_DIR.glob("*.docx"):
        name = p.name
        if name.lower().endswith(("_legacy.docx", "_alt.docx")):
            continue
        available_templates.append(name)
    available_templates = sorted(available_templates)
    if not available_templates:
        st.info("Noch keine Vorlagen im Ordner `templates` gefunden. Lade oben DOCX-Dateien hoch.")
    else:
        st.markdown("### Vorlagenauswahl pro Mitarbeiter")
        for idx, row in df.iterrows():
            display_name = str(row.get("Name") or f"Mitarbeiter {idx}")
            with st.expander(display_name, expanded=False):
                col_sel_all, col_sel_none = st.columns(2)
                if col_sel_all.button("Alle auswählen", key=f"tpl_sel_all_{idx}"):
                    for tpl in available_templates:
                        st.session_state[f"tpl_{idx}_{tpl}"] = True
                if col_sel_none.button("Alle abwählen", key=f"tpl_sel_none_{idx}"):
                    for tpl in available_templates:
                        st.session_state[f"tpl_{idx}_{tpl}"] = False
                for tpl in available_templates:
                    key = f"tpl_{idx}_{tpl}"
                    if key not in st.session_state:
                        st.session_state[key] = True
                    st.checkbox(tpl, key=key)

    gen_pdf = st.checkbox("Zusätzlich PDF erzeugen", value=True, key="pdf_gen")
    pdf_debug = st.checkbox("PDF-Debugausgabe (Konsole)", value=False, key="pdf_debug")
    selected_rows = st.multiselect("Mitarbeiter auswählen (leer = alle)", options=[f"{i}: {r['Name']}" for i, r in df.iterrows()])

    if st.button("Generieren starten"):
        if not DOC_ENGINE:
            st.error("docgen_core.py fehlt oder konnte nicht importiert werden.")
            st.stop()
        set_pdf_debug(pdf_debug)
        if gen_pdf:
            caps = pdf_capabilities()
            if not caps.get("word") and not caps.get("soffice"):
                st.error("PDF-Konvertierung nicht möglich: Weder Microsoft Word noch LibreOffice erkannt.")
                st.stop()
        if not available_templates:
            st.error("Keine Vorlagen gefunden. Bitte lade zunächst DOCX-Dateien hoch.")
            st.stop()

        if selected_rows:
            idxs = [int(x.split(":")[0]) for x in selected_rows]
        else:
            idxs = list(df.index)

        selected_map = {}
        for idx in idxs:
            chosen = [tpl for tpl in available_templates if st.session_state.get(f"tpl_{idx}_{tpl}", False)]
            if chosen:
                selected_map[idx] = chosen

        if not selected_map:
            st.error("Bitte wähle mindestens eine Vorlage für mindestens einen Mitarbeiter aus.")
            st.stop()

        tpl_files = [TEMPLATE_DIR / name for name in sorted({tpl for tpl_list in selected_map.values() for tpl in tpl_list})]

        with tempfile.TemporaryDirectory() as work:
            tpl_map = {}
            for tpl_path in tpl_files:
                p = os.path.join(work, tpl_path.name)
                shutil.copyfile(tpl_path, p)
                tpl_map[tpl_path.name] = p

            use_indices = list(selected_map.keys())
            use_df = df.loc[use_indices].copy()

            out_root = os.path.join(work, "output")
            os.makedirs(out_root, exist_ok=True)

            made = []
            progress = st.progress(0.0)
            n = max(1, len(use_indices))

            for position, (idx, row) in enumerate(use_df.fillna("").iterrows(), 1):
                templates_for_employee = selected_map.get(idx, [])
                if not templates_for_employee:
                    progress.progress(position / n)
                    continue
                person = (row.get("Name") or f"Person_{position}").strip()
                raw = {}
                for k, v in row.items():
                    original = "" if str(v).lower() == "nan" else str(v)
                    val = original
                    if k in DATE_COLUMNS:
                        formatted = format_date_value(original)
                        val = formatted if formatted else original
                    raw[k] = val
                ctx = raw.copy()
                for k, v in raw.items():
                    ctx[to_safe_key(k)] = v
                ctx["ctx"] = raw

                for tpl_name in templates_for_employee:
                    tpl_path = tpl_map.get(tpl_name)
                    if not tpl_path:
                        continue
                    un, _ = list_unsafe_placeholders(tpl_path)
                    if un:
                        continue

                    stem = Path(tpl_name).stem.replace(" ", "_")
                    out_dir = os.path.join(out_root, stem)
                    os.makedirs(out_dir, exist_ok=True)
                    base = f"{stem}_{person.replace(' ', '_')}"
                    out_docx = os.path.join(out_dir, f"{base}.docx")
                    out_pdf = os.path.join(out_dir, f"{base}.pdf")

                    try:
                        saved = render_save_docx(tpl_path, ctx, out_docx)
                        ok_pdf = False
                        pdf_error = ""
                        if gen_pdf:
                            ok_pdf = export_pdf_docx2pdf(saved, out_pdf)
                            if not ok_pdf:
                                pdf_error = get_last_pdf_error().strip()
                                ok_pdf = export_pdf_soffice(saved, out_pdf)
                                if not ok_pdf and not pdf_error:
                                    pdf_error = "LibreOffice-Konvertierung fehlgeschlagen."
                        if gen_pdf and not ok_pdf:
                            suffix = f" Details: {pdf_error}" if pdf_error else ""
                            st.warning(f"PDF-Konvertierung fehlgeschlagen für {tpl_name} ({person}).{suffix} Bitte Word oder LibreOffice installieren.")
                        made.append((person, tpl_name, saved, out_pdf if gen_pdf and ok_pdf else None))
                    except Exception as exc:
                        st.error(f"{person} / {tpl_name}: Fehler - {exc}")

                progress.progress(position / n)


            if not made:
                st.warning("Keine Dokumente erzeugt.")
            else:
                buf = io.BytesIO()
                with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                    for _, _, docx, pdf in made:
                        z.write(docx, arcname=os.path.relpath(docx, out_root))
                        if pdf:
                            z.write(pdf, arcname=os.path.relpath(pdf, out_root))
                buf.seek(0)
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                st.download_button("Download ZIP", data=buf.getvalue(), file_name=f"Dokumente_{stamp}.zip")
                st.success(f"{len(made)} Dateien bereitgestellt.")

with tab4:
    st.subheader("Urlaubsabfrage")
    excel_path = st.text_input("Excel-Datei", value=EXCEL_PATH_DEFAULT, key="excel_tab4")
    df = ensure_excel(excel_path).copy()
    if df.empty:
        st.info("Keine Mitarbeiter vorhanden.")
    else:
        name = st.selectbox("Mitarbeiter", options=sorted(df["Name"].dropna().astype(str).unique()))
        row = df[df["Name"] == name].head(1)
        if row.empty:
            st.error("Datensatz nicht gefunden.")
        else:
            anspruch = parse_float(row.iloc[0].get("Urlaub_Jahresanspruch", "0"))
            genommen = parse_float(row.iloc[0].get("Urlaub_Genommen", "0"))
            rest = max(0.0, anspruch - genommen)
            st.metric(label=f"Resturlaub {name}", value=f"{rest:.1f} Tage")
            st.write(f"Jahresanspruch: {anspruch:.1f} Tage, bereits genommen: {genommen:.1f} Tage.")
            with st.form("update_urlaub"):
                ua = st.text_input("Jahresurlaub (Tage)", value=str(anspruch))
                ug = st.text_input("Bereits genommen (Tage)", value=str(genommen))
                if st.form_submit_button("Speichern"):
                    df.loc[df["Name"] == name, "Urlaub_Jahresanspruch"] = ua
                    df.loc[df["Name"] == name, "Urlaub_Genommen"] = ug
                    if save_excel(df, excel_path):
                        st.success("Urlaubsdaten aktualisiert.")

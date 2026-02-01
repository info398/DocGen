# app.py
# Streamlit-GUI für den Dokument-Generator
import os, io, zipfile, tempfile
from datetime import datetime
import streamlit as st
import pandas as pd

from docgen_core import (
    load_dataframe_autodates, list_unsafe_placeholders,
    render_save_docx, to_safe_key, export_pdf_docx2pdf, export_pdf_soffice
)

st.set_page_config(page_title="Dokument-Generator", layout="centered")

logo_path = os.path.join(os.path.dirname(__file__), "Logo_AVORIX.png")
if os.path.exists(logo_path):
    logo_col, year_col = st.columns([5, 1])
    with logo_col:
        st.image(logo_path, use_column_width=True)
    with year_col:
        year_col.markdown("<div style='text-align:center;font-size:2rem;font-weight:700;'>2025</div>", unsafe_allow_html=True)

st.title("Dokument-Generator")

with st.sidebar:
    st.markdown("**Schritte**")
    st.markdown("1) Excel hochladen")
    st.markdown("2) Vorlagen wählen")
    st.markdown("3) Flags setzen")
    st.markdown("4) Prüfen/Generieren")

excel_file = st.file_uploader("Excel hochladen (Platzhalter_Perso-Basic.xlsx)", type=["xlsx"])
tpl_files = st.file_uploader("Vorlagen (.docx) auswählen", type=["docx"], accept_multiple_files=True)

flags = st.multiselect(
    "Dokumente erzeugen (per Flag-Spalte in Excel):",
    ["Personalbogen","Teilzeit AV","Minijob AV","RV","IM","SZ","KL","IS","AS","PR"],
    default=["Personalbogen","RV","IM","SZ","KL","IS","AS","PR"]
)

gen_pdf = st.checkbox("Zusätzlich PDF erzeugen", value=True)
only_check = st.checkbox("Nur Templates prüfen (keine Generierung)", value=False)

if st.button("Prüfen / Generieren"):
    if not excel_file or not tpl_files:
        st.error("Excel und mindestens eine Vorlage sind erforderlich.")
        st.stop()

    with tempfile.TemporaryDirectory() as work:
        # Excel speichern
        excel_path = os.path.join(work, "Platzhalter_Perso-Basic.xlsx")
        with open(excel_path, "wb") as f:
            f.write(excel_file.read())

        # Vorlagen speichern
        tpl_map = {}
        for uf in tpl_files:
            p = os.path.join(work, uf.name)
            with open(p, "wb") as f:
                f.write(uf.read())
            tpl_map[uf.name] = p

        # Excel laden
        df = load_dataframe_autodates(excel_path)
        st.success(f"{len(df)} Datensätze geladen.")
        st.dataframe(df.head(20))

        # Template-Check
        issues = []
        for name, path in tpl_map.items():
            unsafe, safe_map = list_unsafe_placeholders(path)
            if unsafe:
                issues.append((name, unsafe, safe_map))
        if issues:
            st.warning("Unsichere Platzhalter gefunden:")
            for name, unsafe, safe_map in issues:
                st.write(f"• {name}: {', '.join(unsafe)}")
                st.json(safe_map)
            if only_check:
                st.stop()
            else:
                st.info("Unsichere Vorlagen werden übersprungen.")

        # Ausgabe sammeln
        out_root = os.path.join(work, "output")
        os.makedirs(out_root, exist_ok=True)

        df = df.fillna("").copy()
        if "Name" in df.columns:
            df = df[df["Name"].astype(str).str.strip() != ""].copy()

        progress = st.progress(0.0)
        made = []
        rows = df.to_dict(orient="records")
        n = max(1, len(rows))

        for i, row in enumerate(rows, 1):
            person = (row.get("Name") or f"Person_{i}").strip()
            # Kontext
            raw = {k: ("" if str(v).lower()=="nan" else str(v)) for k, v in row.items()}
            ctx = raw.copy()
            for k,v in raw.items():
                ctx[to_safe_key(k)] = v
            ctx["ctx"] = raw

            # je Flag
            for flag in flags:
                val = str(row.get(flag, "")).strip().lower()
                if val not in {"x","1","ja","true","yes","y"}:
                    continue

                # Kandidatenzuordnung: "Teilzeit AV" -> Datei, die so beginnt
                candidates = [n for n in tpl_map if n.lower().startswith(flag.lower().replace(" ", "_"))
                              or n.lower().startswith(flag.lower())]
                if not candidates:
                    continue
                tpl_name = sorted(candidates)[0]
                tpl_path = tpl_map[tpl_name]

                # Unsichere Vorlagen überspringen
                un, _ = list_unsafe_placeholders(tpl_path)
                if un:
                    continue

                out_dir = os.path.join(out_root, flag.replace(" ","_"))
                os.makedirs(out_dir, exist_ok=True)
                base = f"{flag.replace(' ','')}_{person.replace(' ','_')}"
                out_docx = os.path.join(out_dir, f"{base}.docx")
                out_pdf  = os.path.join(out_dir, f"{base}.pdf")

                # Render
                try:
                    saved = render_save_docx(tpl_path, ctx, out_docx)
                    ok_pdf = False
                    if gen_pdf:
                        ok_pdf = export_pdf_docx2pdf(saved, out_pdf)
                        if not ok_pdf:
                            ok_pdf = export_pdf_soffice(saved, out_pdf)
                    made.append((person, flag, saved, out_pdf if gen_pdf and ok_pdf else None))
                except Exception as e:
                    st.error(f"{person} / {flag}: Fehler – {e}")

            progress.progress(i/n)

        # ZIP bauen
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
            st.download_button("Download ZIP", data=buf, file_name=f"Dokumente_{stamp}.zip")
            st.success(f"{len(made)} Dateien bereitgestellt.")

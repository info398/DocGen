# -*- coding: utf-8 -*-
"""
docgen_core.py
Kernfunktionen für den Dokument-Generator:
- Excel laden + Datumsnormalisierung
- Platzhalter-Analyse in DOCX-Templates
- Rendering DOCX (+ optionale PDF-Exports)
Plattform: Windows, macOS, Linux
"""

import os, re, sys, time, subprocess, shutil, contextlib, traceback
from pathlib import Path
import pandas as pd
from docxtpl import DocxTemplate

PDF_EXPORT_LAST_ERROR = ""
PDF_DEBUG = False
PDF_DEBUG_LOGGER = print
_PDF_WORD_AVAILABLE = None
_PDF_SOFFICE_AVAILABLE = None


def set_pdf_debug(enabled: bool = True, logger=None):
    """Aktiviert eine Debugausgabe auf der Konsole (Standard: print)."""
    global PDF_DEBUG, PDF_DEBUG_LOGGER
    PDF_DEBUG = bool(enabled)
    if logger is not None:
        PDF_DEBUG_LOGGER = logger
    elif PDF_DEBUG_LOGGER is None:
        PDF_DEBUG_LOGGER = print
    _pdf_debug(f"PDF-Debugmodus {'aktiv' if PDF_DEBUG else 'inaktiv'}")


def _pdf_debug(message: str, exc: Exception | None = None):
    if not PDF_DEBUG:
        return
    try:
        if exc is not None:
            PDF_DEBUG_LOGGER(f"[PDF DEBUG] {message}: {exc}")
            PDF_DEBUG_LOGGER(traceback.format_exc())
        else:
            PDF_DEBUG_LOGGER(f"[PDF DEBUG] {message}")
    except Exception:
        pass


def _set_pdf_error(message: str):
    global PDF_EXPORT_LAST_ERROR
    PDF_EXPORT_LAST_ERROR = message
    if message:
        _pdf_debug(f"Fehlerzustand gesetzt: {message}")


def get_last_pdf_error() -> str:
    """Liefert die letzte Fehlermeldung aus dem PDF-Export (Thread-lokal nicht abgesichert)."""
    return PDF_EXPORT_LAST_ERROR


def pdf_word_available(force_refresh: bool = False) -> bool:
    """Prueft, ob eine Word-Automation verfuegbar ist."""
    global _PDF_WORD_AVAILABLE
    if not force_refresh and _PDF_WORD_AVAILABLE is not None:
        return bool(_PDF_WORD_AVAILABLE)
    try:
        import win32com.client  # type: ignore
    except Exception as exc:
        _pdf_debug("win32com Import fuer Word-Check fehlgeschlagen", exc)
        _PDF_WORD_AVAILABLE = False
        return False

    pythoncom = None
    try:
        import pythoncom  # type: ignore
    except Exception as exc:
        pythoncom = None
        _pdf_debug("pythoncom Import fuer Word-Check fehlgeschlagen", exc)

    word = None
    try:
        if pythoncom is not None:
            try:
                pythoncom.CoInitialize()  # type: ignore[attr-defined]
            except Exception:
                pass
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        _PDF_WORD_AVAILABLE = True
    except Exception as exc:
        _PDF_WORD_AVAILABLE = False
        _pdf_debug("Word-Automation nicht verfuegbar", exc)
    finally:
        if word is not None:
            with contextlib.suppress(Exception):
                word.Quit()
        if pythoncom is not None:
            with contextlib.suppress(Exception):
                pythoncom.CoUninitialize()  # type: ignore[attr-defined]
    return bool(_PDF_WORD_AVAILABLE)


def pdf_soffice_available(force_refresh: bool = False) -> bool:
    """Prueft, ob LibreOffice (soffice) im Pfad verfuegbar ist."""
    global _PDF_SOFFICE_AVAILABLE
    if not force_refresh and _PDF_SOFFICE_AVAILABLE is not None:
        return bool(_PDF_SOFFICE_AVAILABLE)
    exe = shutil.which("soffice")
    if exe:
        _PDF_SOFFICE_AVAILABLE = True
    else:
        _PDF_SOFFICE_AVAILABLE = False
        _pdf_debug("LibreOffice (soffice) wurde nicht gefunden")
    return bool(_PDF_SOFFICE_AVAILABLE)


def pdf_capabilities(force_refresh: bool = False) -> dict:
    """Gibt Auskunft ueber verfuegbare PDF-Engines."""
    return {
        "word": pdf_word_available(force_refresh=force_refresh),
        "soffice": pdf_soffice_available(force_refresh=force_refresh),
    }

# Optional, nur für Template-Analyse
try:
    from docx import Document as DocxReader
except Exception:
    DocxReader = None

# ===== Hilfsfunktionen =====

def to_safe_key(k: str) -> str:
    k = (k or "").strip()
    k = re.sub(r"[^\w]", "_", k, flags=re.UNICODE)  # Leerzeichen/Minus/Sonderz. -> _
    k = re.sub(r"_+", "_", k)
    return k

def truthy(val) -> bool:
    if val is None:
        return False
    s = str(val).strip().lower()
    return s in {"x", "1", "ja", "true", "yes", "y"}

def clean_numeric_string(s: str) -> str:
    s = str(s).strip()
    return re.sub(r"^(\d+)\.0$", r"\1", s)

# --- robuste Datumserkennung pro Zelle ---
DOT_PATTERN    = re.compile(r"^\s*\d{1,2}\.\d{1,2}\.\d{2,4}(\s+\d{2}:\d{2}(:\d{2})?)?\s*$")
ISO_PATTERN    = re.compile(r"^\s*\d{4}-\d{1,2}-\d{1,2}(?:[ T]\d{2}:\d{2}:\d{2})?\s*$")
SLASH_PATTERN  = re.compile(r"^\s*\d{1,2}/\d{1,2}/\d{2,4}\s*$")
SERIAL_PATTERN = re.compile(r"^\s*\d{4,6}\s*$")  # häufige Excel-Serien

def parse_date_cell(text: str) -> str:
    if text is None:
        return ""
    s = str(text).strip()
    if s == "":
        return ""
    try:
        if DOT_PATTERN.match(s):
            d = pd.to_datetime(s, dayfirst=True, errors="coerce")
        elif ISO_PATTERN.match(s):
            d = pd.to_datetime(s, dayfirst=False, errors="coerce")
        elif SLASH_PATTERN.match(s):
            d = pd.to_datetime(s, dayfirst=True, errors="coerce")
            if pd.isna(d):
                d = pd.to_datetime(s, dayfirst=False, errors="coerce")
        elif SERIAL_PATTERN.match(s) and s.isdigit():
            d = pd.to_datetime(int(s), unit="D", origin="1899-12-30", errors="coerce")
        else:
            d = pd.to_datetime(s, dayfirst=True, errors="coerce")
            if pd.isna(d):
                d = pd.to_datetime(s, dayfirst=False, errors="coerce")
        return d.strftime("%d.%m.%Y") if pd.notna(d) else s
    except Exception:
        return s

def fmt_date_series(series: pd.Series) -> pd.Series:
    return series.map(parse_date_cell)

def looks_like_date_column(df: pd.DataFrame, col: str) -> bool:
    EXCLUDE = {"name","straße","strasse","plz","stadt","land","e-mail","email",
               "telefon","geburtsort","steuer-id","sv-nummer","einsatzbereich",
               "stundenlohn"}
    name = str(col).strip().lower()
    if name in EXCLUDE:
        return False
    s = df[col].astype(str).str.strip()
    nonempty = s[s != ""]
    if nonempty.empty:
        return False
    if not nonempty.str.contains(r"\d").any():
        return any(w in name for w in ["datum","von","bis","am","ab","anfang","ende","arbeitsvertrag"])
    d1 = pd.to_datetime(nonempty, dayfirst=True,  errors="coerce")
    d2 = pd.to_datetime(nonempty, dayfirst=False, errors="coerce")
    hit = max(d1.notna().mean(), d2.notna().mean())
    name_hint = any(w in name for w in ["datum","von","bis","am","ab","anfang","ende","arbeitsvertrag"])
    return name_hint or hit >= 0.6

def load_dataframe_autodates(excel_path: str, sheet_name=None) -> pd.DataFrame:
    df = pd.read_excel(excel_path, sheet_name=sheet_name, dtype=str)
    if isinstance(df, dict):
        df = df[list(df.keys())[0]]
    df.rename(columns=lambda c: c.strip() if isinstance(c, str) else c, inplace=True)
    df = df.fillna("").apply(lambda col: col.map(lambda x: "" if str(x).lower()=="nan" else str(x).strip()))
    for col in ["Telefon", "Steuer-ID", "Sozialversicherungsnr."]:
        if col in df.columns:
            df[col] = df[col].map(lambda x: clean_numeric_string(x) if x else "")
    for col in df.columns:
        try:
            if looks_like_date_column(df, col):
                df[col] = fmt_date_series(df[col])
        except Exception:
            pass
    return df

# -------- Template-Check (findet unsichere Platzhalter) --------

PH_RE = re.compile(r"\{\{\s*(.*?)\s*\}\}")

def extract_placeholders_from_docx(docx_path: str):
    if DocxReader is None:
        return set()
    doc = DocxReader(docx_path)
    found = set()

    def scan_text(text: str):
        if not text:
            return
        for m in PH_RE.finditer(text):
            found.add(m.group(1).strip())

    for p in doc.paragraphs:
        txt = "".join(run.text for run in p.runs) or p.text
        scan_text(txt)

    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    txt = "".join(run.text for run in p.runs) or p.text
                    scan_text(txt)
    return found

def list_unsafe_placeholders(docx_path: str):
    unsafe = []
    safe_map = {}
    try:
        phs = extract_placeholders_from_docx(docx_path)
    except Exception:
        phs = set()
    for name in phs:
        if name.startswith("ctx["):
            continue
        if not re.fullmatch(r"\w+", name, flags=re.UNICODE):
            unsafe.append(name)
            safe_map[name] = to_safe_key(name)
    return unsafe, safe_map

# --- Dateiablage ---

def unique_available_path(path: str) -> str:
    base, ext = os.path.splitext(path)
    candidate = path
    i = 1
    while True:
        try:
            if os.path.exists(candidate):
                with open(candidate, "rb+"):
                    pass
                return candidate
            else:
                return candidate
        except Exception:
            candidate = f"{base}_{i}{ext}"
            i += 1

def render_save_docx(tpl_path: str, context: dict, target_path: str) -> str:
    tpl = DocxTemplate(tpl_path)
    tpl.render(context)
    candidate = unique_available_path(target_path)
    try:
        tpl.save(candidate)
        return candidate
    except PermissionError:
        i = 1
        while True:
            alt = f"{os.path.splitext(target_path)[0]}_{i}.docx"
            try:
                tpl.save(alt); return alt
            except PermissionError:
                i += 1

# --- PDF-Export Varianten ---

def export_pdf_docx2pdf(docx_path: str, pdf_path: str) -> bool:
    _set_pdf_error("")
    _pdf_debug(f"docx2pdf Start: {docx_path} -> {pdf_path}")

    if not pdf_word_available():
        _pdf_debug("Word nicht verfuegbar, pruefe LibreOffice")
        if pdf_soffice_available():
            if export_pdf_soffice(docx_path, pdf_path):
                return True
            if not get_last_pdf_error():
                _set_pdf_error("LibreOffice-Konvertierung fehlgeschlagen.")
        else:
            _set_pdf_error("PDF-Konvertierung nicht moeglich: Weder Microsoft Word noch LibreOffice gefunden.")
        return False

    try:
        from docx2pdf import convert as docx2pdf_convert
    except Exception as exc:
        _set_pdf_error(f"docx2pdf nicht verfuegbar ({exc})")
        _pdf_debug("docx2pdf Modul fehlt, versuche Word-Fallback", exc)
        return export_pdf_win32(docx_path, pdf_path)

    output_dir = Path(pdf_path).parent
    output_dir.mkdir(parents=True, exist_ok=True)
    try:
        docx2pdf_convert(docx_path, pdf_path)
    except Exception as exc:
        _set_pdf_error(f"docx2pdf Fehler: {exc}")
        # Word-Automation von docx2pdf kann auf aelteren Office-Versionen mit SaveAs scheitern.
        _pdf_debug("docx2pdf Konvertierung gescheitert, versuche Word-Fallback", exc)
        return export_pdf_win32(docx_path, pdf_path)

    target = Path(pdf_path)
    if target.exists():
        _pdf_debug(f"docx2pdf Erfolg: {target}")
        return True

    # Fallback: docx2pdf may create <docname>.pdf neben der DOCX
    produced = Path(docx_path).with_suffix(".pdf")
    if produced.exists():
        try:
            produced.replace(target)
            return True
        except Exception:
            try:
                shutil.copy2(produced, target)
                produced.unlink(missing_ok=True)
                return target.exists()
            except Exception as exc:
                _set_pdf_error(f"Konnte erzeugtes PDF nicht verschieben/kopieren: {exc}")
                _pdf_debug("Verschieben der von docx2pdf erzeugten Datei fehlgeschlagen", exc)

    if export_pdf_win32(docx_path, pdf_path):
        _pdf_debug("Word-Fallback erfolgreich")
        return True

    if pdf_soffice_available():
        if export_pdf_soffice(docx_path, pdf_path):
            return True

    if not get_last_pdf_error():
        if pdf_soffice_available():
            _set_pdf_error("LibreOffice-Konvertierung fehlgeschlagen.")
        else:
            _set_pdf_error("Keine PDF-Datei erhalten. Word oder LibreOffice nicht verfuegbar.")
        _pdf_debug("PDF-Erstellung fehlgeschlagen, keine Datei vorhanden")
    return False


def export_pdf_win32(docx_path: str, pdf_path: str) -> bool:
    """
    Verwendet eine direkte Word-Automation ueber win32com.
    Damit umgehen wir docx2pdf-spezifische SaveAs-Probleme und koennen Word-Instanzen sauber beenden.
    """
    if not pdf_word_available():
        if not get_last_pdf_error():
            _set_pdf_error("Microsoft Word ist nicht verfuegbar.")
        _pdf_debug("Word-Fallback verworfen, da Word nicht verfuegbar ist")
        return False

    try:
        import win32com.client  # type: ignore
    except Exception as exc:
        _set_pdf_error(f"win32com nicht verfuegbar ({exc})")
        _pdf_debug("win32com konnte nicht importiert werden", exc)
        return False

    pythoncom = None
    try:
        import pythoncom  # type: ignore
    except Exception as exc:
        pythoncom = None
        if not get_last_pdf_error():
            _set_pdf_error(f"pythoncom nicht verfuegbar ({exc})")
        _pdf_debug("pythoncom nicht verfuegbar, fahre ohne explizites COM-Init fort", exc)

    docx_file = Path(docx_path).resolve()
    pdf_file = Path(pdf_path).resolve()
    pdf_file.parent.mkdir(parents=True, exist_ok=True)

    word = None
    try:
        _pdf_debug(f"Starte Word-Automation: {docx_file} -> {pdf_file}")
        if pythoncom is not None:
            try:
                pythoncom.CoInitialize()  # type: ignore[attr-defined]
            except Exception:
                pass

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(str(docx_file), ReadOnly=True)
        # 17 == wdExportFormatPDF
        doc.ExportAsFixedFormat(str(pdf_file), ExportFormat=17, OpenAfterExport=False, OptimizeFor=0)
        doc.Close(False)

        ok = pdf_valid(str(pdf_file))
        if ok:
            _pdf_debug(f"Word-Automation erfolgreich: {pdf_file}")
        else:
            _pdf_debug("Word-Automation meldet Erfolg, aber PDF ist ungueltig")
        return ok
    except Exception as exc:
        _set_pdf_error(f"Word COM-Export fehlgeschlagen ({exc})")
        _pdf_debug("Word-Automation fehlgeschlagen", exc)
        if pdf_file.exists():
            with contextlib.suppress(Exception):
                pdf_file.unlink()
        return False
    finally:
        if word is not None:
            with contextlib.suppress(Exception):
                _pdf_debug("Beende Word-Automation")
                word.Quit()
        if pythoncom is not None:
            with contextlib.suppress(Exception):
                pythoncom.CoUninitialize()  # type: ignore[attr-defined]

def export_pdf_soffice(docx_path: str, out_pdf: str) -> bool:
    """LibreOffice-Headless für macOS/Linux/Windows (falls installiert)."""
    if not pdf_soffice_available():
        if not get_last_pdf_error():
            _set_pdf_error("LibreOffice (soffice) nicht verfuegbar.")
        _pdf_debug("LibreOffice-Fallback verworfen, da soffice nicht gefunden wurde")
        return False
    out_dir = os.path.dirname(out_pdf) or "."
    os.makedirs(out_dir, exist_ok=True)
    exe = "soffice"
    try:
        cmd = [exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path]
        _pdf_debug(f"Starte LibreOffice-Konvertierung: {' '.join(cmd)}")
        rc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False)
        stderr_raw = getattr(rc, "stderr", b"")
        stdout_raw = getattr(rc, "stdout", b"")
        stderr = stderr_raw.decode("utf-8", "ignore") if isinstance(stderr_raw, (bytes, bytearray)) else str(stderr_raw or "")
        stdout = stdout_raw.decode("utf-8", "ignore") if isinstance(stdout_raw, (bytes, bytearray)) else str(stdout_raw or "")
        ok = rc.returncode == 0 and os.path.exists(out_pdf) and os.path.getsize(out_pdf) > 0
        if ok:
            _pdf_debug("LibreOffice-Konvertierung erfolgreich")
        else:
            details = stderr.strip() or stdout.strip() or "keine Ausgaben"
            _pdf_debug(f"LibreOffice-Konvertierung fehlgeschlagen (rc={rc.returncode}): {details}")
        return ok
    except Exception as exc:
        _pdf_debug("LibreOffice-Konvertierung warf eine Ausnahme", exc)
        return False

def pdf_valid(path: str) -> bool:
    try:
        return os.path.exists(path) and os.path.getsize(path) > 0
    except Exception:
        return False

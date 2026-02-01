import sys
import types
from pathlib import Path

import pandas as pd
import pytest
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import docgen_core  # noqa: E402


def test_to_safe_key_basic():
    assert docgen_core.to_safe_key("Name Vorname") == "Name_Vorname"
    assert docgen_core.to_safe_key("Übung-1") == "Übung_1"
    assert docgen_core.to_safe_key(" already_clean ") == "already_clean"


@pytest.mark.parametrize(
    "value,expected",
    [
        ("x", True),
        ("Ja", True),
        ("no", False),
        (None, False),
    ],
)
def test_truthy(value, expected):
    assert docgen_core.truthy(value) is expected


@pytest.mark.parametrize(
    "value,expected",
    [
        ("123.0", "123"),
        ("123.45", "123.45"),
        (" 42 ", "42"),
    ],
)
def test_clean_numeric_string(value, expected):
    assert docgen_core.clean_numeric_string(value) == expected


@pytest.mark.parametrize(
    "text,expected",
    [
        ("09.08.2025", "09.08.2025"),
        ("2025-10-04", "04.10.2025"),
        ("09/08/2025", "09.08.2025"),
        ("", ""),
        (None, ""),
    ],
)
def test_parse_date_cell(text, expected):
    assert docgen_core.parse_date_cell(text) == expected


def test_fmt_date_series_and_looks_like_date_column():
    df = pd.DataFrame(
        {
            "Name": ["Anna", "Bernd"],
            "Arbeitsvertrag": ["2025-09-08", "09/09/2025"],
        }
    )
    assert docgen_core.looks_like_date_column(df, "Arbeitsvertrag") is True
    converted = docgen_core.fmt_date_series(df["Arbeitsvertrag"])
    assert list(converted) == ["08.09.2025", "09.09.2025"]


def test_load_dataframe_autodates(tmp_path):
    df = pd.DataFrame(
        {
            " Name ": ["Alice"],
            "Telefon": ["00123.0"],
            "Geburtsdatum": ["2025-10-04"],
        }
    )
    excel_path = tmp_path / "data.xlsx"
    df.to_excel(excel_path, index=False)

    loaded = docgen_core.load_dataframe_autodates(str(excel_path))

    assert list(loaded.columns) == ["Name", "Telefon", "Geburtsdatum"]
    assert loaded.loc[0, "Telefon"] == "00123"
    assert loaded.loc[0, "Geburtsdatum"] == "04.10.2025"


def create_template(path: Path, text: str):
    doc = Document()
    doc.add_paragraph(text)
    doc.save(path)


def test_extract_and_list_placeholders(tmp_path):
    docx_path = tmp_path / "template.docx"
    create_template(docx_path, "Hallo {{ Name }} und {{ctx['value']}} und {{Vor-Name}}")

    placeholders = docgen_core.extract_placeholders_from_docx(str(docx_path))
    assert {"Name", "ctx['value']", "Vor-Name"}.issubset(placeholders)

    unsafe, mapping = docgen_core.list_unsafe_placeholders(str(docx_path))
    assert "Vor-Name" in unsafe
    assert mapping["Vor-Name"] == "Vor_Name"


def test_unique_available_path(tmp_path):
    target = tmp_path / "file.txt"
    target.write_text("first")
    assert docgen_core.unique_available_path(str(target)) == str(target)


def test_render_save_docx(tmp_path):
    template_path = tmp_path / "tpl.docx"
    create_template(template_path, "Hallo {{ Name }}")
    output_path = tmp_path / "result.docx"

    rendered = docgen_core.render_save_docx(str(template_path), {"Name": "Anna"}, str(output_path))

    assert Path(rendered).exists()
    doc = Document(rendered)
    assert "Anna" in doc.paragraphs[0].text


def test_export_pdf_docx2pdf_success(tmp_path, monkeypatch):
    template_path = tmp_path / "tpl.docx"
    create_template(template_path, "PDF-Test")
    target_pdf = tmp_path / "result.pdf"

    monkeypatch.setattr(docgen_core, "pdf_word_available", lambda force_refresh=False: True)
    monkeypatch.setattr(docgen_core, "pdf_soffice_available", lambda force_refresh=False: False)

    called = {"args": None}

    def fake_convert(source, destination=None):
        called["args"] = (source, destination)
        pdf_out = Path(destination)
        pdf_out.write_bytes(b"%PDF-1.4 test")

    fake_module = types.SimpleNamespace(convert=fake_convert)
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)

    assert docgen_core.export_pdf_docx2pdf(str(template_path), str(target_pdf)) is True
    assert target_pdf.exists()
    assert called["args"][0] == str(template_path)


def test_export_pdf_docx2pdf_fallback(tmp_path, monkeypatch):
    template_path = tmp_path / "tpl.docx"
    create_template(template_path, "Fallback")
    target_pdf = tmp_path / "result.pdf"

    monkeypatch.setattr(docgen_core, "pdf_word_available", lambda force_refresh=False: True)
    monkeypatch.setattr(docgen_core, "pdf_soffice_available", lambda force_refresh=False: False)

    def fake_convert(source, destination=None):
        Path(source).with_suffix(".pdf").write_bytes(b"%PDF-1.4 fallback")

    fake_module = types.SimpleNamespace(convert=fake_convert)
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)

    assert docgen_core.export_pdf_docx2pdf(str(template_path), str(target_pdf)) is True
    assert target_pdf.exists()


def test_export_pdf_docx2pdf_win32_fallback(monkeypatch, tmp_path):
    template_path = tmp_path / "tpl.docx"
    create_template(template_path, "Win32")
    target_pdf = tmp_path / "result.pdf"

    monkeypatch.setattr(docgen_core, "pdf_word_available", lambda force_refresh=False: True)
    monkeypatch.setattr(docgen_core, "pdf_soffice_available", lambda force_refresh=False: False)

    def fake_convert(source, destination=None):
        raise AttributeError("Open.SaveAs")

    called = {"win32": 0}

    fake_module = types.SimpleNamespace(convert=fake_convert)
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)
    monkeypatch.setattr(
        docgen_core,
        "export_pdf_win32",
        lambda docx, pdf: _win32_helper(docx, pdf, called),
    )

    assert docgen_core.export_pdf_docx2pdf(str(template_path), str(target_pdf)) is True
    assert target_pdf.exists()
    assert called["win32"] == 1


def test_export_pdf_docx2pdf_reports_error(monkeypatch, tmp_path):
    template_path = tmp_path / "tpl.docx"
    create_template(template_path, "Fail")
    target_pdf = tmp_path / "result.pdf"

    monkeypatch.setattr(docgen_core, "pdf_word_available", lambda force_refresh=False: True)
    monkeypatch.setattr(docgen_core, "pdf_soffice_available", lambda force_refresh=False: False)

    def fake_convert(source, destination=None):
        raise RuntimeError("Word Automation fehlt")

    fake_module = types.SimpleNamespace(convert=fake_convert)
    monkeypatch.setitem(sys.modules, "docx2pdf", fake_module)
    monkeypatch.setattr(docgen_core, "export_pdf_win32", lambda _docx, _pdf: False)

    assert docgen_core.export_pdf_docx2pdf(str(template_path), str(target_pdf)) is False
    assert "Word Automation fehlt" in docgen_core.get_last_pdf_error()


def _win32_helper(docx, pdf, called):
    Path(pdf).write_bytes(b"%PDF win32")
    called["win32"] += 1
    return True


def test_export_pdf_win32_success(monkeypatch, tmp_path):
    template_path = tmp_path / "tpl.docx"
    create_template(template_path, "Word Export")
    target_pdf = tmp_path / "result.pdf"

    monkeypatch.setattr(docgen_core, "pdf_word_available", lambda force_refresh=False: True)

    class FakeDoc:
        def ExportAsFixedFormat(self, path, ExportFormat, OpenAfterExport=False, OptimizeFor=0):
            Path(path).write_bytes(b"%PDF-1.4 win32")

        def Close(self, *_):
            pass

    class FakeDocuments:
        def Open(self, *_args, **_kwargs):
            return FakeDoc()

    class FakeWord:
        def __init__(self):
            self.Documents = FakeDocuments()
            self.Visible = True
            self.DisplayAlerts = 1

        def Quit(self):
            pass

    def fake_dispatch_ex(name):
        assert name == "Word.Application"
        return FakeWord()

    fake_client = types.SimpleNamespace(DispatchEx=fake_dispatch_ex)
    fake_win32com = types.SimpleNamespace(client=fake_client)
    fake_pythoncom = types.SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)

    monkeypatch.setitem(sys.modules, "win32com", fake_win32com)
    monkeypatch.setitem(sys.modules, "win32com.client", fake_client)
    monkeypatch.setitem(sys.modules, "pythoncom", fake_pythoncom)

    assert docgen_core.export_pdf_win32(str(template_path), str(target_pdf)) is True
    assert target_pdf.read_bytes() == b"%PDF-1.4 win32"


def test_export_pdf_soffice(monkeypatch, tmp_path):
    template_path = tmp_path / "tpl.docx"
    create_template(template_path, "LibreOffice")
    target_pdf = tmp_path / "result.pdf"

    monkeypatch.setattr(docgen_core, "pdf_soffice_available", lambda force_refresh=False: True)

    def fake_run(cmd, stdout, stderr, check):
        Path(target_pdf).write_bytes(b"%PDF mock")
        return types.SimpleNamespace(returncode=0)

    monkeypatch.setattr(docgen_core.subprocess, "run", fake_run)
    assert docgen_core.export_pdf_soffice(str(template_path), str(target_pdf)) is True
    assert target_pdf.exists()


def test_pdf_valid(tmp_path):
    pdf_path = tmp_path / "file.pdf"
    pdf_path.write_bytes(b"content")
    assert docgen_core.pdf_valid(str(pdf_path)) is True
    empty_path = tmp_path / "empty.pdf"
    empty_path.write_bytes(b"")
    assert docgen_core.pdf_valid(str(empty_path)) is False


def test_pdf_capabilities(monkeypatch):
    monkeypatch.setattr(docgen_core, "pdf_word_available", lambda force_refresh=False: True)
    monkeypatch.setattr(docgen_core, "pdf_soffice_available", lambda force_refresh=False: False)
    caps = docgen_core.pdf_capabilities()
    assert caps == {"word": True, "soffice": False}


def test_export_pdf_docx2pdf_without_engines(monkeypatch, tmp_path):
    template_path = tmp_path / "tpl.docx"
    create_template(template_path, "No Engines")
    target_pdf = tmp_path / "result.pdf"

    monkeypatch.setattr(docgen_core, "pdf_word_available", lambda force_refresh=False: False)
    monkeypatch.setattr(docgen_core, "pdf_soffice_available", lambda force_refresh=False: False)

    assert docgen_core.export_pdf_docx2pdf(str(template_path), str(target_pdf)) is False
    assert "weder microsoft word noch libreoffice" in docgen_core.get_last_pdf_error().lower()

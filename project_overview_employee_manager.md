# Employee Manager mit Urlaubsverwaltung und Dokumentgenerator

## Ziel
Ein einheitliches Tool zur Pflege von Mitarbeiterdaten sowie zur automatischen Generierung von Dokumenten (Arbeitsvertraege, Belehrungen, Unterweisungen usw.) und zur Verwaltung bzw. Abfrage von Urlaubsanspruechen.

---

## Projektstruktur

```
C:\DocGen\
|-- employee_manager_urlaub.py      # Hauptoberflaeche (Streamlit-GUI)
|-- docgen_core.py                  # Kernlogik fuer Dokumentgenerierung
|-- Platzhalter_Perso-Basic.xlsx    # Automatisch erzeugte Datenbank
|-- templates\                      # (optional) DOCX-Vorlagen
`-- .venv\                          # Virtuelle Umgebung
```

---

## Installation

### 1. Virtuelle Umgebung erstellen
```powershell
cd C:\DocGen
python -m venv .venv
.\.venv\Scripts\activate
```

### 2. Abhaengigkeiten installieren
```powershell
pip install --upgrade pip
pip install streamlit pandas openpyxl docxtpl python-docx docx2pdf
```

### 3. Optional (fuer PDF-Export ausserhalb von Windows)
```bash
sudo apt install libreoffice
# oder auf macOS
brew install --cask libreoffice
```

---

## Start

```powershell
streamlit run employee_manager_urlaub.py
```
Der Browser oeffnet sich automatisch unter **http://localhost:8501**.

---

## Funktionen

### Tab "Mitarbeiter pflegen"
- Formular zur Erfassung neuer Mitarbeiter.
- Automatische Speicherung in `Platzhalter_Perso-Basic.xlsx`.
- Spalten: Name, Adresse, Geburtsdaten, Kontakt, Vertragsdaten, Urlaubsdaten, Dokument-Flags.
- Berechnung und Anzeige des Resturlaubs (Anspruch minus genommener Urlaub).
- Laufende Nummerierung (wird nicht in der Excel gespeichert).

### Tab "Excel import/export"
- Bestehende Excel-Datei herunterladen oder durch eine neue ersetzen.

### Tab "Dokumente generieren"
- Upload von DOCX-Vorlagen mit Platzhaltern (Jinja2-Syntax `{{Name}}`, `{{Anfang}}` usw.).
- Auswahl von Mitarbeitern, Generierung als `.docx` und optional `.pdf`.
- Export aller generierten Dateien als ZIP.

### Tab "Urlaub: Abfrage"
- Direkte Abfrage eines Mitarbeiters.
- Anzeige von Jahresurlaub, genommenem Urlaub und Resturlaub.
- Schnellaenderung von Urlaubsdaten mit anschliessendem Speichern in Excel.

---

## Dateien

### employee_manager_urlaub.py
Haupt-GUI mit Tabs fuer Datenpflege, Export, Dokumentenerzeugung und Urlaubsabfrage. Alle Eingaben werden in einer zentralen Excel-Datei verwaltet.

### docgen_core.py
Kernlogik fuer:
- Template-Validierung (unsichere Platzhalter erkennen)
- DOCX-Rendering mit `docxtpl`
- PDF-Export ueber `docx2pdf` (Windows) oder `LibreOffice` (Linux/macOS)

---

## Datenschema (Excel)
| Spalte | Bedeutung |
|--------|-----------|
| Name | Mitarbeitername |
| Strasse / PLZ / Stadt / Land | Adresse |
| Geburtsdatum / Geburtsort | persoenliche Daten |
| Telefon / E-Mail | Kontakt |
| Steuer-ID / Sozialversicherungsnr. | Pflichtangaben |
| Arbeitsvertrag / Anfang / Ende | Vertragsdaten |
| Stundenlohn | Bruttostundenlohn |
| Urlaub_Jahresanspruch | z. B. 26 |
| Urlaub_Genommen | z. B. 5 |
| Personalbogen, Teilzeit AV, RV, ... | Dokument-Flags fuer Generierung |

---

## Beispielhafte Nutzung

1. App starten (`streamlit run employee_manager_urlaub.py`)
2. Mitarbeiter hinzufuegen
3. Excel automatisch erzeugen lassen
4. DOCX-Vorlagen hochladen
5. ZIP mit personalisierten Dokumenten herunterladen

---

## Naechste Ausbaustufen

- Filter (nach Standort, Qualifikation, Beschaeftigungsart)
- Automatische Erinnerungen fuer Vertragsende
- Export einzelner Mitarbeiter als ZIP
- Rechteverwaltung (z. B. Admin / HR-Benutzer)
- Logging-Funktion fuer Aenderungen

---

## Hinweise

- Alle Aenderungen werden sofort in die Excel geschrieben.
- Urlaubsdaten koennen jederzeit ueber die GUI korrigiert werden.
- Fuer PDF-Generierung unter Linux/macOS wird LibreOffice benoetigt.
- Platzhalter muessen exakt den Spaltennamen entsprechen (`{{Name}}`, `{{PLZ}}`, `{{Arbeitsvertrag}}`).

---

**Autor:** Codex-kompatible Version (Stand 2025-10-16)  
**Lizenz:** Internes Projekt der A+G-Software | Projekt-Hub

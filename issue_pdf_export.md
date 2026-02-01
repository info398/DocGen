# Offenes Problem: PDF-Generierung schlägt fehl

## Beobachtung
- Bei der Dokument-Erzeugung werden aktuell nur DOCX-Dateien in das ZIP aufgenommen.
- Erwartet würde zusätzlich eine PDF pro ausgewählter Vorlage erstellt.
- Im Log bzw. in der UI erfolgt kein Fehlerabbruch; PDFs fehlen einfach.

## Umfeld
- Windows 10, Python 3.13, `docx2pdf` installiert.
- `docgen_core.export_pdf_docx2pdf` verwendet `docx2pdf.convert`.

## Bereits unternommene Schritte
1. **Format-Normalisierung (17.10.)**  
   Anpassungen in `employee_manager.py` für Datumsformatierung vorgenommen; keine direkte Auswirkung auf PDFs.
2. **Fallback für fehlende Zieldatei**  
   `docgen_core.export_pdf_docx2pdf` erweitert: Wenn `docx2pdf` die Datei neben dem DOCX ablegt, wird sie in das Ziel verschoben. Ergebnis: Funktion lieferte dennoch `False`, PDF weiterhin nicht im ZIP.
3. **Test mit minimalem DOCX (17.10., 12:40)**  
   Direktes Aufrufen von `docx2pdf.convert` in einer Testumgebung erzeugt `AttributeError: Open.SaveAs` (COM-Automation). Hinweis, dass Microsoft Word nicht installiert oder nicht für Automation freigeschaltet ist.
4. **Warnung in UI (17.10., 12:50)**  
   `employee_manager.py` erweitert: Bei gescheiterter Konvertierung erscheint eine `st.warning`, dass Word/LibreOffice fehlt.
5. **Alternative Konvertierungsschnittstelle**  
   `docgen_core.export_pdf_docx2pdf` erneut umgestellt: `convert(docx, pdf)` und Fallback auf Verschieben/Kopieren. Abschlusstest zeigt, dass `docx2pdf` zwar eine PDF erzeugt, aber nur bei vorhandener Word-Automation.

## Aktueller Befund
- Ohne installierte bzw. automatisierbare MS-Office-Instanz bleibt `docx2pdf` wirkungslos.
- Alternative `export_pdf_soffice` würde LibreOffice benötigen; auf dem Testsystem nicht vorhanden.

## Nächste mögliche Schritte
- MS Office installieren oder LibreOffice + Pfad prüfen.
- Alternativen wie `python-docx` + `pdfkit` prüfen, falls Office nicht gewünscht ist.

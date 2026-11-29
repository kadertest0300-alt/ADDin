# DocKit

Kleines Word-Add-in für gemeinsames Arbeiten an längeren Dokumenten in Word Online.

- **Import:** Abschnitte aus einer JSON-Importdatei (Text, Fußnoten, Tabellen, Abbildungen, Literatur) im Format der Dokumentvorlage einfügen.
- **Stil:** Passagen regelbasiert auf Floskeln, Füllwörter, Typografie und Satzrhythmus prüfen. Pro Fundstelle *Zeigen / Ersetzen / Ignorieren*.
- **Format:** Formatvorlagen setzen, Text auf Fließtext zurücksetzen, Dokument auf Formalia prüfen.

Läuft komplett im Browser, keine Netzwerkaufrufe.

## Einrichtung

```bash
node tools/build-manifest.mjs https://<name>.github.io/<repo>
```

Word Online → **Einfügen → Add-ins → Meine Add-ins → Mein Add-in hochladen** → `manifest.xml`.

Hilfsskripte (Python, `pip install pdfplumber python-docx`):

```bash
python3 tools/extract_pdf.py quelle.pdf -o import.json
python3 tools/make_template.py alte_vorlage.docx konfiguration.json -o vorlage.docx
```

## Entwicklung

```bash
npm test
npm run serve   # http://localhost:3000/taskpane.html (Testmodus ohne Word)
```

# Technische Details

Ergänzung zur [README](../README.md) für alle, die den Code lesen oder ändern wollen.

Dieses Projekt liest eine Excel-Datei und erzeugt daraus PPTX-Dateien,
in denen jede Excel-Zeile einer Folie entspricht. Die Folien basieren auf einem
PPTX-Template mit `{{variablenname}}`-Platzhaltern.

## Ziel

```
input_xlsx/<datei>.xlsx + input_pptx/template.pptx
    → output_pptx/<datei>.pptx        (1 Sheet, 1 Zeile = 1 Folie)
    → output_pptx/<datei>_<nr>_<sheet>.pptx   (pro Sheet eine Datei)
```

## Stack

| Paket            | Zweck                              | Lizenz       |
|------------------|------------------------------------|--------------|
| `xlsx`           | Excel-Datei einlesen (SheetJS)     | Apache-2.0   |
| `pizzip`         | ZIP-Manipulation für PPTX          | MIT          |
| `docxtemplater`  | `{{platzhalter}}` ersetzen         | MIT          |

`xlsx` wird **nicht** aus der npm-Registry bezogen, sondern als gepatchte
Version direkt von der SheetJS-CDN (siehe Setup). Die Registry-Version (0.18.5)
ist veraltet und hat bekannte Schwachstellen (Prototype Pollution, ReDoS).

## Projektstruktur

```
xlsx2PPTX/
├── README.md
├── docs/TECHNIK.md    # diese Datei
├── package.json
├── xlsx2PPTX.js       # Hauptscript (maßgebliche Implementierung)
├── input_xlsx/        # Eingabe: Excel-Dateien
├── input_pptx/        # Template(s), Default: template.pptx
├── examples/          # zwei Beispiele: Eingabe-Excel, Template und erzeugtes Ergebnis
│                      #   beispiel.xlsx + template.pptx → beispiel-ergebnis.pptx
│                      #   beispiel-prozess.xlsx + beispiel-prozess-template.pptx
│                      #     → beispiel-prozess-ergebnis.pptx (Excel stammt aus bpmn2XLSX)
└── output_pptx/       # Ergebnis (wird generiert, via .gitignore ignoriert)
```

## Setup

```bash
npm install
```

`npm install` lädt `xlsx` direkt von `cdn.sheetjs.com` (in package.json als
URL hinterlegt) – funktioniert also nur mit Netzwerkzugriff auf die CDN.
Node.js ≥ 18 vorausgesetzt. Kein Build-Schritt nötig (ESM direkt).

## Ausführen

```bash
node xlsx2PPTX.js <excel-datei.xlsx> [template.pptx]
```

- `<excel-datei.xlsx>`: Dateiname (wird in `input_xlsx/` gesucht) oder Pfad
- `[template.pptx]`: optional, Default `input_pptx/template.pptx`

Beispiele:

```bash
node xlsx2PPTX.js examples/beispiel.xlsx examples/template.pptx
# → output_pptx/beispiel.pptx (ein Blatt, 3 Folien)

node xlsx2PPTX.js "Schulungsplan 2026.xlsx"
# → output_pptx/Schulungsplan 2026_1_Grundlagen.pptx,
#   output_pptx/Schulungsplan 2026_2_Vertiefun.pptx, ...
```

## Output-Namenskonvention

- **Ein Sheet:** Output-Name = Input-Name mit `.pptx` statt `.xlsx`.
- **Mehrere Sheets:** pro Sheet eine Datei mit Suffix
  `_<lfd. Nr>_<Sheetname auf 10 Zeichen gekürzt>`.
  Für Dateinamen unzulässige Zeichen (`\ / : * ? " < > |`) im Sheetnamen
  werden durch `_` ersetzt. Leere Sheets werden mit Warnung übersprungen.

## Template-Konvention

- Platzhalter in beliebigen Text-Boxen als `{{spaltenname}}` (doppelte Klammern).
  docxtemplater wird in `xlsx2PPTX.js` entsprechend mit den Delimitern `{{`/`}}`
  konfiguriert (Default wären einfache `{ }`).
- Spaltennamen in Excel (erste Zeile) müssen exakt den Platzhalternamen entsprechen.
- Groß-/Kleinschreibung beachten.
- Leerzeichen im Spaltennamen sind zulässig, `{{Weitere Annotationen}}` wird korrekt ersetzt.
- Leere Zellen liefert `sheet_to_json` gar nicht erst als Schlüssel mit. Ohne `nullGetter`
  schreibt docxtemplater dafür die Zeichenkette `undefined` auf die Folie — deshalb ist in
  `renderSlide` `nullGetter: () => ""` gesetzt.

Beispiel Template-Text:
```
{{titel}}
{{beschreibung}}
{{datum}}
```

Beispiel Excel (erste Zeile = Header):
| titel   | beschreibung | datum      |
|---------|--------------|------------|
| Folie 1 | Text A       | 01.01.2025 |
| Folie 2 | Text B       | 02.01.2025 |

## Funktionsweise (Kurzüberblick)

Maßgeblich ist `xlsx2PPTX.js`. Ablauf:

1. **fs für SheetJS registrieren:** Die SheetJS-ESM-Build bindet `fs` nicht
   automatisch ein → `XLSX.set_fs(fs)` ist nötig, sonst schlägt `readFile` fehl.
2. **Excel einlesen:** Workbook laden, je Sheet die Zeilen als JSON.
3. **Template befüllen:** pro Zeile das Template mit docxtemplater rendern
   (eine Folie pro Zeile).
4. **Folien mergen:** alle gerenderten Einzel-Folien zu einer PPTX
   zusammenführen. Dabei drei Stellen aktualisieren:
   - `ppt/presentation.xml` (`<p:sldIdLst>`) – neue `sldId` je Folie,
   - `ppt/_rels/presentation.xml.rels` – neue Relationship je Folie,
   - `[Content_Types].xml` – `Override` je Folie.

   **Wichtig (sonst korrupte PPTX):** Neue `rId`s und `sldId`s müssen
   kollisionsfrei vergeben werden – also oberhalb der bereits im Template
   belegten Maximalwerte. Im Template sind `rId1`–`rId6` schon belegt
   (slideMaster, slide1, presProps, viewProps, theme, tableStyles); naive
   Vergabe ab `rId2` überschreibt diese und lässt PowerPoint die ersten
   Folien verwerfen.
5. **Schreiben:** pro Sheet eine Datei nach `output_pptx/`.

## Bekannte Einschränkung: Eingebettete Medien

Der XML-Merge funktioniert zuverlässig, solange Folien nur auf Ressourcen
verweisen, die bereits in der Basis-PPTX vorhanden sind (Fonts, Layouts, Theme).

Wenn das Template Folien mit **eingebetteten Bildern** enthält, müssen diese
zusätzlich behandelt werden (aktuell nicht implementiert):

1. Bild-Dateien aus `ppt/media/` der Quell-ZIP in die Basis-ZIP kopieren
2. Neue Einträge in `ppt/_rels/presentation.xml.rels` anlegen
3. `[Content_Types].xml` um den neuen Medientyp ergänzen

## Fehlerbehandlung

Häufige Fehler und Ursachen:

| Fehler | Ursache |
|--------|---------|
| `Cannot access file ...` von xlsx | `XLSX.set_fs(fs)` fehlt (SheetJS-ESM-Build) |
| `Duplicate open/close tag` von docxtemplater | Delimiter-Konfiguration `{{`/`}}` fehlt oder Platzhalter nicht geschlossen |
| `Error: Multi error` von docxtemplater | Platzhalter im Template nicht geschlossen (`{{name` statt `{{name}}`) |
| Leere Folien | Spaltennamen in Excel stimmen nicht mit Platzhaltern überein |
| Nur 1 Folie in Output | `presentation.xml`-Merge fehlgeschlagen — XML-Struktur des Templates prüfen |
| „Muss repariert werden" beim Öffnen | `[Content_Types].xml`-Override je Folie fehlt |
| Erste Folien fehlen nach Reparatur | `rId`/`sldId`-Kollision mit bereits belegten Template-IDs |
| Korrupte PPTX | Template enthält eingebettete Medien → siehe Abschnitt oben |

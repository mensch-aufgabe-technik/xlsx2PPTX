# xlsx2PPTX

Erzeugt aus einer Excel-Tabelle eine PowerPoint-Datei: **eine Zeile = eine Folie**. Die Folien
entstehen aus einem PPTX-Template mit `{{platzhalter}}`, die Spaltennamen der Excel-Datei sind
die Platzhalternamen.

Gedacht für den wiederkehrenden Fall, dass eine Liste in Folien überführt werden muss —
Schulungsunterlagen, Arbeitsanweisungen, Produktkarten, Teilnehmerlisten. Statt Copy-and-paste
pflegt man die Inhalte in Excel und lässt die Folien erzeugen.

## Voraussetzungen

- Node.js ≥ 18
- Netzwerkzugriff bei der Installation (siehe unten)

## Installation

```bash
git clone https://github.com/mensch-aufgabe-technik/xlsx2PPTX.git
cd xlsx2PPTX
npm install
```

`npm install` lädt `xlsx` (SheetJS) **nicht aus der npm-Registry**, sondern als Tarball direkt
von `cdn.sheetjs.com` — so in `package.json` hinterlegt. Grund: die Registry-Version 0.18.5 ist
veraltet und hat bekannte Schwachstellen (Prototype Pollution, ReDoS). Hinter einer
Firmen-Registry, die URL-Abhängigkeiten blockiert, schlägt die Installation deshalb fehl.

## Ausprobieren

Zwei Beispiele liegen bei. Das erste zeigt den Mechanismus:

```bash
node xlsx2PPTX.js examples/beispiel.xlsx examples/template.pptx
# → output_pptx/beispiel.pptx mit 3 Folien
```

Das zweite zeigt den eigentlichen Anwendungsfall — eine Arbeitsanweisung, Schritt für Schritt:

```bash
node xlsx2PPTX.js examples/beispiel-prozess.xlsx examples/beispiel-prozess-template.pptx
# → output_pptx/beispiel-prozess.pptx mit 6 Folien
```

Wer nur sehen will, was dabei herauskommt, ohne etwas zu installieren: die fertigen Foliensätze
liegen als `examples/beispiel-ergebnis.pptx` und `examples/beispiel-prozess-ergebnis.pptx` bei.
Beide sind erzeugte Dateien — maßgeblich sind Template und Tabelle daneben.

Die Datei `examples/beispiel-prozess.xlsx` ist nicht von Hand gebaut, sondern die unveränderte
Ausgabe von [bpmn2XLSX](https://github.com/mensch-aufgabe-technik/bpmn2XLSX) für dessen
Beispielprozess. Die Spalten dieser Ausgabe — `Reihenfolge`, `Name`, `Typ`, `Rolle`,
`Dokumentation`, `Annotation`, `Weitere Annotationen` — sind genau die Platzhalter des
mitgelieferten Templates.

## Verwendung

```bash
node xlsx2PPTX.js <excel-datei.xlsx> [template.pptx]
```

- `<excel-datei.xlsx>` — Pfad, oder Dateiname innerhalb von `input_xlsx/`
- `[template.pptx]` — optional, Default `input_pptx/template.pptx`

Die Ausgabe landet in `output_pptx/`:

| Fall | Ergebnis |
|---|---|
| Ein Arbeitsblatt | `<name>.pptx` |
| Mehrere Arbeitsblätter | je Blatt `<name>_<nr>_<blattname gekürzt>.pptx` |

Unzulässige Zeichen in Blattnamen (`\ / : * ? " < > |`) werden zu `_`, leere Blätter mit
Warnung übersprungen.

## Template-Konvention

Platzhalter stehen als `{{spaltenname}}` in beliebigen Textfeldern der ersten Folie:

```
{{titel}}
{{beschreibung}}
{{datum}}
```

Die zugehörige Excel-Datei:

| titel | beschreibung | datum |
|---|---|---|
| Kickoff | Ziele, Rollen und Termine abstimmen. | 02.03.2026 |
| Analyse | Ist-Prozess aufnehmen und Engpässe benennen. | 16.03.2026 |

Regeln:

- Spaltennamen der ersten Zeile müssen den Platzhaltern **exakt** entsprechen, Groß- und
  Kleinschreibung inbegriffen
- Leerzeichen in Spaltennamen sind erlaubt: `{{Weitere Annotationen}}` funktioniert
- Fehlt eine Spalte oder ist die Zelle leer, bleibt der Platzhalter leer — es erscheint kein
  Platzhaltertext auf der Folie
- Ein Platzhalter muss innerhalb eines Textlaufs liegen. Wer ihn in PowerPoint zeichenweise
  formatiert, zerlegt ihn — dann greift die Ersetzung nicht

Ein gebrauchsfertiges Beispiel-Template liegt in `examples/template.pptx`.

## Bekannte Einschränkung: eingebettete Bilder

Der Merge fügt Folien über die XML-Struktur der PPTX zusammen. Das funktioniert zuverlässig,
solange die Folien nur auf Ressourcen verweisen, die bereits in der Basisdatei vorhanden sind —
Layouts, Theme, Schriften. Enthält das Template Folien mit **eingebetteten Bildern**, werden
diese derzeit nicht mitkopiert; das Ergebnis kann dann von PowerPoint als reparaturbedürftig
gemeldet werden.

Weitere technische Details, Fehlerbilder und ihre Ursachen stehen in
[docs/TECHNIK.md](docs/TECHNIK.md).

## Passt dazu

Zusammen mit [bpmn2XLSX](https://github.com/mensch-aufgabe-technik/bpmn2XLSX) ergibt sich die
Kette **BPMN → Excel → Foliensatz**:

```bash
# 1. Prozessmodell zu Tabelle
node ../bpmn2XLSX/bpmn2xlsx.mjs prozess.bpmn

# 2. Tabelle zu Arbeitsanweisung
node xlsx2PPTX.js ../bpmn2XLSX/output_xlsx/prozess.xlsx examples/beispiel-prozess-template.pptx
```

Aus dem Modell wird eine Foliensatz-Arbeitsanweisung, ohne dass jemand Inhalte abtippt. Wer das
Diagramm ändert, erzeugt die Folien neu — die Quelle bleibt eindeutig.

## Abhängigkeiten

| Paket | Zweck | Lizenz |
|---|---|---|
| [xlsx](https://sheetjs.com) (SheetJS) | Excel einlesen | Apache-2.0 |
| [pizzip](https://github.com/open-xml-templating/pizzip) | ZIP-Verarbeitung der PPTX | MIT oder GPL-3.0 |
| [docxtemplater](https://docxtemplater.com) | Platzhalter ersetzen | MIT |

## Status und Support

Dieses Werkzeug ist intern bei der [Managentis GmbH](https://managentis.com) entstanden und wird
hier als Quellcode bereitgestellt, weil es anderen nützlich sein kann.

**Es gibt keinen Support, keine Roadmap und keine Gewährleistung.** Issues und Pull Requests
werden gelesen, aber es wird weder eine Reaktion noch eine Bearbeitung zugesagt. Wer das
Werkzeug produktiv einsetzen will, sollte damit rechnen, es selbst zu pflegen — dafür ist es
MIT-lizenziert.

Sicherheitsrelevante Funde bitte nicht als Issue, sondern wie in [SECURITY.md](SECURITY.md)
beschrieben melden.

## Lizenz

[MIT](LICENSE) · © 2026 Managentis GmbH

Entstanden im Bereich **Mensch Aufgabe Technik** der Managentis GmbH —
[managentis.com/menschaufgabetechnik](https://managentis.com/menschaufgabetechnik/)

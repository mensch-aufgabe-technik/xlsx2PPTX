# Sicherheit

## Schwachstellen melden

Sicherheitsrelevante Funde bitte **nicht** als öffentliches Issue anlegen, sondern über
[managentis.com/kontakt](https://managentis.com/kontakt/) melden. Eine Rückmeldung erfolgt,
sobald es der Projektbetrieb zulässt — eine feste Reaktionszeit wird nicht zugesagt.

## Unterstützte Versionen

Gepflegt wird ausschließlich der aktuelle Stand des `main`-Branch. Für ältere Stände gibt es
keine Rückportierungen.

## Bekannte Rahmenbedingungen

- Das Werkzeug verarbeitet lokale Dateien und stellt zur Laufzeit **keine Netzwerkverbindungen** her.
- `npm install` lädt `xlsx` (SheetJS) von `cdn.sheetjs.com` statt aus der npm-Registry. Grund:
  die Registry-Version 0.18.5 ist veraltet und hat bekannte Schwachstellen
  (Prototype Pollution, ReDoS). Wer der CDN nicht vertraut, prüft das Paket vor der Installation.
- Excel- und PowerPoint-Dateien aus unbekannter Quelle sollten grundsätzlich nicht ungeprüft
  verarbeitet werden — das gilt für dieses Werkzeug wie für jedes andere.

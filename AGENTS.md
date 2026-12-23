# AGENTS.md – xlsx2PPTX

Kommandozeilenwerkzeug, das aus einer Excel-Tabelle Folien erzeugt, Node.js ab Version 18. Bedienung und Grenzen stehen in der [README.md](README.md), technische Details in [docs/TECHNIK.md](docs/TECHNIK.md).

## Befehle

```bash
npm ci                      # lädt SheetJS von cdn.sheetjs.com, nicht aus der npm-Registry
npm run example             # erzeugt output_pptx/beispiel.pptx mit 3 Folien
npm run example:prozess     # erzeugt output_pptx/beispiel-prozess.pptx mit 6 Folien
node --check xlsx2PPTX.js
```

Es gibt keine automatischen Tests, keinen Linter und keine CI. Vor jedem Push die Syntax prüfen, beide Beispiele laufen lassen und die erzeugten Folien ansehen.

## Issues und Pull Requests

- Dieses Repo ist öffentlich. Alles in Issues, Pull Requests, Commits und Branch-Namen ist für jeden lesbar.
- Sicherheitslücken nie als Issue melden, sondern wie in [SECURITY.md](SECURITY.md) beschrieben.
- Vor der Arbeit die offenen Issues lesen: `gh issue list`.
- Neue Mängel als Issue anlegen, eines je Mangel: was nicht geht, wie man es nachstellt, wann es erledigt ist. Vorher prüfen, ob es das Issue schon gibt.
- Nie auf `main` arbeiten, sondern auf `feature/<kurz>` oder `fix/<kurz>`, und einen Pull Request öffnen.
- Im Text des Pull Requests `Fixes #<Nummer>` angeben. Beim Merge nach `main` schließt sich das Issue dann von selbst.
- Den Merge entscheidet der Eigentümer.
- Keine Secrets, Kundendaten oder personenbezogenen Daten, auch nicht in Beispieldateien.

# Prototype: Teams HTML Widget (Freistellung)

Lokaler Testballon zu Microsofts HTML Widgets in Teams (Public Preview).

## Öffnen

Einfach `index.html` im Browser öffnen, oder:

```bash
npx --yes serve prototypes/teams-html-widget -p 4177
```

Dann http://localhost:4177

## Dateien

| Datei | Zweck |
| --- | --- |
| `index.html` | Chat-Simulation + Erklärung |
| `widget-freistellung.html` | Widget-Dokument (so wie der Agent es einbetten würde) |

Kein Azure Bot, keine Tenant-Registrierung – nur UI + simulierte `callTool`-Antworten.

Hintergrund: [`docs/teams-html-widgets.md`](../../docs/teams-html-widgets.md)

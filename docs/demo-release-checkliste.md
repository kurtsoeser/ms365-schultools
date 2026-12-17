# Release-Checkliste demo.ms365.schule

Stand: 2026-12-17, Branch `demo-oeffentlich`, Vorbereitung ohne Push/Deployment/DNS.

## Geprüft
- Build erfolgreich, CSP-Check 152 Seiten ok.
- `dist/demo.html` referenziert JS, Modulepreload und beide CSS-Dateien.
- Canonical/OG zeigen auf `https://demo.ms365.schule/demo.html`.
- Demo-Code ohne Graph/MSAL/Microsoft-Login/Secrets; E-Mails nur `@ms365-demo-schule.example`.
- Vercel-Projekt `ms365-demo-preview` existiert, Preview erreichbar.
- DNS-Name `demo.ms365.schule` löst auf, Ziel/HTTPS vor Release verifizieren (keine Änderung erfolgt).

## Wichtig: nur Demo veröffentlichen
Das vollständige `dist/` enthält auch produktive App-Seiten. Für die Demo-Domain nur Demo-Dateien deployen oder Routing so setzen, dass nur `/` und `/demo.html` plus Assets erreichbar sind, alles andere echte 404. Kein SPA-Fallback.

## Reihenfolge nach Kurts Freigabe
1. Freigabe: Branch pushen, PR erstellen/mergen.
2. Freigabe: Demo-only Deployment auf Vercel-Projekt `ms365-demo-preview` als Production.
3. Freigabe: Domain `demo.ms365.schule` im Vercel-Projekt hinzufügen.
4. Freigabe: DNS beim Provider auf Vercel-Ziel setzen, HTTPS abwarten.
5. Routing prüfen: `/` -> Demo, Rollenlinks, Fremdpfad 404, Assets 200.
6. Handy-Check je Rolle, Reset, Kalender, Formular, Fremd-Link.
7. Link von ms365.schule auf Demo setzen (separate Freigabe für Website-Änderung).
8. Rollback: Domain entfernen oder vorheriges Deployment aktivieren, Link entfernen.

## Genaue Freigabe von Kurt nötig
„Ja, pushe den Branch, erstelle/mergen den PR, deploye nur die Demo als Production auf Vercel, füge demo.ms365.schule hinzu und setze DNS/HTTPS.“

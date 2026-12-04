# Multirollen-Testbatterie

Die Testbatterie prüft die statische App in drei Ebenen:

- `smoke`: alle gebauten HTML-Seiten laden ohne lokale HTTP-, JavaScript- oder CSP-Probleme
- `visual`: Demo-Personas werden gerendert, Hauptüberschrift/Navigations-/Aktionsstruktur gesammelt und als Qualitätsprüfung protokolliert
- `live`: echte Playwright-Sitzungen aus `.auth/<persona>.json` werden gegen die Demo-Umgebung geprüft

Screenshots sind nur Nachweise. Der Bericht enthält zusätzlich sichtbare Rollenhinweise, verbotene Rollenhinweise, Hauptüberschrift, Navigation, Hauptaktionen, Overflow, Login- und JavaScript-/HTTP-Befunde. Eine technische Prüfung allein darf nicht als qualitative UX-Freigabe interpretiert werden; solche Fälle erscheinen als `review`.

## Befehle

```powershell
npm run test:smoke:e2e
npm run test:roles:visual
npm run test:roles:live
npm run test:battery
```

Die Befehle für Smoke und Visual bauen zuerst die App. Der Bericht wird unter `test-results/multiview/<timestamp>/index.html` abgelegt.
Für `test:roles:live` und `test:battery` muss zuerst `npm run dev` auf Port 5174 laufen. Smoke und Visual verwenden separat den Preview-Port 4181.

## Live-Sitzungen

Für jede Persona wird eine Playwright-`storageState`-Datei unter `.auth/` erwartet:

- `.auth/it.json`
- `.auth/direktion.json`
- `.auth/verwaltung.json`
- `.auth/lehrer.json`
- `.auth/schueler.json`

Diese Dateien werden lokal erzeugt und sind über `.gitignore` ausgeschlossen. Sie dürfen keine echten Passwörter enthalten. Die Anmeldung erfolgt im Browser, damit MFA und Conditional Access vom Benutzer bestätigt werden können.

Wenn eine Persona-Datei fehlt, meldet der Live-Lauf diese Persona als übersprungen. Ein abgelaufener oder nicht zugelassener Login gilt als Fehler.

## Live-Session lokal erzeugen

Starten Sie zuerst die lokale App mit `npm run dev`. Anschließend erzeugen Sie für ein Demo-Konto eine geschützte Sitzung:

```powershell
npm run test:roles:live:login -- --persona=lehrer
```

Erlaubte Persona-Werte sind `it`, `direktion`, `verwaltung`, `lehrer` und `schueler`. Die Anmeldung erfolgt manuell im geöffneten Browserfenster, einschließlich MFA. Nach erfolgreicher Anmeldung wird die Sitzung lokal unter `.auth/<persona>.json` gespeichert und ist durch `.gitignore` vom Commit ausgeschlossen.

## Datenregel

Live-Prüfungen dürfen nur in einer dedizierten Microsoft-365-Demo-/Testumgebung laufen. Echte Schülerdaten, echte Produktionslisten und destruktive Tenant-Operationen sind nicht Teil der Batterie.

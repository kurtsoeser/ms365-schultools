# Zentraler Identitäts-Resolver (Live-App)

Stand: 2026-12-17. Umsetzung lokal auf `demo-oeffentlich`, kein Deployment
ohne Kurts Freigabe. Grundlage: `docs/demo-berechtigungen.md`,
`docs/rollen-vertrag.md`.

## Modell

Beim Besuch der App ist der User mit seiner MS365-ID angemeldet. Daraus
wird **einmal pro Session** eine zentrale Identität abgeleitet
(`src/shared/identity-resolver.js`, Event `ms365-identity-updated`,
Cache `ms365-identity-cache-v1`, Invalidierung über `clearIdentityCache()`):

1. **Identität**: Konto (E-Mail/Name/OID) aus der MS365-Anmeldung.
2. **Mitgliedschaften**: Entra-Gruppen (Schulleitung, Verwaltung, KV,
   Lehrer, Schüler, Tool-Admin), Stammdaten (Lehrkraft, Schüler:in mit
   Klasse, KV mit Klassen, Schulleitung, Verwaltung), Personenlisten der
   Tools (Direktion/KV/Lehrer/Schüler/Admin), Global Admin, designierter
   Schul-IT-Kontakt, Betreiber.
3. **Basisrollen**: `it`, `direktion`, `verwaltung`, `kv`, `lehrer`,
   `schueler` – Mehrfachrollen erlaubt, Quelle je Rolle (`sources`).
   KV ist immer auch Lehrkraft. Direktion/Verwaltung sind Personal,
   bekommen dadurch aber keine KV- oder Entscheidungsrechte.
4. **Tool-Rechte je Tool**: `sehen / erstellen / entscheiden / bearbeiten /
   admin` plus Scope (alle, eigene Klasse, eigene, Anzahl, keine).
   Sichere Defaults aus der Berechtigungsmatrix; **Einstellungen des
   IT-Admins pro Tool schlagen den Default** (Gruppe/Rolle/Person je
   Aktion, z. B. Freistellungs-Gruppen Direktion/KV aus dem Setup).

Ergebnisobjekt: `{ user, loggedIn, unknown, roles, sources, groups,
classes, kvClasses, studentClass, primaryRole, toolPermissions }`.

## Regeln

- **Fail-closed**: Unbekannte oder nicht angemeldete User haben keine
  Rollen und keine Tool-Rechte; Navigation zeigt nur Start/Kalender/Mehr.
- **Sonderrechte je Tool**: Klassenvorstand entsteht aus KV-Gruppe,
  KV-Personenliste oder Stammdaten-KV der Klasse – und gilt nur für die
  eigene Klasse. Lehrkraft ohne KV entscheidet keine Freistellungen.
- **Getrennte Ablauf-Rollen**: Direktion, Verwaltung und IT sind nicht
  mehr pauschal „Admin“ (`ablauf-admin-entra.js` liefert `roles`).
  Verwaltung genehmigt keine Freistellungen; Direktion sieht
  Krankmeldungen nur als Anzahl, Details nur Verwaltung/IT.
- **Eine Quelle für die Oberfläche**: Portal-Personas
  (`dashboard-audience-resolve.js`, inkl. `isDirektion/isVerwaltung/isKv`)
  und mobile Bottom-Navigation (`app-mobile-nav.js`) lesen dieselbe
  Identität statt der Rolle der gerade offenen Seite.
- **UI ist keine Sicherheit**: SharePoint-/Graph-Rechte im Tenant müssen
  dieselben Grenzen durchsetzen; direkte Links auf fremde Einträge
  laufen tenantseitig ins Leere.

## „Heute wichtig“ und Kalender (umgesetzt 2026-12-17)

- `src/shared/heute-wichtig.js` ist die einzige Filterstelle für
  Start-Arbeitsliste und Kalender-Aggregation: Einträge aus den
  vorhandenen Quellen (Termine, Freistellungen, Krankmeldungen,
  Einsammler, Elternbriefe, Schulaktivitäten, Schularbeiten, Aufgaben,
  Technik) werden normalisiert und nur über Identität + Tool-Rechte
  sichtbar. Schülerin ohne Lehrer-Freistellungen, KV nur eigene Klasse,
  Direktion Entscheidungen + Krankmeldung nur Anzahl, Verwaltung
  Eingang ohne Genehmigung, IT Technik-/Ordnungsaufgaben statt
  pädagogischer Details, unbekannt nur eigener Kalender.
- Startseite: „Heute wichtig“ über den Kacheln (`portal-briefing-ui.js`),
  Loader (`portal-briefing-load.js`) leiten View/Rollen/Klassen aus der
  Identität ab statt aus Tool-Entra-Logik; Cache-Schlüssel enthalten
  Rolle/Klassen. Kacheln ohne Sicht-Recht fallen weg.
- Kalender (`termine-hub`): Audience aus Identität
  (`audienceKeyFromIdentity`, Direktion/Verwaltung/KV getrennt),
  Tool-Fristen aggregiert mit Filtern Alle/Termine/Fristen/Anmeldungen,
  Tag antippen → Einträge → Drawer → „Im Werkzeug öffnen“.
  Drawer nur für sichtbare Einträge, kein Fallback auf fremde Events;
  Einträge ohne Quelle sind fail-closed unsichtbar.
- Demo-Seeds lokaler Stores werden nie aggregiert.

## IT-Einstellungs-UI pro Tool (umgesetzt 2026-12-17)

- `src/shared/tool-settings.js` + `.css`, eingehängt in
  `tools/it-berechtigungen.html` über der lesenden Übersicht. Nur
  IT/Tool-Admin darf öffnen, andere sehen „Kein Zugriff“ (fail-closed).
- Problem → Werkzeug → Ergebnis in Klartext, Fachbegriffe erklärt,
  sichere Defaults aus der Berechtigungsmatrix als Ausgangspunkt.
- Je Tool und Aktion (sehen/erstellen/entscheiden/bearbeiten/admin)
  Rollen per Checkbox. **Keine Änderung ohne Vorschau**: Trockenlauf
  zeigt, was Schülerin, Lehrkraft, KV, Direktion, Verwaltung und IT
  danach dürfen (inkl. Scope). Gefährliche Rechte (Verwaltung genehmigt
  Freistellungen, Schülerin entscheidet, Direktion Krankmeldung-Details,
  IT entscheidet pädagogisch, niemand entscheidet) warnen und brauchen
  ausdrückliche Bestätigung vor dem Speichern.
- Speichern über `src/shared/tool-settings-store.js`
  (`ms365-tool-permissions-v1`, im Storage-Register), Audit über
  Aktionsprotokoll, Rücksetzen auf sichere Defaults, Identitäts-Cache
  wird invalidiert. Der Resolver führt die Einstellung mit den
  bestehenden Planer-Konfigurationen zusammen (`mergeToolSettings`:
  Rollen aus der UI, Planer-Gruppen/Personen bleiben als Union gültig).
  Keine Gruppen-/Personenänderung, kein Tenant-Schreibzugriff.

## Offene Punkte
- Tenantseitige Absicherung je Tool prüfen (Listenrechte, Item-Rechte).
- Sichtprüfung am Smartphone je Rolle inkl. Mehrfachrolle und Fremd-Link.

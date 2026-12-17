# Transfer Demo → Live-App (app.ms365.schule)

Stand: 17.12.2026. Ziel: Was ein einzelner User am Smartphone sieht – egal mit
welchem Account angemeldet – soll sich anfühlen wie die öffentliche Demo:
rollenbasiert, ruhig, eine Aufgabe pro Ansicht, strikt berechtigt.

**Nicht Teil dieser Runde:** kein Produktiv-Deployment, kein Push/PR/Merge,
keine Domain/DNS-Änderung. Alles lokal auf `demo-oeffentlich`, reviewbar.

## Bereits umgesetzt (diese Runde, lokal)

1. **Rollenbasierte mobile Bottom-Navigation** (`src/shared/app-mobile-nav.js`
   + `.css`, eingehängt in `app-global-header.js`, CSS über
   `ensureAppChromeStylesheets`):
   - Nur ≤ 767 px sichtbar, Desktop unverändert, Safe-Area, 56 px Touch-Ziele.
   - Rolle aus bestehendem Event `ms365-app-role-updated`
     (`app-role-chrome.js`); ohne bekannte Rolle nur Start/Kalender/Mehr.
   - Schüler:in: Start, Kalender, Antrag (eigene Freistellung), Matura, Mehr –
     **kein** Entscheiden, keine Lehrkräfte-Freistellungen.
   - Lehrkraft/KV: Start, Kalender, Entscheiden (eigene Klasse), Aktivitäten, Mehr.
   - Direktion/Leitung: Start, Kalender, Entscheiden, Aufgaben, Mehr.
   - Verwaltung/Sekretariat/Admin: Start, Kalender, Krankmeldung, Eingang, Mehr –
     keine Freistellungs-Genehmigung.
   - IT: Start, Kalender, Rechte, Aufgaben, Mehr.
   - Aktive Seite wird markiert (`aria-current`).
2. **Berechtigungs-Inventar** als verbindliche Grundlage:
   `docs/demo-berechtigungen.md` (Matrix Modul × Rolle). Gilt für Demo und
   soll in der Live-App gleich geregelt sein.

3. **Zentraler Identitäts-Resolver** (`src/shared/identity-resolver.js`,
   Doku `docs/identitaets-resolver.md`): Basisrollen
   IT/Direktion/Verwaltung/KV/Lehrkraft/Schüler:in aus MS365-Anmeldung,
   Gruppen, Stammdaten und Personenlisten; Tool-Rechte je Tool aus
   IT-Einstellungen über sicheren Defaults; mobile Navigation und
   Portal-Personas lesen dieselbe Identität; Lehrkraft ohne KV bekommt
   kein „Entscheiden“; Ablauf-„Admin“ in Direktion/Verwaltung/IT
   getrennt, Direktion bei Krankmeldungen nur Anzahl.

4. **„Heute wichtig“ + Kalender auf zentraler Identität**
   (`src/shared/heute-wichtig.js`): Arbeitsliste über den Kacheln und
   Kalender-Aggregation (Alle/Termine/Fristen/Anmeldungen, Tag → Detail)
   aus vorhandenen Quellen, eine Filterstelle über Identität/Tool-Rechte,
   fail-closed. Details: `docs/identitaets-resolver.md`.

5. **Detailansichten mit Prozesskette** (`src/shared/prozesskette.js`
   + `.css`, CSS über `ensureAppChromeStylesheets`): gemeinsame Karte
   Schritte erledigt/aktuell/offen, Status Klartext, nächste Aktion,
   zuständige Rolle, Datum, ehrliches „In der echten Schule“.
   Schritte aus echten Tool-Statuswerten abgeleitet. Eingebunden in
   Freistellung-Drawer, Schulaktivitäten-Drawer, Schularbeiten-Detail,
   Elternbrief-/Einsammler-Detail, Krankmeldung-/Aufgaben-/Technik-Karten
   (aufklappbar). Rechte zentral über Identität/Tool-Rechte,
   Fremd-Link → „Kein Zugriff“ ohne Daten; Schülerin ohne
   Vertretung/KV-E-Mail/Entscheiden, Verwaltung ohne
   Freistellungs-Genehmigung, Direktion Krankmeldung nur Anzahl.
   Matura/Elternsprechtag noch ohne eigene Detailansicht in der Live-App.

6. **IT-Einstellungs-UI pro Tool** (`src/shared/tool-settings.js` +
   Store/CSS, Seite `tools/it-berechtigungen.html`): nur IT/Tool-Admin,
   Problem → Werkzeug → Ergebnis, sichere Defaults, Rollen je Aktion,
   Vorschau/Trockenlauf vor dem Speichern, Warnungen bei gefährlichen
   Rechten mit Bestätigung, Audit, Rücksetzen auf Defaults. Resolver
   führt sie mit Planer-Konfigurationen zusammen (Gruppen bleiben).
   Details: `docs/identitaets-resolver.md`.
7. **Matura-/Elternsprechtag-Fristen** in „Heute wichtig“/Kalender
   (`heute-wichtig.js`-Adapter + Loader in `portal-briefing-load.js`):
   Matura aus sRDP-Wizard-Konfiguration (Anmeldefrist/Haupttermin, keine
   Demo-Fristen), Elternsprechtag aus Bookings-Setup plus eigenen
   Spiegel-Slots der Lehrkraft. Adapter nimmt zusätzlich Anmeldungen/
   Schülerliste bzw. Buchungs-Slots entgegen, sobald ein Loader sie
   liefert; Aggregation enthält nie fremde Namen (eigener Status oder
   Anzahlen/Auslastung). Offen: Matura-Anmeldungen und schulweite
   Elternsprechtag-Auslastung haben noch keinen aggregierbaren Loader
   (SharePoint-Listen werden bisher nur im jeweiligen Tool geladen).
8. **Projekttage-Fristen** in „Heute wichtig“/Kalender: Quelle sind
   PW-Aktionen/PW-Angebote (Buchungsstart, Zeitraum, Zielklassen,
   Kapazität, Lehrkraft) plus Bookings-Teilnehmer, wenn eine
   Bookings-Business-ID vorhanden ist. Keine erfundene Anmeldefrist
   (Schema kennt nur Buchungsstart). Schülerin eigene Buchung/Platz,
   KV fehlende Buchungen eigene Klasse, Lehrkraft eigene Angebote,
   Direktion/Verwaltung nur anonymer Gesamtstand/Auslastung, IT keine
   Details, Demo-Aktionen ausgeschlossen.

## Priorisierte nächste Schritte (noch nicht umgesetzt)

1. Sichtprüfung „Heute wichtig“/Kalender/Prozessketten am Smartphone je Rolle.
2. **Eine Aufgabe pro Ansicht**: Matura, Elternsprechtag als eigene
   Detailansichten mit Prozesskette ergänzen, sobald vorhanden.
3. **Kalender-Feinschliff**: Monats-Punkte statt Eintrags-Chips am
   Smartphone, Matura-Anmeldungen/
   Elternsprechtag-Auslastung per Loader aggregierbar machen.
4. **Kompakter Header**: Rolle als ein Auswahl-Element („Ich bin: …“),
   keine abgeschnittenen Buttons, keine Toast-Balken.
5. **Formulare als eigene Seiten** statt Overlay/Blur: Klassen-Mehrfachauswahl,
   Zielgruppe, Zeitraum/Frist, Plätze, Verantwortlich, Beschreibung,
   Sichtbarkeit, Benachrichtigung, Zusammenfassung, Validierung,
   Erfolg mit nächstem Schritt. Reihenfolge: Freistellung, Schulaktivität,
   Projekttag, Elternbrief, Einsammler, Krankmeldung, Schularbeit, Aufgabe.
6. **Berechtigungen serverseitig/tenantseitig absichern**: Sichtbarkeit nicht
   nur in der UI filtern; direkte Links auf fremde Einträge → freundliche
   Kein-Zugriff-Ansicht ohne Daten. Direktion bei Krankmeldungen nur Anzahl,
   keine Gesundheitsdetails. Verwaltung keine pädagogischen Entscheidungen.
7. **Karten statt Tabellen am Smartphone**, Touch-Ziele ≥ 48 px, Formulare als
   Schritte, leere Zustände als Hilfe formuliert.

## Abnahme je Schritt

- Tests für Rollenmatrix und Navigation, Lint, Build.
- Sichtprüfung am Smartphone je Rolle (Direktion, Lehrkraft/KV, Schüler:in,
  Verwaltung, IT), inkl. direkter Fremd-Links.
- Erst nach Kurts ausdrücklicher Freigabe: Push/PR/Merge und Deployment.

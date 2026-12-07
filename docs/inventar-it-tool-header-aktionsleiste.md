# Inventar: IT-Werkzeug-Header / Zwischen-Nav

Stand: 2026-12-07

## Kurzfassung

Die **Breadcrumbs + Titel + Kurztext** kommen zentral aus `src/shared/app-tool-chrome.js` (Subheader unter dem Sticky-App-Header).
Die **grünen Pillen** (Dashboard, Zur Anwendung, Querverweise) sind die Toolbar `.toolbar` / `.app-tool-chrome__nav` – optisch zentral in `app-tool-chrome.css`, inhaltlich aber oft **pro Tool hardcoded** und zusätzlich vom Chrome um „Zur Anwendung“/„Zum Setup“ ergänzt.
Bei **Stammdaten** (`body.ts-admin-page`) ist diese Zwischen-Nav bereits ausgeblendet; Aktionen liegen in der **grauen Aktionsleiste** (`.ts-work-toolbar--rail` / `.tm-act-rail`).

## Kennzahlen (IT-Nav-Katalog)

| Kennzahl | Wert |
| --- | ---: |
| Katalog-Einträge | 71 |
| Eindeutige HTML-Dateien | 51 |
| Mit `<div class="toolbar">` | 37 |
| Bereits `tm-act-rail` | 12 |
| Explizite Dashboard-Pille im Markup | 37 |
| Explizite „Zur Anwendung“-Pille im Markup | 9 |
| Tool-eigene Querverweis-Pillen | 25 |

## Zielbild (zentral)

1. **Oben bleibt:** Sticky App-Header + Breadcrumb + kompakter Titel/Lead.
2. **Weg:** Zeile mit Pillen „← Dashboard“, „Zur Anwendung“, lose Querverweise als zweite Header-Stufe.
3. **Stattdessen:** eine graue **Aktionsleiste** (Ribbon) wie in Stammdaten – nur **werkzeugbezogene** Aktionen und echte Cross-Links des Fachkontexts.
4. **Umsetzung:** Stil + Verhalten zentral (`app-tool-chrome` + gemeinsames CSS); Tool-HTML liefert nur noch fachliche Actions, keine globale Navigation.

## Bereiche

### Stammdaten (25)

| Werkzeug | Datei | Toolbar | Pillen (Markup) |
| --- | --- | --- | --- |
| Schulprofil | `tenant.html` | keine/Chrome | — |
| Schulleitung | `tenant.html` | keine/Chrome | — |
| Verwaltung | `tenant.html` | keine/Chrome | — |
| Fächer | `tenant.html` | keine/Chrome | — |
| ARGE | `tenant.html` | keine/Chrome | — |
| Klassen | `tenant.html` | keine/Chrome | — |
| Lehrer je Klasse | `tenant.html` | keine/Chrome | — |
| Unterrichtsteams | `tenant.html` | keine/Chrome | — |
| Lehrer | `tenant.html` | keine/Chrome | — |
| Schüler | `tenant.html` | keine/Chrome | — |
| Eltern | `tenant.html` | keine/Chrome | — |
| Schülervertretung | `tenant.html` | keine/Chrome | — |
| SGA | `tenant.html` | keine/Chrome | — |
| Datenlandkarte | `tenant.html` | keine/Chrome | — |
| Blaupause *(Expert)* | `tools/playbook-daten-import-verknuepfen.html` | `tm-act-rail` | — |
| Datenquelle wählen *(Expert)* | `tools/stammdaten-quelle-waehlen.html` | `tm-act-rail` | — |
| Stammdaten aus WebUntis *(Expert)* | `tools/webuntis-stammdaten-import.html` | `tm-act-rail` | — |
| Bildungsportal *(Expert)* | `tools/bildungsportal-stammdaten.html` | `tm-act-rail` | — |
| Fächer und ARGEs (Werkzeug) *(Expert)* | `tools/arge-fachgruppen.html` | keine/Chrome | — |
| Klassengruppen (Werkzeug) *(Expert)* | `tools/jahrgangsgruppen.html` | `tm-act-rail` | — |
| Klassenvorstände (Werkzeug) *(Expert)* | `tools/klassenvorstaende.html` | keine/Chrome | — |
| Verwaltung (Werkzeug) *(Expert)* | `tools/verwaltung.html` | keine/Chrome | — |
| Sammelgruppen (Werkzeug) *(Expert)* | `tools/schueler-lehrer-gruppen.html` | keine/Chrome | — |
| Schüler-Lifecycle *(Expert)* | `tools/schueler-lifecycle.html` | `tm-act-rail` | — |
| Unterrichtsteams-Katalog (Werkzeug) *(Expert)* | `tools/unterrichtsteams-katalog.html` | klassisch | Dashboard _(nav-dashboard)_; Kursteams anlegen _(tool-crosslink)_; Bestehende Teams importieren _(tool-crosslink)_; Sync-Monitor _(tool-crosslink)_ |

### Personen (3)

| Werkzeug | Datei | Toolbar | Pillen (Markup) |
| --- | --- | --- | --- |
| Personen verwalten | `tools/personen-verwaltung.html` | `tm-act-rail` | — |
| Gäste | `tools/gaeste-verwalten.html` | `tm-act-rail` | — |
| Lizenzverwaltung | `tools/lizenzverwaltung.html` | klassisch | Dashboard _(nav-dashboard)_; Sammelgruppen _(tool-crosslink)_; Personen _(tool-crosslink)_; Alle Gruppen _(tool-crosslink)_ |

### Schuljahresstart (12)

| Werkzeug | Datei | Toolbar | Pillen (Markup) |
| --- | --- | --- | --- |
| Playbook Schuljahresstart | `tools/playbook-schuljahresstart.html` | klassisch | Dashboard _(nav-dashboard)_; Assistent (unterstützend) _(tool-crosslink)_ |
| Schuljahr-Assistent | `tools/organisations-assistent.html` | klassisch | Dashboard _(nav-dashboard)_; Klassen &amp; Anzeigenamen _(tool-crosslink)_; Klassengruppen _(tool-crosslink)_; Unterrichtsteams _(tool-crosslink)_ |
| WebUntis-Stammdaten importieren | `tools/webuntis-stammdaten-import.html` | `tm-act-rail` | — |
| KlassenChats | `tools/klassenchats.html` | `tm-act-rail` | — |
| Unterrichtsteams | `tools/kursteams.html` | klassisch | Dashboard _(nav-dashboard)_ |
| Einzelne Unterrichtsteams | `tools/kursteams.html` | klassisch | Dashboard _(nav-dashboard)_ |
| Playbook Unterrichtsteams | `tools/playbook-kursteams.html` | klassisch | Dashboard _(nav-dashboard)_; Kursteams _(tool-crosslink)_; Schuljahresstart _(tool-crosslink)_ |
| OneNote-Inhalte verteilen | `tools/onenote-verteilung.html` | klassisch | Dashboard _(nav-dashboard)_; Kursteam-Vorlagen _(tool-crosslink)_; Unterrichtsteams _(tool-crosslink)_ |
| Klassen zusammenlegen | `tools/klassen-merge.html` | klassisch | Dashboard _(nav-dashboard)_; Klassengruppen _(tool-crosslink)_ |
| Klassen umbenennen *(Expert)* | `tools/klassen-umbenennen.html` | klassisch | Dashboard _(nav-dashboard)_; Klassen in Stammdaten _(nav-stammdaten)_ |
| Weitere Teams & Gruppen *(Expert)* | `tools/weitere-teams-gruppen.html` | `tm-act-rail` | — |
| Cleanup zum Schuljahr *(Expert)* | `tools/cleanup-playbook.html` | klassisch | Dashboard _(nav-dashboard)_; Schuljahresstart _(tool-crosslink)_; Datenhygiene _(tool-crosslink)_ |

### Intranet und SharePoint (8)

| Werkzeug | Datei | Toolbar | Pillen (Markup) |
| --- | --- | --- | --- |
| Listen-Website | `tenant.html` | keine/Chrome | — |
| Planer & Apps | `tenant.html` | keine/Chrome | — |
| Hub-Website | `tenant.html` | keine/Chrome | — |
| Sicherungsbibliothek | `tenant.html` | keine/Chrome | — |
| Playbook Intranet | `tools/playbook-intranet.html` | klassisch | Dashboard _(nav-dashboard)_; Intranet-Hub _(tool-crosslink)_; Hub-URL _(tool-crosslink)_ |
| Schul-Intranet | `tools/sharepoint-intranet-hub.html` | klassisch | Dashboard _(nav-dashboard)_ |
| Stammdaten-Listen | `tools/sharepoint-liste-stammdaten.html` | klassisch | Dashboard _(nav-dashboard)_ |
| Schultermine-Liste | `tools/sharepoint-liste-schultermine.html` | klassisch | Dashboard _(nav-dashboard)_ |

### Schul-Tools Setup (16)

| Werkzeug | Datei | Toolbar | Pillen (Markup) |
| --- | --- | --- | --- |
| Portal vorbereiten | `dashboard-werkzeug-zugriff.html` | klassisch | Dashboard _(nav-dashboard)_; Stammdaten _(nav-stammdaten)_ |
| Maturaanmeldung Setup | `tools/sharepoint-liste-srdp.html` | klassisch | Dashboard _(nav-dashboard)_; Zur Anwendung _(nav-pair)_ |
| Maturaanmeldung Mail Setup | `tools/srdp-mail-setup.html` | klassisch | Dashboard _(nav-dashboard)_; Zur Anwendung _(nav-pair)_; Erst-Setup _(tool-crosslink)_; Power Automate _(tool-crosslink)_ |
| Schularbeiten Listen Setup | `tools/sharepoint-liste-schularbeiten.html` | klassisch | Dashboard _(nav-dashboard)_; Zur Anwendung _(nav-pair)_ |
| Schulaktivitäten Setup | `tools/schulaktivitaeten-setup.html` | klassisch | Dashboard _(nav-dashboard)_; Zur Anwendung _(nav-pair)_; Erst-Setup _(tool-crosslink)_; Power Automate _(tool-crosslink)_ |
| Schulaktivitäten Listen Setup | `tools/sharepoint-liste-schulaktivitaeten.html` | klassisch | Dashboard _(nav-dashboard)_; Zum Planer _(tool-crosslink)_ |
| Freistellungen Setup | `tools/freistellung-setup.html` | klassisch | Dashboard _(nav-dashboard)_; Ablauf &amp; Idee _(tool-crosslink)_; Zur Anwendung _(nav-pair)_; Erst-Setup _(tool-crosslink)_; Übersicht _(tool-crosslink)_; Power Automate _(tool-crosslink)_ |
| Lehrer-Freistellungen Setup | `tools/lehrer-freistellung-setup.html` | klassisch | Dashboard _(nav-dashboard)_; Zur Anwendung _(nav-pair)_; Erst-Setup _(tool-crosslink)_; Power Automate _(tool-crosslink)_ |
| Förderkurse Setup | `tools/foerderkurse-setup.html` | klassisch | Dashboard _(nav-dashboard)_; Zur Anwendung _(nav-pair)_; Erst-Setup _(tool-crosslink)_; Power Automate _(tool-crosslink)_ |
| Elternsprechtag Setup | `tools/elternsprechtag-bookings.html` | klassisch | Dashboard _(nav-dashboard)_; Zur Anwendung _(nav-pair)_; Stammdaten _(nav-stammdaten)_; Bookings _(tool-crosslink)_ |
| Maturaanmeldung Playbook *(Expert)* | `tools/playbook-srdp.html` | klassisch | Dashboard _(nav-dashboard)_; Zur Anwendung _(nav-pair)_; Listen _(tool-crosslink)_ |
| Playbook Schulaktivitäten *(Expert)* | `tools/playbook-schulaktivitaeten.html` | klassisch | Dashboard _(nav-dashboard)_; Planer _(tool-crosslink)_; Setup _(tool-crosslink)_ |
| Playbook Freistellungen *(Expert)* | `tools/playbook-freistellungen.html` | klassisch | Dashboard _(nav-dashboard)_; Setup _(tool-crosslink)_; Planer _(tool-crosslink)_ |
| Playbook Schularbeiten *(Expert)* | `tools/playbook-schularbeiten-planer.html` | klassisch | Dashboard _(nav-dashboard)_; Planer _(tool-crosslink)_; Intranet-Playbook _(tool-crosslink)_ |
| Playbook Elternkommunikation *(Expert)* | `tools/playbook-eltern.html` | klassisch | Dashboard _(nav-dashboard)_; Eltern-Verteiler _(tool-crosslink)_; Sprechtag-Playbook _(tool-crosslink)_; Elternbrief _(tool-crosslink)_ |
| Playbook Elternsprechtag *(Expert)* | `tools/playbook-elternsprechtag.html` | klassisch | Dashboard _(nav-dashboard)_; Bookings _(tool-crosslink)_; Elternkommunikation _(tool-crosslink)_ |

### Aufräumen (7)

| Werkzeug | Datei | Toolbar | Pillen (Markup) |
| --- | --- | --- | --- |
| Datenhygiene | `tools/datenhygiene.html` | `tm-act-rail` | — |
| Cleanup-Playbook | `tools/cleanup-playbook.html` | klassisch | Dashboard _(nav-dashboard)_; Schuljahresstart _(tool-crosslink)_; Datenhygiene _(tool-crosslink)_ |
| Leere Gruppen prüfen | `tools/leere-gruppen-report.html` | klassisch | Dashboard _(nav-dashboard)_; Cleanup-Playbook _(tool-crosslink)_; Datenhygiene _(tool-crosslink)_ |
| Teams archivieren (Bulk) | `tools/teams-archiv.html` | klassisch | Dashboard _(nav-dashboard)_ |
| Alle Gruppen *(Expert)* | `tools/schulstruktur-sync.html` | klassisch | Dashboard _(nav-dashboard)_ |
| Datenlandkarte *(Expert)* | `tools/datenlandkarte.html` | klassisch | Dashboard _(nav-dashboard)_; Schuldaten-Karte (Graph) _(tool-crosslink)_; Stammdaten _(nav-stammdaten)_ |
| Backup-Abgleich *(Expert)* | `tools/stammdaten-backup-abgleich.html` | klassisch | Dashboard _(nav-dashboard)_; Stammdaten-Übergabe _(nav-stammdaten)_ |

## Zentrale Dateien

| Datei | Rolle |
| --- | --- |
| `src/shared/it-nav-catalog.js` | Menübaum IT-Admin (Bereiche + Tools) |
| `src/shared/app-tool-chrome.js` | Breadcrumb, Intro-Normalisierung, injiziert Pair-Link / Dashboard |
| `src/shared/app-tool-chrome.css` | Optik der Pillen-Nav (aktuell tealfarbene Capsules) |
| `src/shared/portal-app-link.js` | „Zur Anwendung“ / „Zum Setup“-Zielauflösung |
| `src/shared/tenant-register-ui.css` | Stammdaten: Zwischen-Nav aus, graue Rails an |
| `src/shared/tool-modern.css` | `.tm-act-rail` für Satelliten |

## Nächste Schritte (Vorschlag)

1. Zwischen-Nav global auf **ausgeblendet in `it-workspace-shell`** (Dashboard steckt in linker Nav / Breadcrumb).
2. Pair-Link „Zur Anwendung/Setup“ nur noch in der **grauen Aktionsleiste**, kompakt, nicht als Pille unter dem Titel.
3. Tool-Querverweise (Klassengruppen, Stammdaten, Lehrer↔Schüler) als Rail-Actions migrieren.
4. Pilot: Bereich **MS365 Mitgliedschaft** (Screenshots), dann restliche Katalog-Bereiche.

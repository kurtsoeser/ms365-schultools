# Mobile-Strategie End-User-Schultools

**Stand:** 2026-12-03  
**Scope:** Portal-Apps aus `DASHBOARD_LEHRER_SCHUELER_APPS` (21) plus Eltern-/Empfänger-Satelliten.  
**Außer Scope:** IT-Setup, Playbooks, Listen-Assistenten, Hygiene (`it-setup`).

## Zielbild

Mobile-friendly für Smartphone und Tablet – kein Full-Rewrite, Shared-first Patterns, dann Familien-Propagierung.

| Gerät | Breakpoint | Erwartung |
|-------|------------|-----------|
| Phone | ≤720px (`--bp-phone`) | Eine Spalte, kein Seiten-Zoom, Primäraktion erreichbar, Tabellen als Karten oder Scroll+Hinweis |
| Tablet Portrait | 721–900px (`--bp-drawer`) | Drawer-Nav, Formulare 1–2 Spalten |
| Tablet Landscape / schmal | 901–1100px (`--bp-tablet`) | Rail ok, Filter nicht abschneiden |
| Desktop | ≥1101px | Bestehende Arbeitsplatz-UX |

### Definition of Done (Smoke je Tool)

1. 390×844 und 768×1024: kein horizontaler Seiten-Zoom; Header/Drawer blockieren keine Primäraktion.
2. Formulare stapeln; Touch-Targets ≥44px.
3. Listen: Card-Layout (`.ms-table-cards`) oder Scroll + Hinweis (`.ms-table-scroll`).
4. Primary-CTA sticky oder im ersten Viewport (`.ms-sticky-cta`).
5. Kalender: Phone **Agenda** als Default ohne gespeicherte Präferenz.
6. Schüler-/Eltern-Pfade ohne Staff-Chrome-Ballast.
7. Smoke je App-Rolle des Tools.

## Shared Foundation

| Baustein | Datei |
|----------|-------|
| Breakpoint-Tokens | `src/shared/design-tokens.css` (`--bp-phone`, `--bp-drawer`, `--bp-tablet`) |
| Surface-Patterns | `src/shared/mobile-surface.css` / `mobile-surface.js` |
| Kalender Agenda-first | `src/shared/ms365-calendar-shell.js` (`resolveCalMode`, `isPhoneCalendarViewport`) |
| Portal/IT-Drawer | `portal-workspace-shell.css`, `it-workspace-shell.css` (kein 42vh-Stack bei `.is-drawer`) |
| Mobile Nav-Toggle | Unten mittig (Bottom-Pill), nicht über dem Titel – `workspace-navigation-shell.css` |
| Mobile Nav-Sheet | Portal-/IT-Menü als Bottom-Sheet (`translateY`), nicht linker Rail-Drawer |
| Portal-Shell Mobile | `dash-portal-shell` eine Spalte ≤900px – volle Inhaltsbreite, kein leerer 260px-Gutter |

**UI-Pattern-Achsen:** Public slim form · Staff inbox/cards · Approval queue/drawer · Calendar agenda · Dense table/matrix.

**Propagationsregel:** Shared-Fix → gleiche Familie → nahe Planer → Ablauf/Wahl nur wenn Pattern passt.

## Wellen

| Phase | Fokus | Tools |
|-------|-------|-------|
| P0 | Shared | Tokens, mobile-surface, Kalender, Drawer |
| P1 | Ablauf + Public | Einsammler, Elternbrief, Krankmeldung, Kollegium + Antwortseiten |
| P2 | Schüler-Pfade | Freistellung Antrag, Schularbeiten Read, Termine, sRDP Schüler, Wahlfach-Anmeldung, Technik/Teams Create |
| P3 | Staff Approval | Schulaktivitäten, LFR, Freistellung KV/Direktion, Schularbeiten Write |
| P4 | Betrieb | Aufgaben, Technik Bearbeiter, Ausgaben, Raumplan |
| P5 | Buchung + Wahl-Admin | Projektwochen, Elternsprechtag, Wahlfach-Zuteilung, sRDP Staff |

## Status-Matrix

Legende: `todo` · `partial` · `done`

### Portal (21)

| Tool-ID | Familie | Phase | Status |
|---------|---------|-------|--------|
| einsammler | ablauf-kommunikation | P1 | done |
| elternbrief | ablauf-kommunikation | P1 | done |
| krankmeldung | ablauf-kommunikation | P1 | done |
| kollegium-umfragen | ablauf-kommunikation | P1 | done |
| freistellung-planer | approval-planer | P2/P3 | done |
| schularbeiten-planer | register-planer | P2/P3 | done |
| termine-hub | kalender-hub | P2 | done |
| srdp-anmeldung | wahl-portal | P2/P5 | done |
| wahlfach-anmeldung | wahl-portal | P2 | done |
| technik-meldungen | betrieb | P2/P4 | done |
| teams-antrag | betrieb | P2 | done |
| schulaktivitaeten-planer | approval-planer | P3 | done |
| lehrer-freistellung-planer | approval-planer | P3 | done |
| aufgaben | betrieb | P4 | done |
| ausgaben | betrieb | P4 | done |
| raumplan | betrieb | P4 | done |
| projektwochen | projekt-buchung | P5 | done |
| elternsprechtag | projekt-buchung | P5 | done |
| wahlfach-zuteilung | wahl-portal | P5 | done |
| onenote-verteilung | unterricht | begleitend | done |
| sharepoint-intranet-hub | intranet | begleitend | done |

### Satelliten

| Seite | Phase | Status |
|-------|-------|--------|
| einsammler-antwort | P1 | done |
| elternbrief-lesen | P1 | done |
| krankmeldung-formular | P1 | done |
| kollegium-umfragen-antwort | P1 | done |
| schulsprecherwahl-stimme | P1/P2 | done |

## Audit / Smoke

Viewports: **390×844**, **768×1024**, **1024×768**.  
Playwright: bestehende Shell-Tests ergänzen; manuell je Welle Primary-CTA, Form, Liste, Drawer.

## Referenz

- Card-Tabellen: `schulaktivitaeten-planer.css` (`data-label`, ≤720px)
- Familien: `docs/tool-upgrade-vorlage.md`
- Katalog: `src/shared/dashboard-audience-catalog.js`

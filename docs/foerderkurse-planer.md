# Förderkurse (Trainingskurse / Lernatelier)

**Stand:** 2026-12-04  
**Familie:** `approval-planer`  
**Tool-ID:** `foerderkurse-planer`  
**Setup:** `tools/foerderkurse-setup.html`  
**Status:** Wellen A–F umgesetzt (Hybrid v2)

## Zweck

Digitale Abwicklung von Förder-/Trainingskursen: Antrag (Schüler:in oder Lehrkraft) → Koordination → Bestätigung durch Trainingslehrer:in → Kalender/ICS an Beteiligte. SharePoint ist System of Record; Power Automate liefert Approvals und Mails.

## Ablauf für die Schule (Kurz)

1. **Stammdaten-Listen** befüllen (Fächer, Klassen, Lehrer)  
2. **Antrag** in der Förderkurse-App (keine Freitext-Doppelwelt)  
3. **Freigabe** in Teams/Approvals – parallel auch in der App möglich  
4. **Übersicht & Termine** weiter in der App; Kalender/Mails über PA + ICS  

Merksatz: *Listen → Antrag im Tool → Approvals in Teams → Übersicht in der App.*

## Statusmaschine

`entwurf` → `beantragt` → (`nachforderung`) → `koordinator_ok` → `genehmigt` | `abgelehnt` | später `abgesagt`

Ablehnung **löscht keine** Listenelemente. Doppelweg App/PA: wer zuerst gültig schreibt, gewinnt; Patches nur bei passendem Vor-Status; Kalender nur wenn `KalenderStatus !== gesendet`.

## Rollen

| Schicht | Werte |
|---------|--------|
| Portal | Lehrkraft, Schüler:in, IT |
| App | Einreicher, Koordinator (Setup-Mails), Trainingslehrer (pro Kurs), Admin |

## Liste

Default-Titel `Foerderkurse`. Schema: `src/tools/foerderkurse-planer/foerderkurse-planer-schema.js`.

Wichtige Felder: Status, Fach, Klasse, Fachlehrer/Trainingslehrer (Name+E-Mail), Teilnehmende Text+E-Mails, Anzahl, **TermineJson (1–n)** plus Spiegel Termin1–3 Start/Ende (PA), Outlook-Event-IDs, Audit-Spalten.

## App

- `tools/foerderkurse-planer.html`
- Wizard: Fach/Klasse/Lehrer aus Schul-Stammdaten (Select), Teilnehmende per M365-Suche, **Termin-Kalender (Klick, 1–n)**, Zusammenschau vor Absenden; mind. 8 Teilnehmende
- Stammdaten-Hydrate + Diagnose in Systemadministration
- Calm-Ansichten: Übersicht mit `fb-greet`/`fb-rowlist`, **Meine Anträge** vs. **Ich mache mit**, Inboxes, Alle Kurse
- Queues: Prüfung Koordination, Bestätigung TL
- Drawer mit Timeline, TL-Kalender, ICS für alle Termine; Doppelweg-Hinweis
- Demo local-first inkl. Demo-Stammdaten (`Demo laden`, optional `?demoRole=1`)

## Setup / Flow

IT-Assistent (`tools/foerderkurse-setup.html`) mit **it-setup-shell** (4 Schritte):

1. Konten (Koordinator, Shared Mailbox, Technik-Konto, Dauer)  
2. **Gruppen & Rechte** (wie sRDP): Vollzugriff · Gesamtliste lesen · Antrag stellen (Gruppen und/oder Personen); optional überspringen  
3. Listen anlegen/prüfen + Rechte: Schema für **Lehrerinnen / Klassen / Fächer** sowie **Foerderkurse**; **Status-Karten** + **Lokal/SPO-Inhaltsvorschau** (nicht nur Protokoll); lokale Stammdaten bei leeren Listen nachziehen

4. Flow-ZIP Hybrid v2 aus `assets/power-automate/foerderkurse/`  

Listenrechte: Vererbung brechen, breite Site-Rollen entfernen; Antragsteller:innen nur eigene Zeilen (`ReadSecurity`/`WriteSecurity` 2); Gesamtliste sieht alle (Gestaltung); Flow-Technik-Konto erhält Vollzugriff.

Portal ↔ IT: Einträge in `portal-app-link.js` (`foerderkurse-planer` ↔ `foerderkurse-setup`). In der App unter Systemadministration → „Förderkurse Setup öffnen“ (`data-ms365-open-it-setup`).

Nach Import in Power Automate Connections neu verbinden und den Outlook-Kalender-Schritt an die Schul-Mailbox anpassen. Approvals benachrichtigen bereits Teams; optionaler Kanal-Ping ist ein manueller PA-Schritt nach dem Import (nicht im ZIP).

## Site-Kind

`foerderkurse` in `school-tool-sites.js` → Storage `ms365-fk-planer-site-v1`.

## Zielbild / Roadmap

Hybrid-Modell und Wellen A–F: **`docs/foerderkurse-roadmap.md`**.

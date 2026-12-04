# Förderkurse – Zielbild & Roadmap

**Stand:** 2026-12-04  
**Status:** Wellen A–G umgesetzt (Hybrid v2 + UX/Mails, 2026-12-04).  
**Entscheidung:** Hybrid – Power Automate bleibt **Hauptfreigabe** (Teams/Mail/Approvals), die App ist der **schönere Arbeitsplatz** (mitentscheiden + alles sehen).

Verwandt: `docs/foerderkurse-planer.md` (Ist-Stand Technik).

---

## 1. Produktziel (End-to-End)

Ein Förder-/Trainingskurs muss von Antrag bis Durchführung **prüfbar und durchführbar** sein:

1. Jemand stellt einen Antrag (Schüler:in oder Lehrkraft) inkl. Teilnehmende (≥ Mindestzahl).
2. **Koordination** prüft und gibt frei / fordert nach / lehnt ab.
3. **Trainingslehrer:in** bestätigt Machbarkeit und Termine / lehnt ab.
4. Nach finaler Freigabe: Kalender/Einladungen an Beteiligte.
5. Alle Rollen sehen den für sie relevanten Stand – ohne Listenchaos.

SharePoint-Liste bleibt **System of Record**. Ablehnung löscht keine Elemente.

---

## 2. Architekturentscheidung: Hybrid

| Kanal | Rolle |
|-------|--------|
| **Power Automate Approvals** | **Hauptfreigabe** – landet in Teams, Mail, Approvals-Center der MS365-Umgebung |
| **Schultool (App)** | **Arbeitsplatz** – Inboxes, Übersicht, Detail, Timeline; Koordination/TL können **dort ebenfalls** entscheiden |
| **SharePoint** | Wahrheit für Status, Termine, Audit, Teilnehmende |
| **Bookings** | **Nein** als Kern – feste Slots passen nicht zum Gruppenantrag „Kurs mit n Personen, Termine danach“ |

### Doppelweg-Regel (wichtig)

Beide Wege dürfen denselben Status setzen. **Wer zuerst gültig schreibt, gewinnt.**

- Status in SharePoint ist maßgeblich.
- PA darf nur patchen, wenn der erwartete Vor-Status noch gilt (z. B. noch `beantragt` vor Koordinations-Patch).
- Kalender/Mails nur wenn `KalenderStatus !== gesendet` (Idempotenz).
- Offene Approvals in Teams können nach App-Entscheidung noch „offen“ wirken → Status-Guard im Flow (Welle E) macht verspätete Klicks zu No-Ops; App zeigt Doppelweg-Hinweis.

### Was wir bewusst nicht tun

- Kein dritter Genehmigungsschritt „Direktion muss freigeben“ (außer Schule verlangt ihn später).
- Direktion/Admin bekommen **Sicht**, nicht zwingend eine zusätzliche Freigabe.
- Kein paralleles Forms+Excel neben der Liste.

---

## 3. Rollen & Ansichten (Soll)

| Persona / App-Rolle | Sieht / tut |
|---------------------|-------------|
| **Einreicher:in** | Eigene Anträge; Status; Nachbessern bei Nachforderung |
| **Teilnehmer:in** (auch ohne selbst eingereicht) | Kurse, in denen die eigene Mail in Teilnehmenden steht („ich mache mit“) |
| **Direktion / Leitung (App-Rolle `admin`)** | Übersicht aller Kurse + Status (offen/genehmigt/abgelehnt); Quelle: Vollzugriff-Gruppen/Personen, Freistellungs-Direktion, Stammdaten-Schulleitung, Demo-Direktor – nicht die Portal-Persona |
| **Koordination** | Inbox Prüfung; genehmigen / nachfordern / ablehnen (App **und** Approvals); Gesamtliste |
| **Trainingslehrer:in** | Inbox Bestätigung; Termine pflegen; genehmigen / ablehnen (App **und** Approvals) |
| **Direktion / Admin** | Übersicht genehmigt / offen / abgelehnt; Filter; kein Pflicht-Klick in der Kette |
| **IT** | Setup (Konten, Liste, Flow-ZIP) |

Portal-Persona (Lehrkraft / Schüler / IT) steuert nur Startseite; App-Rolle steuert Tool-Navigation (`docs/rollen-vertrag.md`).

---

## 4. Statusmaschine (bleibt)

```
entwurf → beantragt → (nachforderung) → koordinator_ok → genehmigt
                                    ↘ abgelehnt
genehmigt → abgesagt (optional)
```

PA-Pfad (Hauptfreigabe):

```
Item erstellt (beantragt)
  → Approval Koordination
  → Patch koordinator_ok (nur wenn noch beantragt/nachforderung)
  → Approval Trainingslehrer:in
  → Patch genehmigt + Kalender/Mails (nur wenn noch koordinator_ok / Kalender offen)
```

App-Pfad (parallel):

```
Inbox → dieselben Statusübergänge → SharePoint
```

---

## 5. Antragsformular – verbindlich mit Schul-Stammdaten

Freitext für Fach/Klasse/Lehrer ist **nicht akzeptabel**. Der Wizard muss an die **bereits bestehenden Schul-Listen** anbinden (wie Schularbeiten/Freistellung), sonst sind Auswertungen und Freigaben nicht „verbunden“.

### 5.1 Stammdaten-Quellen (Schritt 1)

| Feld | Quelle | UI-Soll |
|------|--------|---------|
| **Fach** | Fächer-/Fachkatalog der Schule (Stammdaten / Schularbeiten-Subjects) | Pflicht-**Auswahl** (Select/Combobox), kein reines Freitextfeld |
| **Klasse** | Klassenliste (SharePoint/Stammdaten live) | Pflicht-Auswahl aus Liste |
| **Fachlehrer:in** | Lehrerliste | Suche/Select → Name **und** E-Mail aus demselben Eintrag |
| **Trainingslehrer:in** | Lehrerliste (optional beim Antrag) | dieselbe Picker-Komponente; Koordination darf später setzen |

**IT-/Setup-Pflicht (Schritt 3):** `ensureSchoolStammdatenShellLists` + Seed legen/prüfen **Lehrerinnen, Klassen, Fächer** und die Arbeitsliste **Foerderkurse**; Health zeigt Schema/Inhalt. Leere Listen → Hinweis + Link Tenant/Stammdaten. **Keine** parallele Schatten-Fachliste nur für Förderkurse.

Technik-Referenz: `hydrateStammdatenFromLiveSite` liest Fächer/Klassen/Lehrer live von SPO – nicht lokal erfundene Datalists als Dauerlösung.

### 5.2 Teilnehmende (Schritt 2)

- Personen **und Klassen/Gruppen** in Microsoft 365 suchen (Inline-Picker mit `includeGroups`); Gruppen werden beim Übernehmen in Mitglieder mit Mail aufgelöst und als Personenliste gespeichert.
- Auswahl schreibt strukturiert Name + E-Mail (nicht nur eine Textzeile tippen).
- Mindestzahl **fest 8** (`MIN_TEILNEHMENDE` / `resolveMinTeilnehmende`); Zähler sichtbar. Setup-Override später.
- Später: „Ich mache mit“-Ansicht über gespeicherte Teilnehmer-Mails.

### 5.3 Termine per Wochen-/Monatskalender (Schritt 3)

| Ist | Soll |
|-----|------|
| Drei Datetime-Eingabefelder | **Kalenderbuchung**: Woche (und Monat) sichtbar; auf eine **Einheit/Slot** klicken bzw. ziehen |
| Feste 3 Slots im PA | **1–n Termine**; leere erzeugen keinen Kalendereintrag |
| Keine Verfügbarkeitsoptik | Orientierung an der Vorlage: verfügbare Bereiche markiert, Raster (z. B. 15-Min-Schritte), Dauer aus Setup (z. B. 50/60 Min.) |

Fachlich:

- Beim Antrag: Wunschtermine per Klick im Kalender (optional, aber UX-Primärweg).
- Vor/bei TL-Freigabe: mindestens ein finaler Termin.
- Bestehende Belegungen (andere Förderkurse / optional Outlook) können als belegte Blöcke erscheinen – Verfügbarkeitsquelle in der Welle festlegen (erst App-Liste, später optional Graph-Kalender).
- Shared: wo möglich `ms365-calendar-shell` + slot-Picker-Pattern (Elternsprechtag-ähnlich), Optik an Schul-Design (nicht zwingend dunkles Gold-Theme der Vorlage).

### 5.4 Zusammenschau vor Absenden (Schritt 4)

Vor „Absenden“ / „Antrag stellen“ eine **vollständige Übersicht**:

- Fach, Klasse, Fachlehrer, Trainingslehrer (falls gesetzt)
- Teilnehmende (Anzahl + Liste)
- gewählte Termine (Datum/Uhrzeit lesbar)
- Bemerkungen
- Hinweis auf den weiteren Weg (Koordination → TL → Kalender; Approvals in Teams/Mail)

Erst danach Speichern als `beantragt` (bzw. Entwurf behalten).

Mindestzahl Teilnehmende: vorerst **fest 8** im Schema; Setup-Wert erst bei Bedarf.

---

## 6. Wellen (Schritt für Schritt)

Jeder Schritt ist allein deploybar; erst abnehmen, dann weiter.

### Welle A – Antragsformular verbunden *(Priorität)* ✅ 2026-12-04

- Live-Hydrate: Fächer, Klassen, Lehrer aus Schul-Stammdaten (Fallback Demo lokal).
- Wizard Schritt 1: echte Auswahlen/Picker, Speichern von Codes/Labels + E-Mails konsistent.
- Wizard Schritt 2: M365-Personensuche für Teilnehmende; strukturierte Liste.
- Wizard Schritt 4: **Zusammenschau** vor Absenden.
- Setup/System: Diagnose „Stammdaten OK?“ (Listen fehlen → Hinweis, nicht stiller Freitext).

**Abnahme:** Ohne befüllte Listen kein „blindes“ Freitext-Antragswesen; mit Listen nur Auswahl aus Katalog; Absenden erst nach sichtbarer Zusammenfassung.

### Welle B – Ansichten & „Ich mache mit“ ✅ 2026-12-04

- Schüler/Einreicher: **„Meine Anträge“** vs. **„Ich mache mit“**.
- Calm-UI wie Freistellung/Schulaktivitäten (`fb-greet`, `fb-rowlist`, Quiet-Empty).
- Filter über `AntragstellerEmail` **oder** `TeilnehmendeEmails`.
- Direktion/Admin: Übersicht freigegeben / offen / abgelehnt.
- Smoke je Rolle.

**Abnahme:** Mitwirkende sehen „ihren“ Kurs; Admin sieht genehmigte Kurse klar.

### Welle C – App-Freigabe härten + Doppelweg-sicher ✅ 2026-12-04

- Statusübergänge/Audit strikt; Re-Read vor Patch (`loadItemById` + `evaluateDualPathAction`).
- Kein Doppel-Kalender (`KalenderStatus` Idempotenz, ICS ohne erneutes Einladen).
- UI-Hinweis zu Teams/Approvals vs. App (Drawer + Inbox-Texte).

**Abnahme:** App- und PA-Freigabe überschreiben sich nicht chaotisch.

### Welle D – Terminkalender 1–n (Klick-buchen) ✅ 2026-12-04

- Schema: **`TermineJson`** (1–n) + Spiegel **Termin1..3** für bestehenden PA-Pfad.
- Wochen-/Monatsansicht: Slot wählen → Termin in der Liste; Entfernen; belegte Blöcke aus App-Liste.
- TL setzt finale Termine im selben Kalender-UI (Drawer).
- ICS für alle finalen Termine; PA bleibt bis Welle E bei Termin1..3.

**Abnahme:** 1 oder 4 Termine per Klick; keine Pflicht-Drei-Felder-UX mehr.

### Welle E – PA als Hauptfreigabe schärfen (Flow-Paket) ✅ 2026-12-04

- Patch nur bei passendem Vor-Status (`GetItem` + If vor Koord-/TL-Patch und Ablehnung).
- Kalender nur wenn Termin1/2/3 gesetzt und `KalenderStatus !== gesendet`; TermineJson/App in Approval-Texten erwähnt.
- Kein separates Approval-Storno: verspätete Approvals werden durch Status-Guard zu No-Ops.
- ZIP/Setup-Tests (Title, Status/Value, GetItem-Guards, keine Personennamen); DisplayName Hybrid v2.

**Abnahme:** Teams/Mail-Approvals bleiben Hauptkanal; Re-Import grün; Idempotenz ok.

### Welle F – Kommunikation & Feinschliff ✅ 2026-12-04

- Mail-Texte im PA-Flow (Genehmigung / Ablehnung Koord & TL) klar und einheitlich.
- Optionaler Teams-Kanal-Ping: dokumentiert als manueller PA-Schritt nach Import (Approvals decken Teams schon ab).
- Docs/IT-Setup: Hybrid-Ablauf + Stammdaten-Pflicht; App-Systemhinweise und Zusammenschau-Copy.

**Abnahme:** Ablauf für die Schule erklärbar: „Listen → Antrag im Tool → Approvals in Teams → Übersicht in der App“.

### Welle G – UX Top-Tabs, Meine Kurse, HTML-Mails & Kalender-SPO ✅ 2026-12-04

- App: **Top-Tabs** (tool-view-navigation) statt zweiter linker Sidebar; Systemadministration **nur** App-Rolle `admin`.
- Ansicht **Meine Kurse** (TL/Fachlehrer); Detail-Drawer zeigt **Termine** lesbar formatiert.
- PA: HTML-Bestätigungsmails mit Klasse/TL/Terminen aus **`Aktueller_Stand_vor_TL`**; Approvals mit `dd.MM.yyyy HH:mm` (UTC→W. Europe); Kalender-Events aus SharePoint-Terminen inkl. TeilnehmendeEmails.

**Abnahme:** Flow-ZIP neu importieren; Koordination sieht kein Systemadmin; Genehmigungsmail zeigt Klasse + Termine.

### Nachzug – IT-Setup Rechte (wie sRDP) ✅ 2026-12-04

- Setup jetzt **4 Schritte**: Konten → **Gruppen & Rechte** → Liste (+ Rechte anwenden) → Flow.
- Stufen: **Vollzugriff** · **Gesamtliste lesen** · **Antrag stellen** (Gruppen und/oder Personen); optional überspringen.
- Vererbung brechen, Elementrechte nur-eigene für Antragsteller:innen; „Rechte nachziehen“ auf der Liste.

---

## 7. Nicht-Ziele (vorerst)

- Bookings als Buchungsmaske (Slot-Vorab-Marktplatz)
- Eigene Förderkurse-only-Fachliste parallel zur Schul-Fachliste
- Automatische Anwesenheit / Noten
- Mehrstufige Direktion-Freigabe
- Dataverse statt SharePoint-Liste

---

## 8. Reihenfolge der gemeinsamen Durchgänge

1. **Welle A** Antragsformular verbunden + Zusammenschau  
2. **Welle B** Ansichten / Mitwirkung / Direktion  
3. **Welle C** Doppelweg absichern  
4. **Welle D** Terminkalender (Klick-buchen, 1–n)  
5. **Welle E** PA-Paket nachziehen  
6. **Welle F** Kommunikation/Feinschliff  

Freeze aufgehoben: neues ZIP **Hybrid v2** (Welle E) – Schulen neu importieren / Connections prüfen.

---

## 9. Offene Feinjustierung (bei Start der jeweiligen Welle)

- Direktion nur lesen oder auch Notfall-Ablehnung? → vorerst **nur Sicht** (Admin-Übersicht)
- ~~Mindestzahl Teilnehmende fest oder Setup-Wert?~~ → **fest 8** (`resolveMinTeilnehmende`); Setup-Override später
- Termine-Speicher: ~~JSON vs. Termin1..5?~~ → **TermineJson + Termin1..3-Spiegel** (Welle D)
- Verfügbarkeit im Kalender: → vorerst **andere Förderkurse** in der App-Liste (Outlook optional später)
- ~~Fächerquelle~~ → **Schul-Stammdaten** via `hydrateStammdatenFromLiveSite` (SPO-Liste Fächer + Klassen/Lehrer; Fallback lokal/Demo)

Wellen A–F abgeschlossen; Feinjustierung nur noch bei Bedarf.

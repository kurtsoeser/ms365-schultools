# Handoff: Portal-, IT- und Rollen-Navigation

**Projekt:** MS365-Schul-Tools
**Stand:** 2026-12-01
**Zweck:** Übergabe an einen externen UX-/UI-Designer zur kritischen Prüfung und Rückmeldung

---

## Inhalt

- [Ausgangslage](#ausgangslage)
- [Was bereits umgesetzt wurde](#was-bereits-umgesetzt-wurde)
- [Screenshots](#screenshots)
- [Priorisierte UX-Risiken](#priorisierte-ux-risiken)
- [Gewünschtes Zielbild](#gewünschtes-zielbild)
- [Übergabeprompt](#übergabeprompt)
- [Erwartetes Feedbackformat](#erwartetes-feedbackformat)
- [Abnahmekriterien](#abnahmekriterien)

---

## Ausgangslage

Die App verwaltet Schulabläufe mit Microsoft 365. Für diese Übergabe sind besonders wichtig:

- Eine Person kann gleichzeitig Schul-IT-Recht, Lehrkraft-Recht oder Klassenvorstands-Recht besitzen.
- Die Oberfläche trennt eine `Portal`-Ansicht für laufende Schul-Apps von einer `IT`-Ansicht für Einrichtung und Betrieb.
- Eine laufende App kann eine zugehörige Setup-Seite haben.
- Die Schüler-Vorschau darf nicht mit einer echten Schülerrolle verwechselt werden.

Das bestehende Konzept wurde bereits in Code umgesetzt. Die Übergabe soll keine Neuentwicklung auslösen, sondern eine **kritische UX-/UI-Iteration auf dem vorhandenen Produkt** vorbereiten.

Relevante Dokumente:

- [UX-Kritik und Iterationsplan](../portal-it-navigation-ux-kritik.md)
- [Technischer Impeccable-Snapshot](../../.impeccable/critique/portal-it-navigation-and-schul-tools-setup.md)

---

## Was bereits umgesetzt wurde

### Arbeitsmodi

- Oberer Portal/IT-Switcher für berechtigte Schul-IT-Nutzer.
- Persistente Arbeitsmoduswahl.
- Gespeicherte IT-Auswahl wird bei fehlender IT-Persona nicht angewendet.
- Schüler-Vorschau mit sichtbarer Kennzeichnung.

### Kontextstatus

- Gemeinsame Kontextzeile für:
  - Arbeitsmodus,
  - App-Rolle,
  - Rollenquelle,
  - aktuelle Ansicht,
  - Vorschaustatus.
- Bestehender App-Rollen-Chip wurde konsolidiert, statt eine zweite Rollenanzeige einzuführen.

### App-/Setup-Paarung

- Bekannte laufende Apps führen beim Wechsel nach IT zur passenden Setup-Seite.
- Bekannte Setup-Seiten führen beim Wechsel ins Portal zur passenden laufenden App.
- Unbekannte technische Seiten führen zur Portal-Startseite.
- Setup-Seiten erhalten eine Aktion `Zur Anwendung`.
- Laufende Apps erhalten eine Aktion `Zum Setup`, wenn das Konto IT-Rechte besitzt.

Beispiele:

- Schulaktivitäten → Schulaktivitäten Setup.
- Schüler-Freistellungen → Freistellungen Setup.
- Lehrer-Freistellungen → Lehrer-Freistellungen Setup.
- Schularbeiten → Schularbeiten Listen Setup.
- Maturaanmeldung/sRDP → Maturaanmeldung Setup.
- Elternsprechtag → Elternsprechtag Setup.

### IT-Navigation

- Hauptkategorie heißt `Schul-Tools Setup`.
- Laufende Schul-Apps werden nicht als gleichwertige IT-Menüeinträge geführt.
- Setup-Einträge haben einheitliche Namen.
- Playbooks sind aus der Hauptnavigation als Experten-/Begleititems verschoben.
- Aktive Sektionen werden aufgeklappt und aktive Einträge hervorgehoben.

### Barrierefreiheit

- Haupt-Switcher auf mindestens 44 px erhöht.
- Drawer-Chevrons und Close-Ziele vergrößert.
- Schulaktivitäten-Setup-Tabs erhalten:
  - `aria-selected`,
  - `aria-controls`,
  - roving `tabindex`,
  - Pfeiltasten-, Home- und End-Navigation.

### Verifikation

- Gezielt getestete Vitest-Suite: 61 Tests grün.
- Produktion-Build erfolgreich.
- Lint ohne neue Fehler; bestehender `renderToolCard`-Hinweis ist nicht Teil der UX-Umsetzung.
- Detektor prüft die repräsentativen Seiten.
- Browser-Interaktion konnte in der Testumgebung nicht live ausgeführt werden; Screenshots wurden über Playwright mit Demo-/Vorschauzuständen erzeugt.

---

## Screenshots

Alle Screenshots wurden auf 1440 × 900 mit repräsentativen Demo-/Vorschauzuständen erstellt.

### 1. Portalansicht mit klassenvorstandlicher App-Rolle

![Portalansicht Schulaktivitäten mit Klassenvorstand](screenshots/01-portal-schulaktivitaeten-kv.png)

Gezeigt werden:

- Portal-Modus,
- aktive Portal-Navigation,
- Schulaktivitäten als laufende App,
- Rollen-/Kontextdarstellung,
- bestehende Toolsicht.

### 2. IT-Modus auf der Schulaktivitäten-Setup-Seite

![IT-Schulaktivitäten-Setup](screenshots/02-it-schulaktivitaeten-setup.png)

Gezeigt werden:

- IT-Modus,
- linker IT-Bereich,
- `Schul-Tools Setup`,
- aktiver Setup-Eintrag,
- Setup/Tabs,
- Verbindung zur laufenden Anwendung.

### 3. IT-Übersicht

![IT-Übersicht](screenshots/03-it-uebersicht.png)

Gezeigt werden:

- vollständige IT-Leiste,
- Setup-Bereich,
- Hauptnavigation,
- Einordnung von Werkzeugen und Playbooks.

### 4. Schüler-Vorschau

![Schüler-Vorschau](screenshots/04-schueler-vorschau.png)

Gezeigt werden:

- Vorschauzustand,
- fehlende echte Schüleranmeldung,
- Portal-Navigation,
- Rollen-/Kontextkennzeichnung,
- Rückweg zur normalen Ansicht.

---

## Priorisierte UX-Risiken

Die folgenden Punkte sollen bei der Designerprüfung priorisiert werden:

### P0 — Kontext „Wo, Wer, Ansicht“

Die Nutzer müssen in maximal einem Blick verstehen:

- Arbeite ich im Portal oder in IT?
- Welche App-Rolle habe ich?
- Bin ich in einer Anwendung oder einer Einrichtung?
- Ist das eine Vorschau oder die echte Anmeldung?

Der aktuelle Kontextstatus ist ein guter technischer Baustein, benötigt aber eine finalisierte visuelle Hierarchie.

### P0 — Duale Rollen

Eine IT-Admin-Person kann zusätzlich Klassenvorstand sein.

Zu prüfen:

- darf `Schul-IT` neben `Klassenvorstand` stehen,
- soll die aktive Rolle aus- oder umschaltbar sein,
- wie wird die Rollenquelle angezeigt,
- wie wird eine Vorschaurolle vom echten Recht getrennt.

### P0 — Setup-/App-Paarung

Portal-App und Setup-Seite müssen als zusammengehörig erkennbar sein.

Zu prüfen:

- soll das Primär-CTA „Zur Anwendung“ oder „Zum Setup“ heißen,
- soll der Wechsel neben dem Switcher oder als zweites App-Element erscheinen,
- wie wird die aktuelle Seite hervorgehoben,
- wie kann der Benutzer sofort zurückfinden.

### P1 — IT-Navigationsbreite

Die IT-Rail ist funktional, aber potenziell zu dicht.

Zu prüfen:

- sind die sechs Hauptbereiche verständlich,
- sollen Setup-Seiten nach App oder nach Aufgabe gruppiert werden,
- brauchen Playbooks eine eigene Sektion,
- wie sieht die Rail auf 1366 px, 1024 px und Mobile aus,
- bleiben aktive Sektionen bei Reload und Soft-Navigation offen.

### P1 — Schüler-Vorschau

Die Vorschau darf nicht mit einem echten Schülerzugang verwechselt werden.

Zu prüfen:

- Banner-Position,
- Farbe und Kontrast,
- Rückweg,
- Sichtbarkeit von IT-/Setup-Links,
- Persistenz beim Seitennavigieren.

### P1 — Zurück-Navigation

Zu prüfen:

- sollen „Zurück“, „Zur Übersicht“ und „Zur Anwendung“ einheitlich sein,
- welches Ziel ist bei Setup-Seiten das sinnvollste,
- bleiben das Portal und die vorherige Rolle erhalten.

### P2 — Touch und Accessibility

- 44 px Hauptziele.
- Setup-Tabs per Pfeiltaste, Home und End.
- Focus-Zustände.
- Active-States in IT-/Portal-Rails.
- Dark Mode.
- Long labels und mobile Wrap.

---

## Gewünschtes Zielbild

Der Designer soll keine neue Produktwelt entwerfen, sondern diese bestehende Oberfläche verbessern.

Ziel:

- weniger kognitive Last,
- sofort sichtbarer Arbeitsmodus,
- klarer App-Rollen-Kontext,
- eindeutige Setup-/App-Paarung,
- reduzierte IT-Navigation,
- konsistente Breadcrumbs,
- sichere Rückwege,
- klare Schüler-Vorschau,
- gute Tastatur- und Touchbedienung.

Nicht gewünscht:

- komplett neues Erscheinungsbild,
- neue App-Logik,
- neue Berechtigungskaskaden,
- zusätzliche Modals als erste Lösung,
- übermäßig dekorative Elemente,
- Playbooks als gleichwertige Primärkategorie,
- laufende Apps als Duplikate in der IT-Rail.

---

## Übergabeprompt

Der folgende Text kann direkt an einen externen UX-/UI-Designer weitergegeben werden:

```text
Bitte analysiere und verbessere die Portal-/IT-Navigation der vorliegenden MS365-Schul-Tools-App.

Ausgangslage:
- Die App wird von IT-Admins, Lehrkräften, Klassenvorständen, Direktionen und Schülern genutzt.
- Einige IT-Admins besitzen zusätzlich eine App-Rolle wie Klassenvorstand oder Lehrkraft.
- Die App hat eine Portalansicht für laufende Schul-Apps und eine IT-Ansicht für Setup, Listen, Berechtigungen und Betrieb.
- Der Benutzer kann mit einem Portal/IT-Switcher zwischen beiden Ansichten wechseln.

Vorhandene Screenshots:
1. Portalansicht mit Schulaktivitäten und Klassenvorstand-Rolle.
2. IT-Ansicht mit Schulaktivitäten-Setup.
3. IT-Übersicht mit linker Navigation.
4. Schüler-Vorschau.

Zu prüfende Kernfragen:
1. Ist innerhalb von maximal zehn Sekunden klar, ob der Benutzer im Portal oder in IT arbeitet?
2. Sind Arbeitsmodus, App-Rolle und Ansicht klar voneinander getrennt?
3. Wie soll eine Person mit mehreren Rollen dargestellt werden?
4. Wie wird eine laufende App am besten mit ihrem Setup verbunden?
5. Wie soll der Wechsel Portal -> IT funktionieren?
6. Wie soll der Wechsel IT -> Portal funktionieren?
7. Ist die linke IT-Navigation klar genug für IT-Admins und nicht zu dicht für Erstnutzer?
8. Wie werden Setup-Namen, Playbooks und laufende Apps visuell unterschieden?
9. Wie wird die Schüler-Vorschau eindeutig als Vorschau markiert?
10. Sind Breadcrumb, Rückweg und aktive Navigation konsistent?

Zu berücksichtigen:
- bestehende Shell-/Rail-Struktur,
- bestehende App-Rollen,
- Portal-/IT-Switcher,
- Setup-/App-Routing,
- Desktop und Mobile,
- Dark Mode,
- 44px-Touchziele,
- Tastaturbedienung,
- bestehende IT-Setup-Flows,
- keine Änderung der Berechtigungslogik,
- kein kompletter Visual Rebrand.

Gewünschtes Ergebnis:
- Kritische Analyse mit P0/P1/P2/P3-Befunden.
- Konkrete Wireframes oder Mockup-Hinweise für Desktop und Mobile.
- Vorher/Nachher-Vorschlag für:
  - Header-Kontext,
  - Portal/IT-Switcher,
  - App-Rollenanzeige,
  - Schüler-Vorschau,
  - IT-Rail,
  - Setup-/App-Paarung,
  - Breadcrumb und Zurücknavigation.
- Eine priorisierte Iteration 1 und eine Iteration 2.
- Keine generischen Musterempfehlungen. Bitte konkrete Komponenten, Positionen, Zustände und Copy.

Bitte antworte in diesem Format:
1. Zusammenfassung.
2. P0/P1/P2/P3-Befunde.
3. Für jeden Befund: Datei/Bereich, Warum problematisch, konkrete Empfehlung, Akzeptanzkriterium.
4. Empfohlene Desktop-Variante.
5. Empfohlene Mobile-Variante.
6. Zwei Iterationen.
7. Offene Entscheidungen oder Annahmen.
```

---

## Erwartetes Feedbackformat

Der externe Designer sollte:

1. Befunde nach P0 bis P3 ordnen.
2. Jeden Befund auf einen konkreten Bildschirmbereich beziehen.
3. Warum, Nutzerwirkung und konkrete Empfehlung nennen.
4. Desktop- und Mobile-Variante beschreiben.
5. App-Rollen, Vorschau und Setup-App-Paarung getrennt bewerten.
6. Keine reine Designstil-Kritik liefern, sondern Navigation, Zustände und Aufgabenfluss bewerten.

---

## Abnahmekriterien

Die nächste UI-Iteration ist erst abgenommen, wenn:

- Arbeitsmodus, App-Rolle und Ansicht klar getrennt sind.
- IT+KV-Nutzer beide Identitäts-/Rollenebenen verstehen.
- Portal→IT auf der laufenden App zur passenden Setup-Seite führt.
- IT→Portal von der Setup-Seite zur passenden Anwendung führt.
- Schüler-Vorschau immer als Vorschau gekennzeichnet ist.
- IT-Rail aktive Setup-Zeilen korrekt markiert.
- Breadcrumb, Zurück und aktive Navigation übereinstimmen.
- Haupt-Switcher und Haupt-Toolziele mindestens 44 px hoch sind.
- Setup-Tabs per Tastatur bedienbar sind.
- Mobile-Drawer und Kontextstatus keine Inhalte verdecken.

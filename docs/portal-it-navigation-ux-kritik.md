# UX-Analyse: Portal, IT und Schul-Tools Setup

**Stand:** 2026-12-01
**Methode:** Zwei isolierte Prüfungen — UX/Informationsarchitektur sowie technische Zustands- und Routingprüfung
**Übergabe:** [Portal-/IT-UI-Handoff mit Screenshots](ux-uebergabe/portal-it-ui-handoff.md)
**Browserprüfung:** Nicht verfügbar; die Analyse basiert auf Quellcode, Tests und den bereitgestellten Screenshots

## Kurzfazit

Das aktuelle Konzept ist **nicht falsch, aber noch nicht erstklassig verständlich**.

Der Portal/IT-Switcher trennt bereits zwischen Nutzung und Einrichtung. Die Anwendung verwendet dafür zwei konsequente Navigationsräume, aktive Hervorhebung und Setup-App-Zuordnungen. Für einen IT-Admin oder eine Person mit mehreren Rollen ist die Grenze jedoch derzeit noch nicht sichtbar genug:

- Eine Person kann im Header IT, im App-Kopf eine andere App-Rolle und in der linken Navigation eine dritte Kontextspur sehen.
- „Portal“, „IT“, „Schüler-Vorschau“, „Lehrkraft“, „Klassenvorstand“ und „Schul-IT“ vermischen Arbeitsmodus, Persona und Berechtigung.
- Die laufende App und ihre Setup-Seite sind technisch verbunden, werden im UI aber nicht immer als zusammengehöriges Paar erklärt.
- Der erste Eindruck ist bei der IT-Arbeitsfläche zu dicht und bei Portal/IT zu abstrakt.

Das Ziel der nächsten Iterationen sollte sein:

1. **Ein persistent sichtbarer Kontext im Header:** Arbeitsmodus, App-Rolle und Vorschau.
2. **Ein klarer Wechsel zwischen Anwendung und Setup**, nicht nur eine implizite URL-Zuordnung.
3. **Eine reduzierte IT-Navigation**, die zu Aufgaben führt statt Werkzeuge aufzuzählen.

---

## Wie der Nutzer die App heute versteht

### IT-Administrator

Ein IT-Admin will bei der IT-Ansicht sofort wissen:

- Ich verwalte die Schule oder ein Setup.
- Ich bin nicht gerade in der normalen Lehreransicht.
- Ich kann diese Seite zurück zur Anwendung wechseln.
- Diese App hat eine besondere Berechtigungsrolle oder Vorschau.

Heute sieht ein IT-Admin:

- oben: Portal / IT,
- links: verschiedene IT-Bereiche,
- im Werkzeug: aktive Setup-Seite oder laufende App,
- im App-Kopf: eine eigene Rollenanzeige,
- im Konto: weitere Identitäts-/Vorschauinformationen.

Das ist technisch vielstufig, aber visuell nicht als ein klarer mentaler Status gegliedert.

### IT-Admin mit Klassenvorstandsrolle

Die Person hat mindestens zwei legitime Ebenen:

1. **Arbeitsmodus:** IT oder Portal.
2. **App-Rolle:** IT-Administrator, Klassenvorstand, Lehrkraft, Direktion oder Schüler-Vorschau.

Diese Ebenen dürfen nicht ineinanderfallen:

- „Klassenvorstand“ ist keine Aussage über den Arbeitsmodus.
- „IT“ ist keine App-Rolle.
- „Schüler-Vorschau“ ist keine echte Schülerberechtigung.

Die App muss beide Ebenen verstehen lassen und anstelle eines einzelnen Rollenworts immer den Zusammenhang anzeigen.

### Lehrkraft oder Schüler

Diese Rollen brauchen keine IT-/Setup-Konzepte, solange sie nicht ausdrücklich in der Vorschau oder mit IT-Rechten arbeiten. Die Portalansicht ist für sie klarer, wenn:

- keine IT-Einrichtungswerkzeuge sichtbar sind,
- der aktive Schulalltag hervorgehoben ist,
- Setup-Seiten nie versehentlich in der Portalnavigation erscheinen.

---

## Heuristikbewertung

| # | Heuristik | Punkte | Kernaussage |
|---|---|---:|---|
| 1 | Sichtbarkeit des Systemstatus | 2 | Aktive Seite und Rail sind sichtbar, aber Arbeitsmodus und Rolle werden nicht als zusammenhängender Kontext gezeigt. |
| 2 | Passung zur realen Welt | 3 | Deutsche Schulbegriffe sind passend; „IT-Backend“ vermischt Arbeitsort und Berechtigung. |
| 3 | Kontrolle und Freiheit | 2 | Zurückwege existieren, aber ihre Ziele sind uneinheitlich. |
| 4 | Konsistenz und Standards | 2 | Mehrere UIs behandeln „Portal“, „IT“, „Vorschau“ und Rollen unterschiedlich. |
| 5 | Fehlervermeidung | 2 | Stale Shell-Auswahl oder Vorschauwechsel können überraschend wirken. |
| 6 | Wiedererkennung statt Erinnerung | 2 | Setup-App-Paarung ist technisch vorhanden, wird für Nutzer aber nur teilweise sichtbar. |
| 7 | Effizienz | 3 | Rail, Suche und Setup-Wizard sind für Wiederholungen effizient. |
| 8 | Ästhetik und Minimalismus | 2 | Zu viele zugleich sichtbare Navigationsebenen und Identitätsinformationen. |
| 9 | Fehlererkennung und Recovery | 2 | Breadcrumb und Zurück sind vorhanden, aber nicht immer zweideutigkeitsfrei. |
| 10 | Hilfe und Dokumentation | 1 | Der Unterschied zwischen Modus, Rolle und Preview ist nicht direkt erklärt. |
| **Gesamt** | | **21/40** | **Mäßig bis schwach; Konzept ist vorhanden, Verständlichkeit nicht** |

---

## Detektorbefunde

Der mechanische UI-Detektor fand fünf Befunde:

- `index.html:153`: Layout-Eigenschaft wird animiert.
- `index.html:343`: dekorativer Raster-/Linienhintergrund.
- `index.html:126`: Schriftkontext nutzt nur eine dominante Schriftfamilie.
- `index.html:91`: farbiger Leuchteffekt als Schatten.
- `tools/schulaktivitaeten-setup.html:100`: zu flache Typenhierarchie.

Die Treffer sind teilweise bestehende Oberflächenmuster oder contextuell vertretbar. Für die Navigation sind sie nicht die Hauptursache.

---

## Prioritäre UX-Probleme

### P0 — Der Kontext „Wo + Wer“ ist zu schwach

Der Nutzer sieht eine Kombination aus:

- Portal oder IT,
- Lehrer/Schüler/IT-Rolle,
- App-Rolle,
- Setup oder Anwendung,
- aktiver Breadcrumb.

Diese Informationen sind noch nicht als Einheit sichtbar.

**Folge:** Ein IT-Admin kann nicht sofort sagen, ob er gerade administriert, eine Portalansicht nur testet oder in einer App als KV arbeitet.

**Empfohlene Lösung:**

```text
Arbeitsmodus   IT
App-Rolle      Klassenvorstand
Ansicht        Schulaktivitäten Setup
Rechtequelle   Entra-Gruppe / Stammdaten
```

Die Informationen sollten in einer einzigen, kleinen Statuszone stehen. Nicht in mehreren verstreuten Chips.

### P0 — Setup und laufende App sind nicht als Paar klar

Aktuell kann die IT-Navigation eine Setup-Seite aktiv markieren, während der Nutzer in einer laufenden App bleibt. Das wirkt nach „falschem Highlight“.

**Empfohlene Lösung:**

- Setup-Seiten bekommen eine sichtbare Zweigleisigkeit:
  - „Zur Anwendung“
  - „Zurück zum Setup“
- Wenn die App geöffnet ist, markiert die Navigation:
  - `Schulaktivitäten` → laufende Anwendung
- Wenn das Setup geöffnet ist, markiert die Navigation:
  - `Schulaktivitäten Setup`
- Der Breadcrumb sagt klar: `IT → Schul-Tools Setup → Schulaktivitäten`.

### P1 — Portal/IT-Switcher erklärt die Konsequenz nicht

„Portal“ und „IT“ sind zu kurze Labels, wenn dahinter Navigations-, Rechte- und Rollenwechsel liegen.

**Empfohlene Lösung:** Zwei klar beschriftete Aktionen:

- `Portal` — „Meine Schul-Apps“
- `IT` — „Einrichtung und Verwaltung“

Beim Wechsel kurz bestätigen:

- `IT-Modus: Schul-Tools Setup, Listen, Berechtigungen`
- `Portal-Modus: Schulaktivitäten als Klassenvorstand`

### P1 — Schüler-Vorschau ist visuell zu schwach gebrandet

Die Vorschau kann mit einem echten Schülerzugang verwechselt werden.

**Empfohlene Lösung:**

- Dauerbanner: `Schüler-Vorschau – keine echte Schüleranmeldung`
- Deutliches Gitter-/Band-Signal im Header
- Keine Setup-/IT-Links
- Klarer Button `Zur normalen Ansicht`

### P1 — IT-Navigation ist zu breit

Die IT-Leiste hat viele Hauptbereiche, Setup-Einträge, Experteneinträge und Playbooks. Für Erstnutzer wirkt sie wie ein Werkzeugkatalog statt wie eine Aufgabenliste.

**Empfohlene Lösung:**

- Hauptbereiche: Stammdaten, Identitäten, Klassen & Unterricht, Schul-Tools Setup, Betrieb, Aufräumen.
- Setup-Einträge in klarer Gruppe.
- Playbooks nur als Einrichtungsbegleitung, nicht als gleichwertige Hauptwerkzeuge.
- Expertenwerkzeuge hinter einem klaren `Weitere Werkzeuge`.

### P2 — Zurück- und Back-Ziele sind uneinheitlich

„Dashboard“, „Zur Übersicht“, „Zurück zum Planer“ und Setup-„Zurück“ führen auf unterschiedliche Ebenen.

**Empfohlene Lösung:**

- Immer das Ziel beschriften:
  - `Zurück zur Portal-Übersicht`
  - `Zurück zum Schulaktivitäten-Setup`
  - `Zurück zur Setup-Liste`
- Keine generischen Dashboard-Links, wenn ein genauer Kontext möglich ist.

---

## Persona-Risiken

### IT-Administrator

- Kann in der Portalansicht landen und glaubt, im falschen Modus zu sein.
- Sieht mehrere IT-Bereiche, aber keine priorisierte Aufgabe.
- Kann Setup und laufende App nicht sofort unterscheiden.
- Kann einen gespeicherten Zustand übernehmen, der nicht zu seiner aktuellen Rolle passt.

### IT-Admin mit Klassenvorstandsrolle

- Portalerfasst entweder IT oder Klassenvorstand, aber nicht zwingend beide klar.
- Beim Wechsel Portal → IT muss `Schulaktivitäten Setup` erwartet werden.
- Beim Wechsel zurück ins Portal sollte die vorherige App-Rolle restauriert werden.
- Die Rolle darf nicht still auf Lehrkraft oder Direktion wechseln.

### Lehrkraft

- Soll keine IT-/Setup-Einträge sehen.
- Muss klar erkennen, ob sie als Lehrkraft oder Klassenvorstand in der App handelt.
- Der Portal-Rail sollte ihr keinen zusätzlichen Systemstatus anzeigen.

### Schüler-Vorschau

- Muss als Vorschau sichtbar sein.
- Darf keine Setup-/Administrationslinks sehen.
- Muss einen einfachen Weg zurück zur eigenen IT-/Portalansicht haben.

---

## Iteration 1 — Kontext, Paarung und Rollenmodell

### Ziel

Der Nutzer versteht in den ersten zehn Sekunden:

1. welcher Arbeitsmodus aktiv ist,
2. welche App-Rolle aktiv ist,
3. ob er im Setup oder in der laufenden Anwendung ist,
4. wohin Zurück führt,
5. ob er eine Vorschau verwendet.

### Änderungen

1. **Kontextsperre im Header**

```text
[Portal | IT]
Aktiv: Schul-IT
App-Rolle: Klassenvorstand
Ansicht: Schulaktivitäten Setup
```

2. **Dreiteilige Statusanzeige**

- Arbeitsmodus
- App-Rolle
- Ansicht/Seite

3. **App-/Setup-Umschaltung**

Auf App-Seiten:

- `Zur Anwendung`
- `Zum Setup`

Auf Setup-Seiten:

- `Zum Setup`
- `Zur Anwendung`

4. **Explizite Portal-/IT-Landing-Ziele**

- IT-Wechsel von einer laufenden App: passende Setup-Seite.
- IT-Wechsel ohne App-Kontext: `Schul-Tools Setup` oder IT-Übersicht.
- Portal-Wechsel von einem Setup: passende laufende App.
- Portal-Wechsel von einer technischen Seite: Portal-Startseite.

5. **Klare Schüler-Vorschau**

- Dauerbanner,
- kein Setup-Zugriff,
- leichter Rückweg.

### Akzeptanzkriterien

- Kein Wechsel ohne sichtbare Statusänderung.
- IT+KV sieht beide Identitätsebenen.
- App und Setup zeigen im linken Rail die erwartete Zeile aktiv.
- Kein unbekannter „Zurück“-Zieltext.
- Keine Setup- oder IT-Karte in der Schüler-Vorschau.

---

## Iteration 2 — Informationsarchitektur und Feinpolitur

### Ziel

Die Navigation wird für Erstnutzer und Power-User gleichermaßen effizient.

### Änderungen

1. **IT-Rail vereinfachen**

- `Stammdaten`
- `Microsoft 365`
- `Klassen & Unterricht`
- `Schul-Tools Setup`
- `Betrieb & Technik`
- `Aufräumen`

Setup-Seiten werden in der Kategorie `Schul-Tools Setup` gebündelt.

2. **Playbooks aus dem Hauptmenü entflechten**

- Playbooks erscheinen als sekündäre Setups bzw. `Hilfe/Anleitung`.
- Kein Playbook-Eintrag als gleichwertiges Primärwerkzeug.

3. **App-Rollen sichtbar, aber nicht dominant**

- Im App-Kopf als kompakter Kontextchip.
- Bei mehreren Rollen als auswählbarer Status, nicht nur als Text.
- Rolle immer mit Quelle: Entra, Stammdaten, Setup oder Demo-Vorschau.

4. **Touch-, Keyboard- und Tab-Qualität**

- 44px-Minimum für Haupt-Switches und Drawer-Kontrollen.
- Tabs mit `aria-selected`, `aria-controls`, roving tabindex und Pfeiltasten.
- Kein Layout-Property-Animation für Railbreite oder Setupdrawer.

5. **Erste-Nutzung führen**

- einmalige kurze Erklärung:
  - `Portal = Nutzung`
  - `IT = Einrichtung`
  - `Rolle = Rechte innerhalb der App`
- optionaler Direktlink: `Meine Setup-Seite öffnen`.

6. **Fehlende Routen ergänzen**

- Schulaktivitäten-Listen
- Elternlisten
- Maturaanmeldung
- Projektwochen
- Wahlfach
- jeweils Portal-App ↔ Setup-Seite.

### Akzeptanzkriterien

- Mehr als 44px Touch-Ziele für Hauptnavigation.
- Keine Seite erreicht die Setup-Sektion fälschlich.
- Keine Seite bleibt in der IT-Rail ohne aktiven Eintrag.
- Schüler- und Erstnutzeransicht enthalten keine Setup-Elemente.
- Tastaturbedienung kann Shell, Rail und Rollenstatus erreichen.

---

## Empfohlene Reihenfolge

1. Iteration 1 — Kontext, Rollen, Back-Ziele, Setup-/App-Paarung.
2. Iteration 2 — Navigation verdichten, Vorschau kennzeichnen, a11y und Touch polieren.
3. Kritischer Abschluss — erneuter UX-Critique nach beiden Iterationen.

---

## Zusammenfassung

Die technische Architektur ist bereits ausreichend stark für eine gute Lösung. Das Hauptproblem ist nicht die Datenlogik, sondern das **Mental Model**:

- Nutzer brauchen eine klare Trennung zwischen **Arbeitsmodus**, **App-Rolle** und **Setup/App-Seite**.
- Die IT-Navigation sollte nicht als Kopie aller Portal-Apps wirken.
- Die App sollte in jeder Ansichtsseite persistent zeigen, wo der Nutzer ist und was die aktuelle Rolle bedeutet.

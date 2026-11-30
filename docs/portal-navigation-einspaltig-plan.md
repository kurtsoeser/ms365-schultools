# Portal-Navigation: Analyse und Umsetzungsplan

**Stand:** 2026-11-30  
**Status:** Alle Phasen abgeschlossen – global für alle Schulen und Nutzer ausgerollt
**Ziel:** Ein verständliches Schulportal mit genau einer globalen Navigation für Lehrkräfte, Schüler:innen und Schul-IT

---

## 1. Entscheidungsvorlage

### Empfehlung

Die zweispaltige Navigation auf Werkzeugseiten sollte nicht weiter ausgebaut werden.

Empfohlen wird **eine linke, gemeinsame Navigationsleiste** mit folgendem Aufbau:

```text
┌────────────────────┬──────────────────────────────────────────────┐
│ Portal             │ Anträge und Formulare / Freistellungen       │
│                    ├──────────────────────────────────────────────┤
│ Dashboard          │ Freistellungen Lehrkräfte                     │
│ Unterricht         │ Direktion · Lehrkraft                         │
│ Anträge & Formulare│ [Übersicht] [Entscheidungen] [Alle] [Neu]     │
│   ├ Freistellungen  │                                              │
│   ├ sRDP           │ Hauptinhalt des aktuell geöffneten Werkzeugs  │
│ Schulalltag        │                                              │
│ Betrieb & Technik  │                                              │
│ Eltern & Ablauf    │                                              │
│ Kollegium          │                                              │
│ Intranet           │                                              │
└────────────────────┴──────────────────────────────────────────────┘
```

Die linke Leiste beantwortet ausschließlich:

1. **Wo bin ich?**
2. **Welches Werkzeug möchte ich öffnen?**

Der Hauptbereich beantwortet:

1. **Welche Ansicht dieses Werkzeugs sehe ich?**
2. **Welche Aktion möchte ich durchführen?**

### Begründung

Die zweite linke Leiste ist heute funktional, erhöht aber die kognitive Last:

- Nutzer müssen zwischen globaler und werkzeugspezifischer Navigation unterscheiden.
- Dieselbe Information erscheint doppelt: Werkzeugname, Icon, Bereich und Seitenpfad.
- Eine Werkzeugnavigation mit „Dashboard“, „Liste“, „Kalender“ oder „Neu“ ist räumlich von ähnlichen Begriffen auf der Portalebene kaum zu unterscheiden.
- Jede zusätzliche Portal-Kategorie konkurriert mit der zweiten Leiste um Breite.
- Mobil schrumpft der nutzbare Inhaltsbereich besonders stark.
- Jede Schul-App benötigt derzeit eigenes Markup und eigene CSS-Varianten für dieselbe Grundidee.

Das geplante Modell entfernt deshalb **nicht die Funktionen**, sondern trennt ihre Navigationsebenen sauber.

---

## 2. Ist-Analyse

### 2.1 Bestehende Stärken

Diese Grundlagen sollen erhalten bleiben:

- klare thematische Portal-Bereiche
- rollenspezifische Sichtbarkeit
- Lizenz- und Berechtigungsfilter
- konfigurierbare Home-Pins
- konfigurierbare Reihenfolge der Portal-Bereiche
- gemeinsame linke Leiste auf der Portal-Startseite
- bleibende IT-Navigation im IT-Modus
- bereits vorhandene Ansichtsmodelle der Werkzeuge über `viewsForRole`

Damit wird kein vollständiger Rewrite benötigt.

### 2.2 Vorhandene Problempunkte

| Problem | Auswirkung |
|---|---|
| Portal-Leiste plus Werkzeug-Leiste | zwei dauerhafte Navigationen, unklare Zuständigkeit |
| Werkzeug-Branding in der zweiten Leiste | Name und Icon werden mehrfach wiederholt |
| Interne Ansichten als vertikale Sidebar | zu viel horizontale Breite für einfache Tabs |
| „Neu“, „Kalender“, „Export“, „Administration“ gleichwertig wie Navigation | Aktionen und Navigation mischen sich |
| Unterschiedliche Shells pro Werkzeug | hoher Pflegeaufwand und uneinheitliche Interaktion |
| Mobile Darstellung meist gestapelt | Leisten verbrauchen wertvollen Platz vor dem Inhalt |
| Admin kann aktuell nur Reihenfolge und Home-Pins gestalten | Struktur, Bezeichnungen und App-Zuordnung sind noch kataloggebunden |

### 2.3 Relevanter vorhandener Aufbau

- Portal-Katalog und Sichten: [dashboard-audience-catalog.js](../src/shared/dashboard-audience-catalog.js)
- Portal-Startseite: [dashboard-audience-ui.js](../src/shared/dashboard-audience-ui.js)
- Portal-Leiste auf Werkzeugseiten: [portal-workspace-shell.js](../src/shared/portal-workspace-shell.js)
- IT-Arbeitsfläche: [it-workspace-shell.js](../src/shared/it-workspace-shell.js)
- IT-Katalog: [it-nav-catalog.js](../src/shared/it-nav-catalog.js)
- Schul-Konfiguration des Portals: [dashboard-portal-defaults-store.js](../src/shared/dashboard-portal-defaults-store.js)
- Admin-UI „Portal gestalten“: [dashboard-portal-defaults-admin-ui.js](../src/shared/dashboard-portal-defaults-admin-ui.js)

Die Migration kann auf diesen Modulen aufbauen.

---

## 3. Zielmodell: Vier klare Ebenen

### Ebene 1 – Portal- oder IT-Bereich

Beispiele:

- Unterricht
- Anträge und Formulare
- Schulalltag
- Betrieb & Technik
- Eltern & Ablauf
- Kollegium
- Intranet

Im IT-Modus stehen stattdessen etwa:

- Stammdaten
- MS365 Mitgliedschaft
- Klassen & Unterricht
- Personen
- Schuljahresstart
- Intranet
- Schul-Apps
- Aufräumen

### Ebene 2 – Werkzeug

Ein Werkzeug ist ein tatsächlicher Zielort:

- Schularbeiten-Planer
- Freistellungen Lehrkräfte
- Technik-Meldungen
- Teams-Antrag
- Raumplan

Werkzeuge erscheinen als Unterpunkte der aktiven Kategorie in derselben Leiste.

### Ebene 3 – Ansicht innerhalb des Werkzeugs

Beispiele:

- Übersicht
- Liste
- Kalender
- Meine Anträge
- Entscheidungen
- Systemadministration

Diese Ansichten gehören **nicht** in die globale linke Leiste. Sie werden abhängig von Rolle und Platzbedarf dargestellt als:

- horizontale Tabs, wenn alle Ansichten gut sichtbar sind
- horizontal scrollbare Tabs, wenn Labels länger sind
- „Weitere“-Menü für seltene oder administrative Ansichten

### Ebene 4 – Aktionen

Beispiele:

- Neue Schularbeit
- Neuer Antrag
- Export
- Import
- Freigeben
- Systemadministration

Aktionen erscheinen:

- prominent rechts im Werkzeug-Kopf, wenn es eine Primäraktion gibt
- als sekundärer Button daneben
- im „Weitere“-Menü, wenn sie selten oder gefährlich sind
- niemals als vermeintlich globaler Navigationspunkt

---

## 4. Verhalten auf verschiedenen Bildschirmgrößen

### Desktop

- eine dauerhaft sichtbare linke Leiste
- aktive Kategorie standardmäßig geöffnet
- andere Kategorien geschlossen, sofern keine gespeicherte Offen-Zustand-Regel entgegensteht
- Werkzeug-Ansichten als Tabs im Hauptbereich
- breite Tabellen und komplexe Inhalte erhalten die gesamte verbleibende Fläche

### Tablet und kleine Fenster

- dieselbe Navigationsstruktur
- linke Leiste über Schließen/Öffnen ein- und ausklappbar
- Tabs bleiben horizontal und werden bei Bedarf scrollbar
- primäre Aktion bleibt sichtbar

### Smartphone

- keine gestapelte statische Leiste
- globales Menü als modal- oder drawer-artige Seitenleiste
- Schließen durch Button, Klick außerhalb und Escape
- Fokus kehrt nach dem Schließen zum Menü-Button zurück
- Inhalt und Werkzeug-Aktionen erhalten die volle Breite

Es darf nur **einen Navigationsbaum** geben. Desktop und Mobile verwenden dieselben Einträge, statt zwei getrennte DOM- und Konfigurationsvarianten zu pflegen.

---

## 5. Rollen- und Konfigurationsmodell

Die Konfiguration wird in fünf Ebenen getrennt:

| Ebene | Entscheidet | Darf im Admin-Menü? |
|---|---|---|
| Produktkatalog | Welche Werkzeuge existieren und wohin sie führen | Nein |
| Lizenz und Paket | Welche Werkzeuge die Schule nutzen darf | Nur Betreiber |
| Berechtigung | Welche Person ein Werkzeug wirklich öffnen darf | Nein – Sicherheitsentscheidung im System |
| Schulportal-Konfiguration | Welche Kategorien/Apps einer Persona gezeigt und wie sie sortiert werden | Ja, durch Schul-IT |
| Persönliche Einstellungen | Favoriten, persönliche Reihenfolge, Canvas | User |

Wichtig: Eine Ausblendung im Menü ist **kein Zugriffsschutz**. Berechtigungen und Rollenprüfungen bleiben in den Werkzeugen und Datenquellen verbindlich.

### Ziel für „Portal gestalten“

Der Schul-IT-Bereich soll künftig pro Persona steuern können:

1. Kategorie sichtbar oder ausgeblendet
2. Kategorie umbenennen
3. Icon aus einer festen, validierten Auswahl wählen
4. Kategorien sortieren
5. Werkzeuge sortieren
6. Werkzeuge von einer Kategorie in eine andere verschieben
7. Werkzeuge ausblenden
8. Home-Pins festlegen
9. Live-Vorschau für Lehrkraft und Schüler:in
10. Änderung zurücksetzen beziehungsweise auf Produktstandard zurückfallen

Nicht vorgesehen ist eine freie URL-Bearbeitung. Nur bekannte Werkzeug-IDs aus dem Produktkatalog dürfen zugeordnet werden.

### Vorgeschlagene Konfiguration

Die bestehende Konfiguration `version: 1` mit `homePinned` und `sectionOrder` bleibt lesbar. Sie wird auf eine versionierte Struktur erweitert:

```js
{
  version: 2,
  lehrer: {
    homePinned: ['schularbeiten-planer', 'freistellung-planer'],
    sections: [
      {
        id: 'antraege',
        label: 'Anträge und Formulare',
        icon: 'bi-file-earmark-text',
        visible: true,
        toolIds: [
          'lehrer-freistellung-planer',
          'freistellung-planer',
          'srdp-anmeldung'
        ]
      }
    ]
  },
  schueler: {
    homePinned: [],
    sections: []
  }
}
```

Validierungsregeln:

- nur katalogbekannte `toolIds`
- keine doppelten Werkzeuge im selben Navigationsbaum
- keine unbekannten Icons
- mindestens „Dashboard“
- leere Kategorien werden nicht angezeigt
- deaktivierte oder nicht lizenzierte Werkzeuge werden trotz Konfiguration nicht angezeigt
- v1-Daten werden beim ersten Lesen deterministisch in v2 überführt
- bei ungültigen Daten gibt es einen klaren Produktstandard als Fallback, nicht stillschweigende Teilfehler

---

## 6. Technisches Zielbild

### 6.1 Gemeinsame Shell

Portal und IT sollen nicht zwei visuell und strukturell unabhängige Shells bleiben.

Empfohlen wird:

```text
workspace-navigation
├── renderer für Navigation
├── Datenadapter „Portal“
├── Datenadapter „IT“
├── aktive Route / aktives Werkzeug
├── Offen-/Zu-Status
└── Responsive Drawer-Verhalten
```

Vorhandene Module können schrittweise darauf vereinheitlicht werden, insbesondere:

- `portal-workspace-shell.js`
- `portal-workspace-nav.js`
- `it-workspace-shell.js`
- `it-workspace-nav.js`
- `shell-fluent.css`

Der erste Umbau darf nur gemeinsame Darstellung und Zustandslogik extrahieren. Ein gleichzeitiger SPA- oder iframe-Rewrite ist ausdrücklich nicht erforderlich.

### 6.2 Gemeinsame Werkzeugkopf-Komponente

Jede App erhält im Hauptbereich einen gleich aufgebauten Werkzeugkopf:

```text
Werkzeug-Icon  Werkzeugname
              Rolle / Datenquelle / kurzer Kontext

[Ansicht 1] [Ansicht 2] [Ansicht 3] [Weitere]     [Primäraktion]
```

Pflichtfelder:

- Werkzeugname
- aktuelle Ansicht
- verfügbare Rolle oder Zugriffsstatus
- Primäraktion, sofern vorhanden

Optional:

- Rückkehrkontext
- Datenquelle oder Synchronisationsstatus
- Export-/Weitere-Aktionen

### 6.3 Lokale Werkzeugnavigation entfernen

Die zweite Sidebar wird werkzeugweise ersetzt. Die bestehende View-Logik wird weiterverwendet:

```js
viewsForRole(role)
```

bleibt die fachliche Quelle. Nur das Rendering wechselt von

```text
<aside> → View-Buttons
```

zu

```text
Werkzeugkopf → Tabs / Overflow-Menü
```

Eventnamen und Zustandsübergänge wie `data-sa-view`, `data-fr-view` oder `data-pw-view` können in einer Pilotphase erhalten bleiben. So wird das Risiko begrenzt.

---

## 7. Schrittweiser Umsetzungsplan

### Phase 0 – Vertrag festziehen ✅

**Stand:** 2026-11-30 abgeschlossen

Phase 0 ändert noch keine Benutzeroberfläche. Sie friert jedoch das Zielmodell für die anschließende technische Umsetzung verbindlich ein.

#### 7.0.1 Navigationsvertrag

| Ebene | Quelle | Darstellung | Darf die IT im Portal gestalten? |
|---|---|---|---|
| Globaler Modus | Portal oder IT | gemeinsame linke Leiste | Portal ja; IT nur im Produktkatalog |
| Bereich | Portal-Sektion beziehungsweise IT-Aufgabe | Kategorie in der linken Leiste | Portal ja |
| Werkzeug | Katalogeintrag mit URL und Sichtbarkeit | Unterpunkt der aktiven Kategorie | Portal: Sichtbarkeit, Reihenfolge, Zuordnung |
| Ansicht | rollenabhängige View-Liste des Werkzeugs | Tabs, scrollbare Tabs oder „Weitere“ im Hauptbereich | Nein |
| Aktion | bestehende Buttons und Jump-/Create-Events | Primäraktion im Werkzeugkopf oder sekundäre Aktion im Inhalt | Nein |
| Rolle und Kontostatus | bestehende Auth-/Planerrollen | Werkzeugkopf oder kompaktes Kontoelement im Kopfbereich | Nein |
| Externer/Hilfe-Link | Ziel außerhalb der aktuellen App | Hilfe-/Weitere-Menü; nicht als Hauptnavigation | Bei Schnelllinks im Portal ja |

#### 7.0.2 Verbindliche Regeln

1. Es gibt genau **einen globalen Navigationsbaum** für Desktop, Tablet und Mobile.
2. Die globale Leiste enthält Bereiche und Werkzeuge, aber keine werkzeuginterne Ansicht wie „Kalender“, „Liste“ oder „Systemadministration“.
3. Nur die aktive Kategorie ist standardmäßig geöffnet. Inaktive Kategorien dürfen keine lange Werkzeugliste sichtbar halten.
4. Lokale Views bleiben fachlich durch `viewsForRole`, Rollenfilter, Statusgruppen oder die bestehende View-Liste bestimmt.
5. Bestehende View-IDs und Events bleiben in der ersten Migration stabil. Nicht geändert werden unter anderem:
   - `state.view`
   - `data-fr-view`
   - `data-lfr-view`
   - `data-sa-view`
   - `data-akt-view`
   - `data-pw-view`
   - `data-srdp-view`
   - korrespondierende Bindings in den Werkzeug-JavaScript-Dateien
6. „Neu“, „Antrag stellen“, „Termin anlegen“ und vergleichbare Aktionen sind keine Tabs, wenn sie ausschließlich eine Aktion auslösen oder ein Formular öffnen. Sie werden als Primäraktion im Werkzeugkopf geführt.
7. Ist eine Ansicht wie „Neue Aktivität“ Teil einer bestehenden belastbaren View-Logik, darf sie im ersten Migrationsschritt zunächst als Tab bleiben. Die fachliche State-Maschine wird nicht vor der visuellen Migration verändert.
8. „Systemadministration“, Export und andere seltene Ansichten bleiben erreichbar, werden aber ab vier bis fünf sichtbaren Views bevorzugt in „Weitere“ geführt.
9. Badges aus offenen Anträgen, Inbox-Zahlen oder Synchronisationsständen bleiben in der lokalen View-Navigation sichtbar.
10. Konto-, Rollen- und Demo-Umschalter verlassen die lokale Sidebar. Sie werden nicht Teil der globalen Portal-Leiste, sondern Teil des Werkzeugkopfs oder eines kompakten Konto-Menüs.
11. IT-Setup- und SharePoint-Links werden nicht automatisch zu Portal- oder Werkzeugtabs. Sie bleiben abhängig von Rolle und Kontext als Verwaltungsaktion sichtbar.
12. Admin-Konfiguration verändert ausschließlich die Darstellung und Zielanordnung. Auth, Lizenz und Fachberechtigungen bleiben server- beziehungsweise werkzeugseitig verbindlich.

#### 7.0.3 Einteilung der lokalen Views

Die sichtbaren lokalen Views werden vor der Migration in drei Gruppen eingeteilt:

| Gruppe | Beispiele | Ziel |
|---|---|---|
| Hauptansichten | Übersicht, Dashboard, Liste, Kalender, Meine, Offen | Tabs |
| Seltene oder administrative Ansichten | Bericht, Export, Regeln, Systemadministration | „Weitere“ |
| Primäraktion | Neu, Antrag stellen, Termin anlegen, Aufgabe anlegen | Button im Werkzeugkopf |

Die fachlichen View-Modelle bleiben zunächst unverändert. Die Gruppierung ist eine Darstellungsentscheidung, nicht bereits eine Umsortierung des States.

#### 7.0.4 Inventar – komplexe Planer

Diese Werkzeuge besitzen bereits rollenabhängige View-Quellen. Sie bilden die technische Kernmigration.

| Werkzeug | Aktuelle View-Quelle | Besondere Fälle | Pilot-/Migrationsrang |
|---|---|---|---|
| Freistellungen Schüler | `navSectionsForRole` / `VIEWS` in `freistellung-planer-state.js` | Schüler, KV, Direktion; Entscheidungen; Systemadministration | **Pilot 1** |
| Freistellungen Lehrkräfte | `navSectionsForRole` / `VIEWS` in `lfr-state.js` | Lehrkraft, Direktion; Export; Systemadministration | **Pilot 2** |
| Schularbeiten-Planer | `viewsForRole` / `VIEWS` in `schularbeiten-planer-state.js` | Schüler; neue Schularbeit; Regeln; Export | nach Pilot |
| Schulaktivitäten-Planer | `navSectionsForRole` / `VIEWS` in `schulaktivitaeten-planer-state.js` | KV-Capability; Entscheidungen; Regeln; Kostenschwellen | nach Pilot |
| Projektwochen | `navSectionsForRole` / `VIEWS` in `projektwochen-state.js` | Schüler-Buchung; Plan/List/Kalender-Normalisierung; Bookings; Teilnehmer | nach Pilot |
| sRDP-Anmeldung | `navSectionsForRole` / `VIEWS` in `srdp-anmeldung-state.js` | Schüler, Lehrkraft, Admin; KV-Capability; viele fachliche Zielansichten | nach Pilot |

#### 7.0.5 Inventar – schlanke Alltags-Apps

Diese Werkzeuge haben kurze, lokal definierte View-Listen. Ihre fachliche Logik ist meist einfacher, die zweite Sidebar dient vor allem als Rahmen.

| Werkzeug | Lokale Views | Aktuelle Sonderfälle | Migrationsklasse |
|---|---|---|---|
| Einsammler | Übersicht, Liste, Neu, Detail, Links, System | Detail/Links nur mit Auswahl; öffentliche Seite | einfache Tabs + Primäraktion |
| Elternbrief | Übersicht, Briefe, Editor, Empfänger, Links, System | Auswahlzustände; externe Leseseite | einfache Tabs + Primäraktion |
| Krankmeldung | Inbox, manuell melden, System | System nur Admin; öffentliches Formular | sehr einfach |
| Kollegiumsumfragen | Übersicht, Vorlagen, Umfragen, Auswertung, System | nicht administrative Lehrkräfte sehen nur Hinweis/Antwort-Link | rollenabhängig einfach |
| Teams-Antrag | Übersicht, Neu, Meine, Offen, Alle, Einstellungen | Badges; IT-Inbox; Antragsteller | einfache Tabs + Badge |
| Termine | Kalender, Termin anlegen, Abwesenheit, Kalenderquellen | IT-only Quellen; Abwesenheit ist Übergang in anderes Tool | sehr einfach |
| Aufgaben | Meine, Liste, Neu, Erledigt, Alle offen, System | Admin-Erweiterung; Demo-Rollenumschalter | einfache Tabs |
| Technik-Meldungen | Meine, Neu, Erledigt, Zugänge, IT-Inbox, System | Admin-Inbox; Demo-Rollenumschalter | einfache Tabs |
| Raumplan | Übersicht, Raumliste, Import, Plan, Technik, System | Schreibansichten nur Admin | einfache Tabs |
| Ausgaben | Übersicht, Inventar, Ausgeben, Offen, Typen, System | mehrere Admin-only Views | mittlerer Umfang |
| Wahlfach-Zuteilung | gruppierte Views aus `navSectionsForWz` | Direktion/KV/Lehrer-Wege; Rollenhinweis; externe Schüler-Anmeldung | mittlerer Umfang |

#### 7.0.6 Anwendungen ohne zweite dauerhafte Sidebar

Diese Anwendungen erhalten in Phase 0 keine eigene Sidebar-Migration:

| Werkzeug/Seite | Grund |
|---|---|
| Elternsprechtag | einzelne Tagesansicht ohne zweite dauerhafte Werkzeugnavigation |
| Wahlfach-Anmeldung | fokussiertes Schülerformular |
| öffentliche Lesen-/Antwortformulare | bewusst isolierte Außenseiten |
| SharePoint-Intranet | externer Zielort |
| OneNote-Inhalte verteilen | spezialisierter Verteil-Workflow, separat nach Pilot prüfen |

#### 7.0.7 Pilotgrenze

Der Pilot umfasst ausschließlich:

1. `freistellung-planer`
2. `lehrer-freistellung-planer`

Im Pilot werden nicht gleichzeitig geändert:

- fachliche Rollenauflösung
- Datenquellen
- Freigabelogik
- Statusmodelle
- Deep-Link- und Query-Parameter
- Portal-Katalog
- Lizenzprüfung
- persönliche Canvas- oder Favoritenlogik
- IT-Navigation und iframe-Verhalten

Der Pilot soll beweisen, dass sich **nur Darstellung und Navigation** ändern können, ohne Fachlogik zu anfassen.

#### 7.0.8 Zustands- und Routingvertrag

Die Migration darf keine bestehende erreichbare View in ein implizites Untermenü verschieben, ohne deren Ziel eindeutig aufzulösen.

Erforderlich ist:

- aktive View in `state.view`
- stabile URL- oder Hash-Auflösung, sofern vorhanden
- `aria-current="page"` für den aktuellen Werkzeugpfad
- `aria-selected` beziehungsweise semantische Tab-Zustände für lokale Views
- deterministischer Fallback auf die erste für die Rolle erlaubte View
- kein Zugriff auf nicht erlaubte View allein durch DOM- oder Datenattribut-Manipulation
- View-Wechsel über bestehende Event-Bindings, nicht über unkontrollierte neue Routerlogik
- Deep-Link auf eine lokale View wird weiterhin auf dieselbe fachliche View aufgelöst

#### 7.0.9 Admin-Konfigurationsgrenze

Die zukünftige Portal-Konfiguration darf pro Persona Folgendes überschreiben:

- Sichtbarkeit und Reihenfolge von Kategorien
- sichere Bezeichnung und Icon einer Kategorie
- Sichtbarkeit und Reihenfolge von Werkzeugen
- Zuordnung eines katalogbekannten Werkzeugs zu einer Kategorie
- Home-Pins

Nicht überschreibbar durch die Schul-IT:

- Ziel-URL eines Produkts
- Lizenzpaket
- Werkzeugberechtigung
- Rollen eines Werkzeugs
- lokale Views und fachliche Aktionen
- Authentifizierungslogik

#### 7.0.10 Test-Baseline

Der Bestand hat derzeit keine gezielten Tests für:

- `dashboard-portal-defaults-store.js`
- `portal-workspace-nav.js`
- `portal-workspace-shell.js`
- Navigationsergebnis aus Katalog + Lizenz + Persona + Schulkonfiguration
- View-Navigation der Planer

Vor Phase 1 werden deshalb die folgenden Testfälle als Prüfnetz ergänzt:

1. v1-Konfiguration normalisieren
2. unbekannte oder doppelte Werkzeug-ID ablehnen
3. sichtbaren Portalbaum aus Katalog und Schulkonfiguration auflösen
4. IT-Baum unverändert neben dem Portalbaum auflösen
5. aktive Kategorie und aktives Werkzeug aus einer Tool-URL bestimmen
6. nur erlaubte lokale Views für Lehrer, Schüler, KV, Direktion und Admin zurückgeben

#### Phase-0-Ergebnis

**Abgeschlossen**

- Portal-Modus und IT-Modus als zwei Datenquellen einer gemeinsamen Shell bestätigt
- globale Navigation, Werkzeugansichten und Aktionen verbindlich eingeordnet
- komplexe Planer und schlanke Alltags-Apps inventarisiert
- Zielstruktur, Pilotgrenze und Admin-Konfigurationsgrenze festgelegt

**Freigabe für Phase 1**

- Navigations- und Zustandsvertrag ist dokumentiert
- komplexe Planer und schlanke Alltags-Apps sind inventarisiert
- Pilot ist auf zwei Freistellungswerkzeuge begrenzt
- aktuell unbetroffene beziehungsweise isolierte Seiten sind benannt
- Migration kann ohne Änderung fachlicher View-IDs beginnen
- kein visueller oder fachlicher Umbau wurde in Phase 0 vorgenommen

**Abnahmekriterium erfüllt**

Für beide Pilotwerkzeuge ist eindeutig, welche Einträge global, lokale Ansicht oder Aktion sind; alle derzeit bekannten Views und Sonderfälle sind dokumentiert.

---

### Phase 1 – Datenmodell und Auflösung vereinheitlichen ✅

**Stand:** 2026-11-30 umgesetzt

**Aufgaben**

- `dashboard-portal-defaults-store.js` auf v2 mit v1-Migration erweitern
- Katalog, Sichtbarkeit, Lizenz und Schul-Konfiguration in einer Auflösung zusammenführen
- eine Funktion liefert den finalen Navigationsbaum pro Persona
- eine parallele Funktion liefert den IT-Navigationsbaum
- ungültige oder veraltete Konfiguration deterministisch validieren

**Vorgesehene Hauptdateien**

- `src/shared/dashboard-portal-defaults-store.js`
- `src/shared/dashboard-audience-catalog.js`
- `src/shared/portal-workspace-nav.js`
- `src/shared/it-workspace-nav.js`

**Abnahmekriterium**

Portal-Startseite und Werkzeugseite erzeugen aus derselben Datenquelle exakt denselben sichtbaren Baum.

#### Phase-1-Ergebnis

Umgesetzt in:

- `src/shared/dashboard-portal-defaults-store.js`
- `src/shared/dashboard-audience-ui.js`
- `src/shared/dashboard-portal-defaults-admin-ui.js`
- `src/shared/portal-workspace-nav.js`
- `tests/dashboard-portal-defaults.test.mjs`
- `tests/portal-workspace-nav.test.mjs`

Technischer Stand:

- Konfigurationsversion 2 mit vollständigen Sektionsdefinitionen
- v1-Daten werden bei jedem Lesen verlustarm nach v2 normalisiert
- `sectionOrder` bleibt als abgeleiteter Kompatibilitätswert erhalten
- nur bekannte Portal-Sektionen, Portal-Werkzeuge und Bootstrap-Icons werden akzeptiert
- ein Werkzeug kann pro Persona nur einer Sektion zugeordnet werden
- leere, ausgeblendete oder durch aktuelle Rolle/Lizenz gefilterte Sektionen verschwinden im finalen Baum
- v2-Konfiguration kann Werkzeuge zwischen bekannten Sektionen verschieben
- `resolvePortalSections` ist die gemeinsame Auflösung für Portal-Dashboard und Werkzeugseiten
- gespeicherte Sitzungsbäume werden an die aktuelle Schulkonfiguration und neue Werkzeugzuordnung angeglichen
- die bestehende Admin-Vorschau liest dieselbe v2-Sektionsreihenfolge und dieselben Bezeichnungen

**Abnahmekriterium erfüllt**

Portal-Startseite und Werkzeug-Shell nutzen dieselbe Resolver-Funktion. Migration, Sichtbarkeitsfilter, Sortierung, Umordnung und Sitzungsabgleich sind durch fokussierte Tests abgedeckt.

---

### Phase 2 – Admin kann die eine Spalte gestalten ✅

**Stand:** 2026-11-30 umgesetzt

**Aufgaben**

- bestehendes „Portal gestalten“ erweitern:
  - Kategorie umbenennen
  - Kategorie ein-/ausblenden
  - Kategorie und Apps verschieben
  - Home-Pin und Navigations-UI trennen
- Vorschau zeigt die echte spätere Leiste inklusive aktiver Kategorie
- „Auf Standard zurücksetzen“ und „ungültige Zuordnung“ verständlich behandeln
- Vorschau getrennt für Lehrkraft und Schüler:in

**Abnahmekriterium**

Ein IT-Admin kann die Endnutzer-Navigation komplett vorbereiten, ohne Code oder Produktdateien anzupassen.

#### Phase-2-Ergebnis

Umgesetzt in:

- `src/shared/dashboard-portal-defaults-store.js`
- `src/shared/dashboard-portal-defaults-admin-ui.js`
- `dashboard-werkzeug-zugriff.html`
- `tests/dashboard-portal-defaults.test.mjs`

Der Bereich „Portal gestalten“ bietet jetzt pro Lehrkraft-/Schüler-Sicht:

- Kategorie sichtbar oder ausgeblendet
- sichere Bezeichnung
- Icon aus einer festen Auswahl
- Kategorien nach oben oder unten verschieben
- Apps einer Kategorie zuordnen oder aus der Seitenleiste nehmen
- Apps innerhalb einer Kategorie sortieren
- Home-Pins weiterhin getrennt verwalten
- Live-Vorschau der final gefilterten Seitenleiste inklusive geöffneter erster Kategorie

Die Admin-Operationen sind in zentralen Store-Funktionen umgesetzt. Das HTML schreibt keine Rohkonfiguration selbst.

**Verifikation**

- Store-Tests decken Metadatenänderung, Verschiebung, Entfernung und App-Reihenfolge ab
- Browsercheck bestätigt Speichern, Live-Vorschau, Ausblenden, App-Verschiebung und Reset
- Im geprüften Desktop-Viewport entsteht kein horizontaler Überlauf
- bestehende Rollen- und Zugriffsmatrix bleibt maßgeblich; eine nicht freigegebene App erscheint nicht im Editor-Ergebnis

**Abnahmekriterium erfüllt**

Schul-IT kann die eine Portal-Spalte ohne Code vorbereiten. Die Vorschau und die spätere Portal-Navigation lesen dieselbe aufgelöste v2-Konfiguration.

---

### Phase 3 – Gemeinsame eine Leiste ✅

**Stand:** 2026-11-30 umgesetzt

**Aufgaben**

- gemeinsame Komponenten für Marke, Kategorie, Werkzeug, aktueller Zustand und Collapse herstellen
- Desktop- und Mobile-Markup aus einem Navigationsbaum rendern
- Portal und IT optisch angleichen, Inhalte und Datensätze aber getrennt halten
- `aria-current="page"`, `aria-expanded` und Fokuszustände vollständig setzen
- Context-/Breadcrumb-Leiste oberhalb des Inhalts klein und eindeutig halten

**Abnahmekriterium**

Eine Werkzeugseite enthält nur noch **eine globale Navigation**. IT- und Portal-Modus verwenden dieselbe Shell-Struktur.

#### Phase-3-Ergebnis

Umgesetzt in:

- `src/shared/workspace-navigation-shell.js`
- `src/shared/workspace-navigation-shell.css`
- `src/shared/portal-workspace-shell.js`
- `src/shared/portal-workspace-shell.css`
- `src/shared/it-workspace-shell.js`
- `src/shared/dashboard-audience-ui.js`
- `src/shared/shell-fluent.css`
- `tests/workspace-navigation-shell.test.mjs`

Portal-Startseite, Portal-Werkzeugseiten und IT-Arbeitsfläche verwenden jetzt:

- dieselbe gemeinsame Rail-Struktur
- dieselben Klassen für Brand, Home-Link und Navigation
- denselben mobilen Drawer ab 900 Pixel
- gemeinsamen Menü-Button, Schließen-Button und Backdrop
- Escape-Schließen und Fokusumschaltung innerhalb des offenen Drawers
- automatisches Zurückschalten auf die dauerhafte Leiste bei breiten Viewports
- einheitliche `aria-controls`, `aria-expanded`, `aria-modal` und Fokuswiederherstellung

Die bestehenden Portal- und IT-Navigationsbäume, Soft-Navigation und Routing-Regeln blieben fachlich unverändert.

Phase 3 entfernt **nur die globale Shell-Doppelung**. Eine werkzeugspezifische zweite Sidebar wie bei Freistellungen bleibt in dieser Phase noch sichtbar und wird bewusst in Phase 4 migriert.

**Verifikation**

- 37 Shell-/Routingtests in der Kernprüfung grün
- IT-Drawer bei 390 Pixel: geöffnet als `dialog`, `aria-modal=true`, kein Überlauf
- Portal-Drawer auf Freistellungsseite bei 390 Pixel: geöffnet und fokussierbar, kein Überlauf
- ab 1200 Pixel: Drawer deaktiviert, dieselbe Leiste wieder dauerhaft sichtbar

**Abnahmekriterium erfüllt**

Portal- und IT-Modus verwenden dieselbe globale Shell-Komponente. Die werkzeuginterne Navigation ist unverändert und damit eindeutig als Phase-4-Arbeit abgegrenzt.

---

### Phase 4 – Pilot mit Freistellungen ✅

**Stand:** 2026-11-30 umgesetzt

Pilotwerkzeuge:

1. `freistellung-planer`
2. `lehrer-freistellung-planer`

**Warum**

- kleine, verständliche Ansichtsmenge
- typische Rollen wie Schüler:in, Lehrkraft, Direktion und Klassenvorstand
- Primäraktionen „Neuer Antrag“ beziehungsweise „Neue Freistellung“
- administrative Ansichten sind bereits klar von Endnutzeransichten getrennt

**Aufgaben**

- zweite Sidebar in Tabs überführen
- Primäraktion in den Werkzeugkopf
- administrative Ansichten in „Weitere“ bündeln
- globale Portal-Leiste unverändert sichtbar lassen
- Desktop, Tablet und Mobile prüfen

**Abnahmekriterium**

- kein horizontaler zweiter Navigationsträger
- alle bisherigen Ansichten bleiben erreichbar
- Rollen- und Berechtigungslogik bleibt unverändert
- Nutzer können die Primäraktion ohne Scrollen erkennen

#### Phase-4-Ergebnis

Umgesetzt in:

- `src/shared/tool-view-navigation.js`
- `src/shared/tool-view-navigation.css`
- `src/tools/freistellung-planer/freistellung-planer-ui.js`
- `src/tools/lehrer-freistellung-planer/lfr-ui.js`
- `tests/tool-view-navigation.test.mjs`

Gemeinsames Muster:

- bestehende `data-fr-view`- und `data-lfr-view`-Attribute bleiben erhalten
- normale Views werden als horizontale View-Leiste im Hauptbereich gerendert
- seltene Auswertungs-, Export- und Systemansichten erscheinen unter „Weitere“
- „Antrag stellen“ erscheint als Primäraktion im Werkzeugkopf
- aktuelle View wird mit `aria-current="page"` markiert
- offene Entscheidungszahlen bleiben als Badge sichtbar
- Konto-, Rollen- und Demo-Kontext wandert aus der zweiten Sidebar in eine kompakte Zeile im Hauptbereich
- `Freistellungen (Schüler)` und `Freistellungen Lehrkräfte` verwenden nur noch die globale Portal-/IT-Leiste

**Verifikation**

- Schüler-, KV-, Direktion- und Lehrkraft-Navigationsmodelle bleiben durch bestehende Tests grün
- neue Architekturtests verhindern die Rückkehr einer `<aside class="fr-nav">` in beiden Pilotdateien
- Browsercheck 1200 Pixel: keine zweite Werkzeug-Sidebar, Primäraktion sichtbar, „Weitere“ für Administration/Export
- Browsercheck 390 Pixel: „Weitere“ per Button und Escape bedienbar, kein horizontaler Überlauf

**Abnahmekriterium erfüllt**

Beide Pilotwerkzeuge behalten dieselben fachlichen Views und Events, benötigen aber keine zweite dauerhafte linke Navigation mehr.

---

### Phase 5 – Weitere Werkzeuge migrieren ✅

**Stand:** 2026-11-30 umgesetzt

Reihenfolge nach Komplexität:

1. Schularbeiten-Planer
2. Schulaktivitäten-Planer
3. Projektwochen
4. sRDP- und Wahlfach-Werkzeuge
5. Einsammler, Elternbrief, Krankmeldung, Kollegium
6. Aufgaben, Technik, Raumplan
7. übrige Schul-Apps

Sonderfälle:

- sehr viele administrative Tabs
- Ansicht nur für eine Rolle
- Setup- und Endnutzeransichten in derselben Seite
- Tabellen-Tools mit horizontal vielen Spalten

Diese Sonderfälle werden nicht in die globale Leiste zurückgeschoben. Stattdessen werden sie im Werkzeugkopf über Tabs, segmentierte Bereiche oder ein „Weitere“-Menü erschlossen.

**Abnahmekriterium**

Keine schulalltagsbezogene Werkzeugseite besitzt mehr eine zweite dauerhafte linke Navigation.

#### Phase-5-Ergebnis

Migrationsgruppen:

1. Planer
   - Schularbeiten-Planer
   - Schulaktivitäten-Planer
   - Projektwochen
   - sRDP-Anmeldung
   - Wahlfach-Zuteilung
2. Eltern und Abläufe
   - Einsammler
   - Elternbrief
   - Krankmeldung
   - Kollegiumsumfragen
3. Schulalltag und Betrieb
   - Kalender und Termine
   - Aufgaben
   - Technik-Meldungen
   - Raumplan
   - Ausgaben
   - Teams-Antrag

Gemeinsame Umsetzung:

- bestehende `data-*-view`-Attribute bleiben unverändert
- `tool-shell-single` macht jede migrierte Werkzeug-Shell einspaltig
- normale Views stehen horizontal im Hauptbereich
- seltene Export-, System-, Setup- oder Verwaltungsansichten liegen unter „Weitere“
- vorhandene Badges, Rollenfilter und Detailzustände bleiben erhalten
- Primäraktionen wie Neu, Import oder Antrag stehen im Werkzeugkopf
- Rollen-, Konto-, Setup- und öffentliche Links stehen kompakt unter den Views
- öffentliche Antwort-/Leseseiten und der externe Intranet-Zielort bleiben bewusst außerhalb dieser Migration

Die vorhandene gemeinsame Komponente aus Phase 4 wurde für alle Shell-Präfixe generalisiert und ist nicht auf Freistellungen beschränkt.

**Verifikation**

- 215 fokussierte Tests über Planer, Elternabläufe, Betrieb und Portal-Navigation erfolgreich
- Architekturtest prüft alle 15 migrierten UI-Dateien auf `tool-shell-single` und `renderToolViewNavigation`
- Browser-Smoke für Schularbeiten, Schulaktivitäten, Einsammler und Aufgaben: genau eine lokale View-Navigation, keine alte Werkzeug-Sidebar, kein horizontaler Überlauf
- mobiler Aufgaben-Smoke bei 390 Pixel: globale Navigation als Drawer, lokale Views im Hauptbereich
- ESLint ohne Fehler; bestehende unbenutzte Warnungen bleiben als Vorbestand sichtbar

**Abnahmekriterium erfüllt**

Die schulalltagsbezogenen Werkzeugseiten aus dem Portal verfügen nicht mehr über eine zweite dauerhafte Werkzeug-Sidebar. IT-Setup-Seiten, öffentliche Formulare und externe Ziele bleiben bewusst außerhalb dieses Musters.

---

### Phase 6 – Mobile und Accessibility verifizieren ✅

**Stand:** 2026-11-30 umgesetzt

**Prüfungen**

- Tastaturbedienung
- sichtbarer Fokus
- Escape und Klick außerhalb des Drawers
- Fokus-Rückgabe beim Schließen
- korrekte Navigation-Landmarks
- aktive Seite nicht nur über Farbe erkennbar
- Tabs nicht abgeschnitten und horizontal erreichbar
- reduzierte Bewegung berücksichtigt
- `forced-colors` beziehungsweise System-Hoher-Kontrast lesbar
- Zoom auf 200 Prozent ohne Verlust einer Funktion

**Abnahmekriterium**

Portal und Pilotwerkzeug sind mit Tastatur allein vollständig bedienbar.

#### Phase-6-Ergebnis

Gemeinsame Härtung in:

- `src/shared/workspace-navigation-shell.css`
- `src/shared/tool-view-navigation.js`
- `src/shared/tool-view-navigation.css`
- `tests/workspace-navigation-shell.test.mjs`
- `tests/tool-view-navigation.test.mjs`

Ergänzt wurden:

- sichtbare `:focus-visible`-Ränder für Drawer, View-Buttons und Primäraktionen
- Fokus-Rückgabe vom geöffneten „Weitere“-Menü auf den Trigger bei Escape
- gruppierte, benannte Overflow-Ansichten
- Forced-Colors-Regeln für aktive Views, Buttons, Badge und Drawer
- Reduced-Motion-kompatibler Drawer
- `dvh`-basierte Drawer-Höhe
- gleiche aktive Zustände über Form und nicht ausschließlich über Farbe

Mobile-Audit bei 390 Pixel:

- Schularbeiten, Schulaktivitäten, Projektwochen, sRDP, Einsammler, Elternbrief, Krankmeldung, Kollegium, Termine, Aufgaben, Technik, Raumplan, Ausgaben und Teams-Antrag rendern mit genau einer lokalen View-Navigation
- keine dieser Seiten erzeugt horizontalen Überlauf
- Wahlfach bleibt im geprüften anonymen Zustand korrekt in seinem Konto-Ladezustand; der gemeinsame Single-Shell- und View-Navigations-Code ist durch Tests und Build abgesichert

Tastaturprüfung:

- Drawer: Enter öffnet, Fokus startet auf Schließen, Escape schließt und setzt den Fokus auf den Menü-Button zurück
- „Weitere“: Fokus kann in das Menü wechseln, Escape schließt und setzt den Fokus auf „Weitere“ zurück
- aktive View bleibt mit `aria-current="page"` und sichtbarer Border erkennbar

Systemmodus-Prüfung:

- `forced-colors: active`: sichtbare Border und Fokus
- `prefers-reduced-motion: reduce`: Drawer-Transition deaktiviert

**Abnahmekriterium erfüllt**

Globale Navigation und lokale View-Navigation sind mobil, per Tastatur und in den Systemmodi vollständig bedienbar.

---

### Phase 7 – Bereinigung und Rollout ✅

**Stand:** 2026-11-30 global ausgerollt

**Aufgaben**

- alte zweispaltige Layout-Selektoren von migrierten Tools ausschließen
- gemeinsame Shell-Dokumentation ergänzen
- Hilfe und First-Run-Tour an die neue Struktur anpassen
- keine Werkzeug-Feature-Flags oder Demo-/Tenant-Abstufung vorsehen
- für **alle Schulen und alle Nutzerrollen** denselben produktiven Code ausrollen

Rollout-Variante:

**Direkter Gesamtrollout:** Das neue Navigationsmodell ist produktiver Standard für alle Schulen und alle Benutzer. Es gibt keinen separaten Legacy-Modus und keinen manuellen Aktivierungsflag pro Schule oder Tool.

#### Phase-7-Ergebnis

Bereinigt:

- `shell-fluent.css`
- `portal-workspace-shell.css`
- `planner-apps-theme.css`

Diese CSS-Dateien erzwingen die alte interne Zweispalten-Shell nur noch für nicht migrierte Legacy-/IT-Seiten. Bei `.tool-shell-single` greifen die ehemaligen `256px`- beziehungsweise `220px`-Gridspalten nicht mehr.

Aktualisiert:

- First-Run-Tour beschreibt Desktop-Leiste und mobilen Menü-Drawer
- Schularbeiten-Dokumentation nennt View-Leiste und Hauptbereich statt interner Sidebar
- dieser Rollout-Plan markiert Phase 7 als global aktiv

Bewusst unverändert:

- IT-only-Setupseiten mit eigener interner Navigation, z. B. das Schüler-Stammdaten-Portal
- öffentliche Antwort-/Leseseiten ohne Portal-Kontext
- Berechtigungen, Lizenz und Sichtbarkeitsmatrix
- persönliche Favoriten und Canvas

**Abnahmekriterium erfüllt**

Für alle Schulen und alle Portalnutzer gilt derselbe produktive Navigationscode: eine globale Leiste beziehungsweise ein Drawer plus lokale Views im Hauptbereich. Ein separater Pilot-, Tenant- oder Feature-Flag-Pfad existiert nicht.

#### 7.1 Produktionskorrektur nach Gesamtrollout

Nach dem Rollout wurde ein Cache-Fall sichtbar: Neue Tool-JavaScript-Dateien wurden geladen, während `tool-view-navigation.css?v=1` noch aus einem älteren Browser-Cache kam. Dadurch konnte die frühere Zwei-Spaltenregel den Hauptinhalt in eine 220–256 Pixel breite erste Grid-Spalte drücken.

Korrektur:

- CSS-URL auf `tool-view-navigation.css?v=2` angehoben
- kritische `.tool-shell-single`-Gridregel sofort inline in den `<head>` gesetzt
- Inline-Regel ist gleich beziehungsweise spezifischer als die früheren `body.app-shell-chrome`-/Portal-Selektoren
- Regressionstest simuliert die Cache-Bedingung und sichert die Einspalten-Breite

Die korrigierte Shell bleibt auch dann einspaltig, wenn ein älteres Stylesheet vor der kritischen Regel geladen wurde.

---

## 8. Testplan

### Unit-Tests

- v1-Konfiguration wird korrekt nach v2 migriert
- ungültige Werkzeug-IDs werden abgewiesen
- ein Werkzeug kann nicht doppelt erscheinen
- Sichtbarkeit, Lizenz, Rollenregel und Schul-Standard werden gemeinsam aufgelöst
- Home-Pins sind unabhängig von Navigationsstruktur
- persönliche Favoriten verändern die Admin-Konfiguration nicht

### Integrations- und Browsertests

Mindestens folgende Szenarien:

1. Lehrkraft sieht nur freigegebene Alltags-Apps
2. Schüler:in sieht nur Schüler-Apps
3. Schul-IT kann von Portal in IT-Modus wechseln und zurück
4. aktives Werkzeug bleibt in der richtigen Kategorie markiert
5. Werkzeugansichten wechseln ohne Seitenwechsel, wenn die View-Logik das vorsieht
6. die zweite Seitenleiste erscheint auf Pilotwerkzeugen nicht mehr
7. dieselbe Struktur ist auf Desktop als Sidebar und mobil als Drawer sichtbar
8. eine deaktivierte Lizenz führt nie zu einem sichtbaren oder navigierbaren Eintrag

### Visuelle Kontrollen

- Portal-Dashboard
- zwei unterschiedliche Werkzeugkategorien
- mindestens ein Planer mit vielen Ansichten
- ein administratives Werkzeug
- heller und dunkler Modus
- 1440 px, 1024 px, 768 px und 390 px Breite

---

## 9. Messbare Erfolgskriterien

Die Umstellung gilt als erfolgreich, wenn:

- auf Endnutzer-Werkzeugseiten maximal eine dauerhafte linke Navigation vorhanden ist
- ein neuer Nutzer den primären nächsten Schritt in unter 5 Sekunden erkennt
- „Zurück“, „Übersicht“, „Dashboard“ nicht mehrfach dieselbe globale Aufgabe erfüllen
- eine neue Portal-App nur an einer Katalogstelle und nicht in mehreren Shells ergänzt werden muss
- die Schul-IT die Portal-Navigation ohne Code ändern kann
- mobile Navigation keine Ansichten oder Aktionen verdeckt
- Rollenwechsel und Berechtigungen sich funktional nicht verändern
- alle bestehenden Deep-Links und Bookmarks weiter funktionieren

---

## 10. Nicht empfohlene Varianten

### Alle Ansichten in die linke Leiste verschieben

Dann ist zwar formal nur eine Spalte vorhanden, aber die Leiste wird überlang und vermischt weiterhin globale Navigation mit lokalen Unterzuständen.

### Jede App als eigenes Mini-Dashboard umbauen

Das vergrößert den Pflegeaufwand und führt wieder zu unterschiedlichen Bedienmodellen.

### Zweite Leiste nur auf großen Bildschirmen behalten

Das führt zu zwei verschiedenen mentalen Modellen und macht Tests, Schulungen und Dokumentation komplizierter.

### Admin-Konfiguration und Berechtigungssteuerung vermischen

Ein versteckter Menüpunkt darf niemals als Sicherheitsgrenze gelten.

### Komplett-SPA-Rewrite

Für das eigentliche Ziel nicht erforderlich. Die vorhandenen Module liefern bereits Sichtbarkeit, Routen, Rollen und View-States. Der Umbau sollte deshalb inkrementell erfolgen.

---

## 11. Empfohlene nächste Entscheidung

Vor der Umsetzung sollte nur eine Grundsatzentscheidung bestätigt werden:

> **Eine linke globale Navigation; Werkzeug-Ansichten und Aktionen liegen künftig im Hauptbereich.**

Danach kann Phase 1 mit Datenmodell und Testfällen beginnen, ohne das bestehende Portal optisch vollständig umzubauen. Phase 4 liefert mit den Freistellungen anschließend einen kleinen, gut prüfbaren Beweis für das neue Muster.

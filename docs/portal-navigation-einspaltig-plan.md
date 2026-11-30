# Portal-Navigation: Analyse und Umsetzungsplan

**Stand:** 2026-11-30  
**Status:** Entscheidungsvorlage – noch nicht umgesetzt  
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

### Phase 0 – Vertrag festziehen

**Aufgaben**

- Portal-Modus und IT-Modus als zwei Datenquellen einer gemeinsamen Shell bestätigen
- globale Navigation, Werkzeugansichten und Aktionen im Team verbindlich definieren
- bestehende Werkzeuge nach Navigationsmuster inventarisieren:
  - wenige Tabs
  - viele Tabs
  - Rollenwechsel
  - administrative Sonderansichten
  - eigene Einstellungs- oder Systembereiche
- Ziel-Reihenfolge der Portal-Kategorien fachlich bestätigen

**Ergebnis**

- eine dokumentierte Navigationsspezifikation
- priorisierte Tool-Liste
- keine visuellen Änderungen

**Abnahmekriterium**

Für jedes Pilotwerkzeug ist geklärt, welche Einträge global, Ansicht oder Aktion sind.

---

### Phase 1 – Datenmodell und Auflösung vereinheitlichen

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

---

### Phase 2 – Admin kann die eine Spalte gestalten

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

---

### Phase 3 – Gemeinsame eine Leiste

**Aufgaben**

- gemeinsame Komponenten für Marke, Kategorie, Werkzeug, aktueller Zustand und Collapse herstellen
- Desktop- und Mobile-Markup aus einem Navigationsbaum rendern
- Portal und IT optisch angleichen, Inhalte und Datensätze aber getrennt halten
- `aria-current="page"`, `aria-expanded` und Fokuszustände vollständig setzen
- Context-/Breadcrumb-Leiste oberhalb des Inhalts klein und eindeutig halten

**Abnahmekriterium**

Eine Werkzeugseite enthält nur noch **eine globale Navigation**. IT- und Portal-Modus verwenden dieselbe Shell-Struktur.

---

### Phase 4 – Pilot mit Freistellungen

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

---

### Phase 5 – Weitere Werkzeuge migrieren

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

---

### Phase 6 – Mobile und Accessibility verifizieren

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

---

### Phase 7 – Bereinigung und Rollout

**Aufgaben**

- alte Werkzeug-Sidebar-CSS nach Abschluss aus den migrierten Tools entfernen
- gemeinsame Shell-Dokumentation ergänzen
- Bildschirmaufnahmen und Hilfe aktualisieren
- First-Run-Tour an die neue Struktur anpassen
- Feature-Flag pro Werkzeug vorsehen, bis die Migration freigegeben ist

Rollout-Variante:

1. Pilot nur für Demo/Vorschau
2. ausgewählte Schule
3. alle Schulen
4. Legacy-Sidebar entfernen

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

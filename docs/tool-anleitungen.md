# Klick-Anleitungen für zentrale Schul-Tools

**Stand:** 2026-11-30  
**Zielgruppe:** Schul-IT, Direktion, Lehrkräfte, Klassenvorstände, Schüler/innen und Eltern

Diese Anleitungen decken die produktiven Hauptabläufe ab. Demo-Ansichten sind nur für Einweisung und Tests gedacht und dürfen nicht in SharePoint oder Bookings als echte Daten übernommen werden.

## Gemeinsame Statusanzeige

| Anzeige | Bedeutung | Nächster Schritt |
|---|---|---|
| Verbunden | Live-Datenquelle ist erreichbar | Hauptaktion durchführen |
| Demo lokal | Nur Browser-/Demodaten | Vor Produktion an Systemadministration/IT-Setup verbinden |
| Eingeschränkt | Zugang, Lizenz oder Verbindung teilweise begrenzt | Meldung lesen und mit IT prüfen |
| Fehler | Datenquelle konnte nicht geladen werden | URL, Rechte und Listen-/Dienstkonfiguration prüfen |
| Lokaler Stand | Vorhandene Daten bleiben sichtbar | Nicht als Live-Nachweis verwenden |

Demo-/Live-Trennung gilt für alle Anleitungen: Beim Einrichten nie ungeprüfte Testdaten in SharePoint, Power Automate oder Microsoft Bookings übernehmen.

## 1. Freistellungen für Schüler/innen

### 1.1 IT-Einrichtung

1. Im Dashboard auf **Hilfe** öffnen und dort **Playbook Freistellungen** wählen.
2. Unter **Ablauf verstehen** den Weg Schüler/in → KV → Direktion bestätigen.
3. **Power Platform Basis** öffnen und Environment, Technik-Konto und Postfach prüfen.
4. **Freistellungen-Setup** starten:
   - Vorbereitung und E-Mails
   - SharePoint-Site und Liste
   - Felder und Kategorien
   - Genehmiger/KV-Zugänge
   - Flow importieren
5. Im Setup **Liste anlegen / prüfen** ausführen.
6. Im Setup **Berechtigungen prüfen** ausführen.
7. Einen eigenen Testantrag über das Schülerkonto starten.
8. Den Status in KV- und Direktionsansicht sowie in SharePoint prüfen.

### 1.2 Schüler/in stellt einen Antrag

1. Im Portal mit dem Schülerkonto anmelden.
2. Die Kachel **Freistellungen** öffnen.
3. **Antrag stellen** wählen.
4. Klasse, Beginn, Ende, Kategorie und Begründung ausfüllen.
5. Vor dem Absenden die Zusammenfassung und den vorgeschlagenen Genehmigungsweg prüfen.
6. **Antrag senden** wählen.
7. Unter **Meine Anträge** den Status lesen:
   - Ausstehend
   - Genehmigt
   - Abgelehnt

Erfolgskriterien:

- Der Antrag wird in SharePoint gespeichert.
- Die Schüler/in sieht nur eigene Anträge.
- Der KV erhält die Freigabe für einen eintägigen Antrag.
- Mehrtägige Anträge werden KV und Direktion zugeordnet.

### 1.3 Klassenvorstand / Direktion

1. Mit dem entsprechenden Konto das Tool öffnen.
2. Unter **Entscheidungen** offene Anträge prüfen.
3. Detail öffnen; Klasse, Datum, Kategorie und Begründung kontrollieren.
4. Genehmigen oder Ablehnen und einen Kommentar ergänzen.
5. In der Liste den geänderten Status kontrollieren.

Bei „Kein Zugriff“:

1. Im Tool **Zugriff Schritt für Schritt prüfen** öffnen.
2. Meldung, Konto und fehlenden Schritt an die IT weitergeben.
3. Die IT prüft Liste, Gruppe/Person und SharePoint-Rechte – nicht nur die sichtbare App-Rolle.

## 2. Freistellungen für Lehrkräfte

### 2.1 IT-Einrichtung

1. **Lehrer-Freistellungen Setup** öffnen.
2. SharePoint-Site und Listentitel prüfen.
3. Liste **Lehrer-Freistellungen** anlegen oder vorhandene Liste ergänzen.
4. Direktion-Genehmiger-E-Mail und eventuell Genehmigergruppe eintragen.
5. Lehrkraft-/Direktionszugriff für die Liste prüfen.
6. Power-Automate-Vorlage importieren.
7. Flow-Trigger auf Liste und Site prüfen.
8. Einen Testantrag mit einer realen Lehrkraft erstellen.
9. Direktionsentscheidung in Teams/Approvals durchführen.
10. SharePoint-Status und Planeransicht danach vergleichen.
11. Optional Kalenderziel und iCal-Ausgabe testen.

### 2.2 Lehrkraft stellt einen Antrag

1. Im Portal **Freistellungen Lehrkräfte** öffnen.
2. **Antrag stellen** wählen.
3. Titel, Beginn, Ende, Kategorie und Beschreibung eingeben.
4. Die Konto-/Stammdatenkennung ist gesperrt; Antragsteller/in darf nicht manuell verändert werden.
5. Antrag senden und unter **Meine Anträge** verfolgen.

### 2.3 Direktion entscheidet

1. **Entscheidungen** öffnen.
2. Ausstehenden Antrag öffnen.
3. Genehmigen oder Ablehnen.
4. Bei Ablehnung einen kurzen Hinweis ergänzen.
5. Status in der Liste und im SharePoint-Element prüfen.

Fehler:

- „Kein SharePoint-Zugriff“: Liste, Site und Genehmiger-/Lehrkraftrechte prüfen.
- „Konto wird gelesen“: Anmeldung und Stammdatenabgleich abwarten.
- „Demo lokal“: Keine Live-Entscheidung oder Live-Datenannahme durchführen.

## 3. sRDP-/Matura-Anmeldung

### 3.1 IT-Einrichtung

1. **Playbook SRDP-Anmeldung** öffnen.
2. **SRDP-Listen** öffnen und Schulprofil auswählen.
3. Website, Terminjahr und Abschlussklassen prüfen.
4. Listen anlegen oder fehlende Spalten ergänzen.
5. Vollzugriff, Lesende und Kandidat:innen-Gruppen getrennt setzen.
6. Wahlfach-, Seminar- und Lehrerchoices prüfen.
7. Optional Abschlussarbeiten aus dem ABA-Portal importieren.
8. Frist unter Systemadministration setzen.
9. Testanmeldung als Schüler/in durchführen.
10. In der Gesamtansicht die Variante und Prüfplanfelder kontrollieren.

### 3.2 Schüler/in meldet an

1. sRDP-Anmeldung im Portal öffnen.
2. Profil und Variante prüfen.
3. Klasse, Name und Abschlussarbeit kontrollieren.
4. Schriftliche und mündliche Prüfungsgebiete ergänzen.
5. Bei Seminarwahl die Seminarbezeichnung eingeben.
6. Lehrkräfte dort wählen, wo das Profil es verlangt.
7. Zusammenfassung lesen und bestätigen.
8. Nach dem Absenden in **Meine Anmeldung** den gespeicherten Prüfplan sehen.

Bei „bereits angemeldet“:

- Keine zweite Anmeldung absenden.
- Bestehende Anmeldung nur von berechtigter Verwaltung bearbeiten/nacharbeiten.

### 3.3 Lehrkraft / Verwaltung

1. Rolle in der App bestätigen.
2. Lehrkraft sieht „Meine Prüfungen“ oder Klasse.
3. Verwaltung sieht Gesamtübersicht und Auswertung.
4. Nacharbeit nur dort markieren, wo die Rolle dafür berechtigt ist.

## 4. Elternsprechtag

### 4.1 Bestehende Bookings-Seite einlesen

1. **Elternsprechtag (Bookings)** öffnen.
2. Unter **Datenquelle** den Modus **Bestehende Umgebung nutzen** wählen.
3. Optional in die Umgebungssuche einen Namen eingeben.
4. Über **Suchen** Treffer laden oder die Business-ID/Bookings-Mail eintragen.
5. **Prüfen** wählen.
6. Unter **Dienst wählen** **Bestehenden Dienst übernehmen** wählen.
7. Den passenden bestehenden Dienst auswählen.
8. Prüfen, ob Datum, Von, Bis und Slotlänge korrekt eingelesen wurden.
9. Unter **Berechtigungen** Lehrkräfte auswählen.
10. **Grundanlage starten** wählen.
11. Erst danach **Buchungen übernehmen** nutzen.
12. Den Link unten kopieren oder öffnen.

Die bestehende Umgebung und der bestehende Dienst werden nicht gelöscht. Der Dienst wird nur mit den ausgewählten Lehrkräften und dem gewählten Zeitfenster synchronisiert.

### 4.2 Neue Bookings-Seite anlegen

1. Den Modus **Neue Umgebung anlegen** wählen.
2. Namen, Sprechtag, Buchungsfreischaltung und Zeitfenster eingeben.
3. Dienstname setzen.
4. Lehrkräfte auswählen.
5. Grundanlage starten.
6. Veröffentlichung prüfen.
7. Öffentlichen Link kopieren.

### 4.3 Lehrkraft sieht Termine

1. **Elternsprechtag** in der Lehrkraftansicht öffnen.
2. Datum wählen oder den vorgeschlagenen aktuellen Tag prüfen.
3. Gebuchte und freie Slots lesen.
4. Bei Bedarf **Termin fehlt?** öffnen und andere Kalendertermine einschalten.
5. **Erneut laden** bei Änderungen in Bookings verwenden.

„Übernommen“ bedeutet: Der SharePoint-Spiegel wurde aktualisiert. „Eigenes Kalenderdatum“ bedeutet: Kein Spiegel gefunden, aber Outlook-Kalender wird gelesen.

### 4.4 Buchungen in den Spiegel übernehmen

1. Business-ID, Datum und Dienstname prüfen.
2. Die Schul-Website muss in den Stammdaten hinterlegt sein.
3. **Buchungen übernehmen** wählen.
4. Im Protokoll „Geschrieben“ und „Ersetzt“ prüfen.
5. Eine Zeile mit der eigenen Lehrkraft-E-Mail im Planer öffnen.

Keine privaten Elterndaten in Screenshots oder Testprotokollen zeigen.

## 5. Empfehlungen für Fehlersuche

### Schritt 1: Status lesen

- Demo lokal: Live-Verbindung fehlt.
- Kein Zugriff: Konto-/Listen-/Gruppenrechte prüfen.
- Nicht verbunden: Site-/Business-/ID fehlt.
- Fehler: konkrete Meldung kopieren und in der passenden Setup-Seite lösen.

### Schritt 2: Rechte getrennt prüfen

- Portal-Persona ist nicht die App-Rolle.
- Schul-IT darf Setup und Rollenmatrix verwalten.
- Direktion/KV/Lehrkraft/Schüler/in sind App-Rollen.
- SharePoint-/Graph-Rechte ersetzen keine UI-Rollen und umgekehrt.

### Schritt 3: Live-/Demo-Trennung prüfen

- Demo-Elemente haben Demo-Tags oder lokale IDs.
- Demo-Daten werden nicht gepusht.
- Nach erfolgreicher Live-Verbindung muss „Verbunden“ sichtbar sein.

## 6. Screenshot-Reihenfolge für spätere Bildhilfe

Für jede Tool-Anleitung sollten genau diese Bilder angelegt werden:

| Tool | Mindest-Bilder |
|---|---|
| Freistellung Schüler | Dashboard, Antrag, Zusammenfassung, Meine Anträge, KV/Direktion |
| Freistellung Lehrkraft | Setup, Antrag, Entscheidung, Kalender, Systemadministration |
| sRDP | Listen/Profil, Frist, Schülerformular, Zusammenfassung, Verwaltung |
| Elternsprechtag | Umgebung suchen, bestehende Umgebung prüfen, Dienst wählen, Grundanlage, Spiegel übernehmen, Lehrkraftansicht |

Bildnamen:

- `01-dashboard.png`
- `02-datenquelle.png`
- `03-hauptaktion.png`
- `04-zusammenfassung.png`
- `05-ergebnis.png`
- `06-fehlerfall.png`

Screenshots dürfen keine echten Personen-, Eltern-, E-Mail- oder Schülerdaten enthalten.

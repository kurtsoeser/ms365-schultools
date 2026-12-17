# Berechtigungen in Demo und App

Stand: 2026-12-17. Diese Notiz ist die verbindliche Grundlage für die öffentliche Demo und soll in der echten App gleich geregelt sein.

## Grundregeln

1. Jede Rolle sieht nur Daten, die sie für ihre Aufgabe braucht.
2. Schüler:innen sehen niemals Freistellungen von Lehrkräften, Daten anderer Schüler:innen, Vertretungen, Entscheidungslisten oder Krankmeldungen anderer.
3. Direktion entscheidet Freistellungen und sieht Gesamtüberblicke, aber keine unnötigen Gesundheitsdetails. Krankmeldungen erscheinen für die Direktion nur als Anzahl.
4. Verwaltung bearbeitet administrative Eingänge und Listen, genehmigt aber keine Freistellungen und trifft keine pädagogischen Entscheidungen.
5. Lehrkraft/Klassenvorstand sieht die eigene Klasse und eigene Anträge. Fremde Klassen nur bei ausdrücklich schulweiten Angeboten („alle Klassen“).
6. Direkte Links ändern nichts an Berechtigungen: Ein fremdes Detail zeigt eine Kein-Zugriff-Ansicht ohne Daten.
7. Startseite, Kennzahlen, Kalender, Suche/Filter, Listen und Details nutzen dieselbe zentrale Sichtbarkeitslogik (`visibleDemoItems` in `src/demo/demo-data.js`).

## Matrix

| Modul | Direktion | Lehrkraft / Klassenvorstand | Schüler:in | Verwaltung |
|---|---|---|---|---|
| Freistellungen | alle sehen, entscheiden | eigene + Schüler:innen der eigenen Klasse; eigene Klasse 1 Tag entscheiden, mehrtägig vorprüfen | nur eigene sehen und stellen; keine Vertretung, kein Entscheiden | keine Details, kein Genehmigen |
| Krankmeldungen | nur Anzahl, keine Details | eigene Klasse sehen | nur eigene sehen und erfassen | alle administrativ sehen, als gesehen markieren, erfassen |
| Matura-Anmeldung | alle sehen, prüfen | eigene Klasse sehen und prüfen | nur eigene sehen und einreichen | alle administrativ sehen, nicht prüfen/entscheiden |
| Elternbrief | alle inkl. Lesestatus, erstellen | eigene Klasse inkl. Lesestatus, erstellen | eigene Klasse ohne Lesestatus anderer; gelesen bestätigen | alle inkl. Lesestatus, erstellen |
| Einsammler | alle inkl. Rücklauf, erstellen | eigene Klasse inkl. Rücklauf, erstellen | eigene Klasse ohne Rücklauf anderer; eigene Rückmeldung abgeben | alle inkl. Rücklauf, erstellen |
| Elternsprechtag | alle Termine und Buchungen | eigene Termine/Klasse | eigene Klasse; fremde Buchungen anonym als „vergeben“ | alle Termine und Buchungen |
| Schulaktivitäten | alle, erstellen | eigene Klasse + alle Klassen, erstellen | eigene Klasse + alle Klassen sehen | alle, erstellen |
| Projekttage | alle, erstellen | eigene Klasse + alle Klassen, erstellen | eigene Klasse + alle Klassen, anmelden | alle, erstellen |
| Schularbeiten | alle | eigene Klasse + alle Klassen, eintragen | eigene Klasse + alle Klassen sehen | alle, eintragen |
| Aufgaben & Termine | nur eigene Aufgaben; Termine nach Zielgruppe | nur eigene Aufgaben; Termine nach Zielgruppe | nur eigene Aufgaben und eigene Klassentermine | nur eigene Aufgaben; Termine nach Zielgruppe |
| Kursteams | alle | eigene Klasse + Kollegium | nur eigene Klasse, kein Kollegium | alle |
| Schulwahl | Kandidat:innen und Ergebnis | Kandidat:innen und Ergebnis | Kandidat:innen und abstimmen, kein Live-Ergebnis | Kandidat:innen und Ergebnis |
| IT-Vorschau | Mockups lesend | Mockups lesend | Mockups lesend, keine echten Tenant-Daten | Mockups lesend |

## Formulare

- Neue Anträge und Einreichungen sind eigene Seiten/Routen (`#/neu/<modul>`), kein Popup und kein Blur über der Liste.
- Formulare zeigen die Felder der echten App in Demo-Form: Klassen-Mehrfachauswahl, Zielgruppe, Beschreibung, Zeitraum, Frist, Plätze, Ort, Verantwortlich, Sichtbarkeit, Benachrichtigung, Zusammenfassung und Validierung.
- Nach dem Einreichen erscheint der Eintrag in der Liste; das Detail zeigt Status, Prozesskette und nächste Aktion.

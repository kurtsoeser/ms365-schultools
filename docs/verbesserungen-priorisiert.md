# Priorisierte Verbesserungen nach Sichtprüfung (17.12.2026)

Nutzen/Aufwand/Risiko: H = hoch, M = mittel, N = niedrig.
Kleine Punkte sind bereits umgesetzt (siehe Commit „Sichtprüfung“).

## P1 – als Nächstes

| Idee | Bereich | Nutzen | Aufwand | Risiko |
|---|---|---|---|---|
| Detailansichten mit Prozesskette in Live-App (eingereicht → KV geprüft → Direktion entscheidet → Vertretung informiert), wie in der Demo | Detail/Prozess | H | M | N |
| Tenantseitige Rechte je Tool prüfen: Fremd-Link muss in SharePoint/Graph ins Leere laufen, UI-Filter ist keine Sicherheit | Rechte | H | M | M |
| Generische IT-Einstellungs-UI: pro Tool Gruppe → sehen/erstellen/entscheiden/bearbeiten, mit Vorschau „So sieht es die Rolle“ und Trockenlauf | IT-Einstellungen | H | H | M |
| Matura-, Elternsprechtag- und Projekttage-Fristen in „Heute wichtig“/Kalender aggregieren (Quelle fehlt noch) | Heute/Kalender | H | M | N |
| Benachrichtigungen bündeln: eine ruhige Tageszusammenfassung statt Einzelmails, nur für eigene Aufgaben, abschaltbar | Benachrichtigungen | H | M | M |

## P2 – danach

| Idee | Bereich | Nutzen | Aufwand | Risiko |
|---|---|---|---|---|
| Globale Suche über eigene Einträge (nur Sichtbares, fail-closed), mit Rolle/Klasse als Filter | Suche | M | M | M |
| Formulare aller Tools als eigene Seiten mit Schritten, Klassen-Mehrfachauswahl, Zusammenfassung vor Absenden (Demo als Vorlage) | Formulare | H | H | N |
| Kalender: Wochenansicht mobil, „nur meine Klasse“, Export/Abo des eigenen Kalenders | Kalender | M | M | N |
| Leerzustände überall mit nächstem Schritt und Beispiel („Noch keine Aktivität – erste anlegen“) | Leerzustände | M | N | N |
| Mehrfachrollen-Umschalter „Ansicht als KV/Direktion“ für Personen mit beiden Rollen, klar gekennzeichnet | Rechte/UX | M | M | M |
| „Warum sehe ich das?“ pro Eintrag: Quelle des Rechts anzeigen (Gruppe/Einstellung), hilft IT bei Rückfragen | Rechte/IT | M | M | N |

## P3 – später / prüfen

| Idee | Bereich | Nutzen | Aufwand | Risiko |
|---|---|---|---|---|
| Offline-Lesemodus für Start/Kalender (letzter Stand mit Zeitstempel) | Mobile UX | M | H | M |
| Push-Benachrichtigungen (Web Push) nur für Entscheidungen/Fristen, Opt-in | Benachrichtigungen | M | H | H |
| Barrierefreiheit-Audit mit Screenreader und 200 % Zoom | Mobile UX | M | M | N |
| Nutzungsmessung ohne Personendaten: welche Tools je Rolle wirklich geöffnet werden | Produkt | M | M | M |

## Bereits in der Sichtprüfung umgesetzt

- Bottom-Navigation: lange Labels (Krankmeldung, Aktivitäten, Entscheiden)
  sprengen schmale Geräte (320 px) nicht mehr, Fokus-Ring, Titel-Attribut.
- Startseite mobil: Aktions-Buttons mind. 44 px, „Heute wichtig“-Titel
  umbrechen statt abzuschneiden, Zeilen mind. 52 px.
- Leerzustand „Heute wichtig“ mit nächstem Schritt (Kalender ansehen).
- Demo-Header: Rollenwechsel, Profil-Umschalter, Reset und Hinweis
  wieder mind. 44 px Touch-Ziel, Header bleibt kompakt.

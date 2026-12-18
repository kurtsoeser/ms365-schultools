# Öffentliche Demo unter demo.ms365.schule

## Lokal starten

```bash
npm install
npm run dev
```

Danach im Browser öffnen:

```text
http://localhost:5174/demo.html
http://localhost:5174/demo.html?persona=lehrkraft
http://localhost:5174/demo.html?persona=schueler
http://localhost:5174/demo.html?profil=bhs&persona=lehrkraft
http://localhost:5174/demo.html?profil=ahs&persona=schueler
http://localhost:5174/demo.html?profil=ahs&persona=verwaltung
http://localhost:5174/demo.html?profil=bhs&persona=lehrkraft#/matura
http://localhost:5174/demo.html?profil=ahs&persona=direktion#/freistellungen
```

Die Demo braucht keine Microsoft-Anmeldung, keinen Tenant und keine Secrets. Alle Daten sind synthetisch, werden relativ zum Besuchstag erzeugt und nur in `sessionStorage` gehalten. „Demo zurücksetzen“ stellt den Ausgangszustand wieder her.

## Was die Demo zeigt

- Fiktive **MS365 Demo Schule** mit Schulprofil-Umschalter: **BHS/HAK** (`?profil=bhs`, Klassen wie 1AHK, 2BHK, 3AHK, 4AHK, 5AHK, 5BHK; Matura in den 5. Klassen) und **AHS/Gymnasium** (`?profil=ahs`, Klassen 1A bis 8D; Matura in den 8. Klassen). Profil und Persona sind kombinierbar und per URL teilbar.
- Alle Namen, Klassen und E-Mail-Adressen sind erfunden. E-Mails nutzen nur die nicht zustellbare Domain `@ms365-demo-schule.example` und werden nur als Demo-Kontaktdaten gezeigt.
- Vier Rollen: Direktion, Lehrkraft/Klassenvorstand, Schüler:in, Verwaltung. Ohne Rollenparameter startet die Demo mit einer Rollenwahl; danach ist immer nur die aktive Rolle und eine Ansicht sichtbar.
- Mobile App-Shell mit sticky Header, Schulprofil- und Rollen-Switcher, Bottom-Navigation (Start plus vier Hauptbereiche), Schnellzugriff und einzelnen Modulansichten per Hash-Route, zum Beispiel `#/matura` oder `#/freistellungen`. Browser-Zurück funktioniert, Persona und Profil bleiben in der URL.
- Detailansichten: Einträge in Freistellungen, Elternsprechtag, Schulaktivitäten, Projekttagen, Matura, Schulwahl, Elternbrief, Einsammler, Krankmeldungen, Schularbeiten, Aufgaben/Terminen und Kursteams öffnen per `#/detail/<modul>/<id>` eine Detailansicht mit Status, Datum, Verantwortlichen, Fortschritt und nächster Aktion.
- Kalender: Monatsansicht unter `#/kalender` bzw. `#/kalender/JJJJ-MM-TT` mit Terminen, Fristen, Schularbeiten, Freistellungen, Krankmeldungen und Aufgaben; Tag antippen zeigt Einträge, Eintrag öffnet das Detail.
- Module: Freistellungen, Krankmeldungen, Matura-Anmeldung, Schulwahl, Elternbrief mit Lesebestätigung, Einsammler/Einwilligungen, Elternsprechtag, Schulaktivitäten, Projekttage, Schularbeiten-Planer mit Überschneidungs-Hinweis, Aufgaben und Termine, Kursteams nur lesend. Top-5-Aktionen bleiben lokal im Browser.
- IT-Vorschau ist ein eigener Bereich mit Themenliste; jedes Mockup öffnet einzeln statt als Kartenwand.
- **IT-Einstieg:** „Für IT-Verantwortliche: Microsoft 365 an Ihrer Schule einfach verwalten“ mit einfacher Sprache, kein PowerShell-Wissen nötig, erst Vorschau/Trockenlauf, Daten bleiben im Tenant, geführter IT-Pfad in 5 Schritten und Sicherheitsregel „Keine Änderung ohne Vorschau“.
- **IT-Vorschau / Mockup – Live-Demo anfragen:** Jedes Mockup erklärt Problem → Werkzeug → Ergebnis für IT und Fachbegriffe wie Tenant, Gruppe, Trockenlauf und Berechtigung. Gruppenverwaltung, Userverwaltung, ARGE/Fachgruppen, Klassenchats, Schuljahresstart, Datenhygiene, Sync-/Abgleich-Monitor WebUntis/Sokrates/Excel, Namenskonventionen mit Dry-Run, Lifecycle Schuljahr, Berechtigungsmatrix, Datenlandkarte/Datenschutz, Lizenz-/Speicher-Ordnungsblick, Audit-/Abnahme-Checkliste, Support/Übergabe und Organigramm/Klassenvorstände. Alles nur lesend mit Demo-Daten, Aktionen deaktiviert.
- Ehrliche Hinweise: E-Mails, Teams-Nachrichten, Power Automate und Approvals werden in der Demo nicht wirklich ausgeführt.

## Build und Deployment

```bash
npm test
npm run lint
npm run build
```

`demo.html` wird durch die vorhandene Vite-MPA-Konfiguration automatisch als Root-HTML gebaut. Für `demo.ms365.schule` muss Kurt nach Freigabe:

1. Branch pushen und Pull Request erstellen beziehungsweise mergen.
2. Build-Artefakt `dist/` auf das Hosting der Subdomain deployen. Startseite der Subdomain auf `demo.html` zeigen lassen oder `/` serverseitig auf `/demo.html` umleiten; Canonical ist `https://demo.ms365.schule/demo.html`. Unbekannte Pfade sollen eine echte 404 liefern, keine SPA-Fallback-Seite, damit keine produktiven Seiten versehentlich unter der Demo-Domain erscheinen.
3. DNS für `demo.ms365.schule` beim Provider setzen und HTTPS aktivieren.
4. Nach Deployment prüfen: keine Microsoft-Anmeldung, Persona- und Profilwechsel, Reset beider Profile, mobile Ansicht, Tastaturfokus, keine echten Daten, CSP-Meta im Build, CTA-Links zu Angebot/Ablauf/Termin.

Nicht ohne Freigabe deployen. Die produktive App bleibt unverändert; die Demo ist eine getrennte Seite mit lokaler Datenfabrik in `src/demo/`.

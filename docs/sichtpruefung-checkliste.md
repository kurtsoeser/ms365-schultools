# Sichtprüfung in 5 Minuten (Kurt, am Handy)

Stand: 17.12.2026. Die technische Prüfung ist erledigt; hier prüfst du nur
noch, ob es sich am echten Handy gut anfühlt. Kein Deployment, nichts live.

## Demo antippen (ohne Anmeldung)

Vorschau: https://ms365-demo-preview-l4t2oym6g-kurtsoesers-projects.vercel.app/

1. **Schülerin** wählen: Start zeigt nur Eigenes? Kein „Entscheiden",
   keine fremden Namen? Unten: Start / Projekte / Matura / Kalender / Mehr.
2. **Fremd-Link als Schülerin** öffnen (muss „Kein Zugriff" zeigen, keine Daten):
   `demo.html?profil=bhs&persona=schueler#/detail/freistellungen/fr-1`
   an die Vorschau-Adresse anhängen.
3. **Lehrkraft/Klassenvorstand**: „Meine Klasse" und Anträge der eigenen
   Klasse sichtbar, Entscheidung nur dort?
4. **Direktion**: Start mit offenen Entscheidungen, Kalender antippen,
   Tag wählen, Eintrag öffnen. Fühlt sich die Reihenfolge richtig an?
5. **Verwaltung**: Eingang und Listen, aber keine Freistellungs-Genehmigung?
6. **Formular**: als Lehrkraft neue Aktivität anlegen
   (`demo.html?profil=bhs&persona=lehrkraft#/neu/aktivitaeten`):
   Klassenwahl, Felder und Absenden ohne Zoomen bedienbar?
7. **Header**: Rollenwechsel „Ich bin" und BHS/AHS-Umschalter treffen sich
   gut mit dem Daumen? Nichts abgeschnitten oder überlagert?

## Live-App (Heute wichtig / Kalender / Rollen)

Noch nicht deployed – lokal prüfbar:

```bash
cd ~/workspace/goals/10-000-umsatz-mit-kurtrocks-angeboten-2027/hidden_files/ms365-schultools-demo
npm run dev
# http://localhost:5174/demo.html  (Demo)
# http://localhost:5174/index.html (Live-Start, Anmeldung mit MS365-ID)
```

Mit deiner MS365-ID anmelden und prüfen: „Heute wichtig" zeigt nur deine
Aufgaben, Bottom-Navigation passt zu deiner Rolle (als KV mit
„Entscheiden", ohne KV ohne), Kalender zeigt nur deine Termine/Fristen.

## Rückmeldung an Sylvi

Pro Punkt reicht: „ok" oder ein Screenshot mit einem Satz, was stört.
Danach: Detailansichten mit Prozesskette – oder, mit deiner Freigabe,
Push/PR und Demo auf demo.ms365.schule.

# Screenshots für Bildungsportal / EdTech (MS365-Schul-Tools)

**Zweck:** Aussagekräftige App-Bilder für Partnerprofil, Anhang E / Nachreichung und Gespräche mit dem BMB.  
**Stand:** 2026-12-06 (Kopien aus `landing/assets/screens/`, Demo-Daten)  
**Hinweis:** Alle gezeigten Fachdaten liegen im Betrieb **im Microsoft-365-Tenant der Schule**, nicht beim Betreiber.

Verwandt: [`edtech-bmb-nachfass.md`](../edtech-bmb-nachfass.md)

---

## Empfohlene Reihenfolge (an BMB / BIP)

| Datei | Motiv | Kurztext für Bildunterschrift |
|-------|--------|-------------------------------|
| `01-freistellung.png` | Freistellungen Schüler:innen – Antragsliste | Fachwerkzeug **Freistellungen**: Übersicht und Genehmigung im Schulportal; Listen im Schul-Tenant. |
| `02-freistellung-antrag.png` | Freistellungs-Antrag | Einzelantrag Freistellung – typischer schulischer Ablauf, keine zentrale Partner-Datenbank. |
| `03-schulaktivitaeten.png` | Schulaktivitäten / Veranstaltungen | **Schulveranstaltungen & Schulaktivitäten**: Planung und Status (u. a. Exkursionen); Daten in SharePoint/Listen der Schule. |
| `04-organigramm.png` | Schul-Organigramm / Stammdaten | Schulstruktur und Stammdaten-Landkarte als Grundlage; Bindung an M365-Gruppen der Schule. |
| `05-gruppen.png` | MS365-Gruppenverwaltung | Pflege von Gruppen/Teams **direkt im Live-Tenant** der Schule (`Tenant einlesen`). |
| `06-dashboard.png` | Portal / Dashboard | Einstieg in die Werkzeuglandschaft (Lehrkraft/IT) – SSO-Zielbild: Einstieg aus Bildungsportal in diese App. |

Mindestpaket fürs erste Nachreichen: **01, 03, 04, 05**.

---

## Was diese Bilder dem BMB zeigen sollen

1. Es geht nicht nur um Gruppenanlage, sondern um **schulische Fachabläufe** (Freistellung, Veranstaltungen).  
2. Die App arbeitet **im Microsoft-365-Kontext der Schule** (Tenant einlesen, SharePoint-Listen).  
3. BIP-SSO (Anhang E) soll später in genau diese Oberfläche führen – die **SSO-URL** im Partnerformular bleibt leer, bis Q-Zugang und Redirect feststehen.

---

## Quelle / Aktualisieren

Originale werden vom Landing-Capture erzeugt:

```bash
npm run dev
# anderes Terminal:
node scripts/capture-landing-screens.mjs
```

Danach erneut nach hier kopieren (Dateinamen wie oben) oder dieses README anpassen.

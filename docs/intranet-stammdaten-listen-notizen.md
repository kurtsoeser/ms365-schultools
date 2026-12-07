# Intranet-Stammdaten-Listen – Abgrenzung & Berechtigungsmodell

Stand: Produktnotiz für spätere Ausbaustufen.

**Werkzeug:** Nur noch `tools/sharepoint-liste-stammdaten.html` (inkl. Lehrerinnenliste). Die frühere Einzelseite `sharepoint-liste-lehrer.html` leitet dorthin um; Sync-Engine bleibt in `sharepoint-liste-lehrer.js`.

**Lehrerinnen-Parität:** Personenfeld (Schritt 2), verwaiste Zeilen, „Lehrerinnenliste zuerst leeren“ und Schnellaktion „Lehrerinnenliste leeren & neu“ (Schritt 6) liegen im Stammdaten-Wizard; `clearListFirst` geht an `ms365SpoLehrerListe.createList`.

**Wizard (6 Schritte):** 1 Website · 2 Listen · 3 Vorschau (`sharepoint-liste-stammdaten-preview.js`) · 4 Modus · 5 Rechte · 6 Start.

**Design:** `it-setup-shell.css` + `it-setup-glance--cols-6`; Rechte-Matrix mit sticky Gruppe/Header und ruhigen Icon-Buttons (kein Extra-„Lehrerliste“-Werkzeug).

## Was im Schulregister (Stammdaten) liegt

- **SharePoint-Website** für Intranet-Listen (`intranetSiteUrl`)
- **Listenname je Typ** (`setup.intranetListTitles`) – Standards, wenn leer
- **Listen anlegen** erstellt fehlende Listen per Microsoft Graph leer; lokale Stammdaten werden erst durch einen separaten manuellen Abgleich übertragen.

**Nicht** im Stammdaten-Tab des Registers (vorerst):

- Block **„Abgleich & Berechtigungen“** (Immer neue Listen, Verwaiste Zeilen, Berechtigungen überspringen, Entra-Gruppen-Picker)
- Diese Optionen bleiben im Werkzeug `tools/sharepoint-liste-stammdaten.html` bzw. werden später an einer zentralen Stelle (IT/Setup) gebündelt – nicht im Schulregister-Tab (der Tab „Intranet-Listen“ wurde entfernt).

## Listen-Inventar (Schritt 2) – Stand vollständig

| Liste | Zweck | Wer liest typisch |
|-------|--------|-------------------|
| Schülerinnen | Klasse, Name, E-Mail, externe ID | Lehrkräfte (Beitragen), **keine** Schüler-Gruppe |
| Fächer | Kürzel / Bezeichnung | Lehrkräfte + Schüler lesen |
| Fachgruppen | Teams / Navigation | Lehrkräfte + Schüler lesen |
| ARGEs | Arbeitsgemeinschaften | Lehrkräfte Beitragen |
| Klassen | Kürzel, KV, M365-Klassengruppe, Personenfelder | Lehrkräfte Beitragen, Schüler lesen |
| Lehrerinnen | Betriebs-Wahrheit für Planer | Lehrkräfte + Schüler lesen |
| Lehrer je Klasse | Klasse × Lehrkraft × Fach (Lookups) | Lehrkräfte Beitragen |

Keine weiteren Stammdaten-Listen nötig für den aktuellen Schultool-Satz. **Fachlisten der Apps** (Freistellung, sRDP, Schularbeiten, Technik …) gehören auf die jeweiligen Tool-Sites (`school-tool-sites.js`) – nicht in diesen Wizard.

## Abgleich & Berechtigungen – Wirkung heute

- **Abgleich** (Sync-Modus, verwaiste Zeilen): wird von der Intranet-Einbettung und den Schnell-Sync-Buttons im Register genutzt (`stammdaten-intranet-listen-ui.js`, `sharepoint-liste-stammdaten.js`).
- **Berechtigungen**: Entra-Gruppen → SharePoint-Listenrollen nach Profil (`stammdaten-liste-permissions.js`, analog Schularbeiten-Planer). Konfiguration aktuell **localStorage** (`ms365-stammdaten-listen-perms-v1`), Gruppen-Picker in der UI.
- **Grenzen:** Die Matrix in Schritt 5 betrifft **nur** die Intranet-Stammdaten-Listen. Planer-/Betriebslisten liegen auf der jeweiligen Tool-Site (`school-tool-sites` / Primär-Site) und haben **eigene** Rechte-Matrizen – kein „Übers-Kreuz“ (z. B. Schüler-Beitragen auf Stammdaten oder dieselben Site-weiten Gruppen für Tool-Arbeitslisten). Stammdaten-Inhalt kann auf der Tool-Site gespiegelt/hydratisiert werden; die Intranet-Listen bleiben die IT-Wahrheit für den Abgleich aus dem Register.

## Merkhilfe: Wer ist „Lehrkraft“ / „Schüler“ für Berechtigungen?

Für die spätere zentrale Konfiguration gilt inhaltlich:

| Rolle in den Berechtigungen | Bedeutung |
|----------------------------|-----------|
| **Lehrkräfte-Gruppe** | Die **Microsoft-365-Gruppe der Lehrkräfte** aus dem Register (Lehrerliste ↔ Sammelgruppe / Entra), nicht eine beliebige Gruppe. Wer in der **Lehrerliste** geführt wird, gehört fachlich zu dieser Lehrkraft-Welt; Listen-Berechtigungen „Lehrer“ beziehen sich auf diese Gruppe. |
| **Schüler-Sammelgruppe** | Die **zugehörige Microsoft-365-Gruppe der Schüler:innen** aus dem Register (Schülerliste ↔ Sammelgruppe). Berechtigungsprofil „Schüler“ auf Listen (z. B. Lesen bei Fächern/Klassen) bezieht sich auf diese Gruppe – nicht auf die Gesamtschülerliste als Personenfeld-Inhalt allein. |

Personenfelder in Listen (z. B. Klasse → Schüler als M365-Personen, Lehrer → Lehrkraft) sollen **konsistent** zu den Stammdaten und den genannten Sammelgruppen sein; die SharePoint-Rollen kommen über die **Entra-Gruppen-Picker** („Schulleitung“ für Admin/Vollzugriff, „Lehrkräfte“, „Schüler (Sammelgruppe)“). Die Personal-Sammelgruppe (`verwaltungGroupId`) ist für breitere Verwaltungsrollen – nicht automatisch dieselbe Gruppe wie Schulleitung.

## Offen (bewusst zurückgestellt)

- Abgleich- und Berechtigungs-Defaults **nicht** in `app-data-v2` Setup migrieren, bis der Zielort (IT-Panel / ein Setup-Wizard) feststeht.
- Optional: Gruppen aus Register (`schuelerGroupId`, Lehrer-Sammelgruppe) automatisch in die Berechtigungs-Picker vorbelegen.

# Einheitliche Daten-Tabellen (MS365-Schul-Tools)

## Verhalten (für alle erkannten Tabellen)

- Spaltenbreite ziehen + Doppelklick auf Griff = Auto-Fit (`table-column-resize.js`)
- Spaltenkopf klicken = Sortierung (`table-column-sort.js`; Stammdaten mit `data-sort-key` bleiben nativ)
- Doppelklick auf Zeile = Detail öffnen, wenn Link-Zeile / Details-Button (`table-row-activate.js`)
- Hover: dezentes Grau (`ms365-data-tables.css`)
- Boot: `ms365-data-tables-boot.js` (über Auth-UI + Tool-Chrome)

Opt-out je Tabelle: `data-ms365-col-resize="0"`, `data-ms365-sort="0"`, `data-ms365-row-activate="0"`.

## Inventar (Stand)

| Familie | Typische Klassen | Beispiele |
|--------|-------------------|-----------|
| Genehmigung/Register | `fr-table`, `lfr-table`, `akt-table`, `sa-table`, `srdp-table` | Freistellung, Lehrer-Freistellung, Schulaktivitäten, Schularbeiten, Matura |
| Ablauf/Kommunikation | `ein-table`, `eb-table`, `km-table` | Einsammler, Elternbrief, Krankmeldung |
| Projekt/Buchung/Wahl | `pw-table`, `wz-table`, `ssp-table`, `da-table` | Projektwochen, Wahlfach, Stammdaten-Portal, Diplomarbeiten |
| Stammdaten | `teachers-table`, `utk-table` | Tenant, Unterrichtsteams |
| Teams/Betrieb | `ta-table`, `kc-table`, `wtg-table`, `kv-class-table`, `data-table` | Teams-Antrag, Klassenchats, Weitere Teams, Kursteams |
| IT-Hygiene | `dash-hygiene-table`, `lgr-table`, `gz-table`, `wsm-table`, `rr-table`, `ag-table`, `sp-table` | Datenhygiene, Leere Gruppen, Gäste, … |
| Setup/Rechte | `tm-table`, `fr-kl-admin__table`, `schul-org-edit-table` | IT-Berechtigungen, Organigramm |

**Nicht** als Daten-Tabelle behandelt (Layout/Kalender): `pw-plan`, `pw-cal`, Checkbox-Matrizen ohne Listen-Charakter nach Bedarf per Opt-out.

Geschätzt ~90–100 sichtbare Endnutzer-Tabellen; Selector-Liste: `MS365_DATA_TABLE_SEL` in `src/shared/table-column-resize.js`.

## Stammdaten Dual-View (Verwaltung Welle 1)

- Vertrag: [`src/shared/stammdaten-dual-view.js`](../src/shared/stammdaten-dual-view.js) (`scopeId` + `table|org`)
- Verwaltung: Tabelle + Struktur-Slice + Drawer in [`verwaltung-stammdaten-tree-ui.js`](../src/shared/verwaltung-stammdaten-tree-ui.js)
- Verdrahtet: Schulleitung, Verwaltung, Klassen, Lehrer, Schüler, SGA, Schülervertretung (Tabelle | Struktur | Canvas)
- Noch geplant: Unterrichtsteams

## Abdeckungs-Check

- Audit: `node scripts/audit-data-table-coverage.mjs`
- Seiten ohne `msal-auth-ui` brauchen eigenen Tag:  
  `<script type="module" src="…/ms365-data-tables-boot.js"></script>`  
  (u. a. Verwaltung, WebUntis-Import/-Monitor, Lizenzverwaltung)
- Bewusst ausgenommen: `pw-plan`, `pw-cal`, Mini-Kennzahlen, Checkbox-Zugang-Matrizen
- Sort-Opt-out automatisch: Fachraster (`sa-fm-table`), `*matrix*`, Kursteams `kt-sortable-th`, Stammdaten `data-sort-key`

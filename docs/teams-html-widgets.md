# Teams HTML Widgets – Einordnung für MS365-Schul-Tools

Stand: Dezember 2026 (Feature in **Public Preview**).  
Quelle: [Microsoft 365 Developer Blog](https://devblogs.microsoft.com/microsoft365dev/html-widgets-in-teams-give-your-agent-a-canvas-not-just-a-reply/), [Learn: Send HTML Widgets](https://learn.microsoft.com/en-us/microsoftteams/platform/html-widgets/send-html-widgets).

## Kurzantwort

Der Gedanke „SharePoint-Daten → interaktive UI direkt in Teams“ ist **richtig als Zielbild**, aber **falsch als Mechanik**, wenn man meint: Copilot baut spontan HTML und hängt unsere ganzen Tools in den Chat.

HTML Widgets sind **kein Ersatz für die App** und kein „einfach SharePoint + bisschen JS“. Sie sind eine **Canvas im Agent-Chat**: ein Teams-Agent schickt eine sandboxed HTML-Seite mit, die nur über deklarierte **Agent-Tools** (oder MCP) Daten holt und Aktionen auslöst.

## Was es wirklich ist

| Stück | Rolle |
| --- | --- |
| Teams-Agent (Bot, Teams SDK, HTTPS) | Schickt Widget als `extendedmarkdown` mit fenced block `html-widget` |
| Widget (eine HTML-Datei, inline CSS/JS) | UI im Chat / Modal; Handshake, Höhe melden, `callTool` |
| Agent-Tools | Graph/SharePoint lesen & schreiben – hier liegt eure SoR-Logik |
| Sandbox + `securityPolicy` | Nur erlaubte Origins (`connectDomains`, `resourceDomains`); sonst Block |

Minimal-Payload (Agent-Nachricht):

````markdown
Hier die offenen Freistellungen:

```html-widget
{"type":"widget/mcp-ui","name":"Offene Freistellungen","domain":"https://agent.example.com","html":"<!doctype html>..."}
```
````

## Was gut passt zu euren Tools

Microsofts UX-Regel: **eine Fähigkeit pro Moment**, nicht das ganze Produkt.

Geeignet als Chat-Canvas:

- Offene Freistellungen für KV/Direktion → filtern, genehmigen/ablehnen
- „Krankmeldungen heute“ → Liste + Link in die App
- Einsammler-Status einer Klasse → Fortschritt, Reminder
- Schularbeiten-Konflikte in einer Woche → Ampel, Detail im Modal

Weniger geeignet:

- Kompletter Freistellung-/Schularbeiten-Planer mit Setup, Stammdaten, Export
- IT-Einrichtung, Kursteams-Bulk, Organigramm-Editor

Eure SoR-Story bleibt: **SharePoint-Listen der Schule**. Der Agent spricht Graph/SharePoint; das Widget spricht nur den Agenten.

## Drei Wege „in Teams“, klar getrennt

1. **HTML Widget (neu, Preview)** – Agent antwortet mit interaktiver Mini-UI im Thread. Ideal für situative Aktionen.
2. **Teams-Tab / persönliche App** – eure bestehenden HTML-Tools unter `app.ms365.schule` einbinden. Ideal für die volle Arbeit.
3. **Adaptive Cards / Approvals** – schon heute (z. B. Freistellung Flow). Gut für Ja/Nein, schwach für Tabellen/Szenarien.

Zusätzlich (anderes Produkt): **Copilot UX Components (SPFx)** für Microsoft 365 Copilot – verwandte Idee, andere Pipeline.

## Architektur-Skizze (Freistellung)

```text
Lehrkraft in Teams-Chat
        │  „Zeig meine offenen Freistellungen“
        ▼
  Teams Agent  ──tool──►  Graph → Liste Freistellungen (SharePoint)
        │
        ▼
  html-widget (Sandbox)
        │  Button „Genehmigen“
        ▼
  Agent-Tool setFreistellungStatus ──► SharePoint Status aktualisieren
        │
        ▼
  Widget refreshed in place (keine neue Nachricht nötig)
```

## Testballon im Repo

Lokal ohne Azure/Bot-Registrierung:

- [`prototypes/teams-html-widget/index.html`](../prototypes/teams-html-widget/index.html) – Chat-Simulation + Widget
- [`prototypes/teams-html-widget/widget-freistellung.html`](../prototypes/teams-html-widget/widget-freistellung.html) – Widget-Dokument wie im Agent

Öffnen: Datei doppelklicken oder lokalen Static-Server auf den Ordner.

## Nächster echter Schritt (wenn ihr es live wollt)

1. Kleinen Teams-SDK-Agent (TypeScript) mit öffentlichem HTTPS-Endpoint.
2. Tools: `listOpenFreistellungen`, `setFreistellungStatus` (App-Only oder On-Behalf-Of gegen Schul-Site).
3. Genau ein Widget wie im Prototype schicken.
4. IT: Bot/Agent im Tenant, Preview-Feature, Sandbox-Policy prüfen.
5. Erst danach: zweite Fähigkeit (Krankmeldung / Einsammler) – nicht die ganze Tool-Suite.

## Fazit

Du denkst in die richtige Richtung: **SharePoint als Datenkern + Teams als Arbeitsort**. HTML Widgets machen daraus **Agent-Momente** (eine klare Aktion im Gespräch), nicht einen Drop-in-Ersatz für `app.ms365.schule`. Der Prototype zeigt genau diese Schnittmenge.

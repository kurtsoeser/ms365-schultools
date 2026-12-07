/**
 * Inventar: IT-Admin-Werkzeug-Header / Toolbar-Pillen (Zwischen-Nav).
 * Quelle: itNavCatalog() + HTML-Toolbar der Tool-Seiten.
 */
import fs from 'node:fs';
import path from 'node:path';
import { itNavCatalog } from '../src/shared/it-nav-catalog.js';

function leaf(href) {
    const clean = String(href || '')
        .split('?')[0]
        .split('#')[0]
        .replace(/^\.\.\//, '')
        .replace(/^\//, '');
    return clean;
}

function extractToolbar(html) {
    const m = html.match(/<div\s+class="toolbar"[^>]*>[\s\S]*?<\/div>/i);
    return m ? m[0] : '';
}

function linkLabels(toolbarHtml) {
    const out = [];
    const re = /<a\b[^>]*>([\s\S]*?)<\/a>/gi;
    let m;
    while ((m = re.exec(toolbarHtml))) {
        const text = m[1]
            .replace(/<[^>]+>/g, ' ')
            .replace(/\s+/g, ' ')
            .trim();
        if (text) out.push(text);
    }
    return out;
}

function classifyPill(text) {
    const t = String(text || '').toLowerCase();
    if (/dashboard|zurück/.test(t)) return 'nav-dashboard';
    if (/zur anwendung|zum setup/.test(t)) return 'nav-pair';
    if (/stammdaten/.test(t)) return 'nav-stammdaten';
    if (/hilfe/.test(t)) return 'nav-help';
    return 'tool-crosslink';
}

const seenFiles = new Set();
const rows = [];

for (const area of itNavCatalog()) {
    for (const tool of area.tools || []) {
        const file = leaf(tool.href);
        const key = area.id + '|' + file + '|' + tool.label;
        if (seenFiles.has(key)) continue;
        seenFiles.add(key);

        const abs = path.resolve(file);
        const exists = fs.existsSync(abs);
        const html = exists ? fs.readFileSync(abs, 'utf8') : '';
        const toolbar = extractToolbar(html);
        const pills = linkLabels(toolbar).map((label) => ({
            label,
            kind: classifyPill(label)
        }));

        rows.push({
            areaId: area.id,
            area: area.label,
            label: tool.label,
            href: tool.href,
            file,
            exists,
            expert: !!tool.expert,
            hasToolbar: /class="toolbar"/.test(html),
            tmActRail: /tm-act-rail/.test(html),
            tsAdminPage: /ts-admin-page/.test(html),
            pills,
            pillCount: pills.length,
            hasDashboardPill: pills.some((p) => p.kind === 'nav-dashboard'),
            hasPairPill: pills.some((p) => p.kind === 'nav-pair'),
            hasCrosslink: pills.some((p) => p.kind === 'tool-crosslink'),
            hasChromeComment: /app-tool-chrome|Zwischen-Nav/.test(html)
        });
    }
}

const summary = {
    generatedAt: new Date().toISOString(),
    totalCatalogEntries: rows.length,
    uniqueFiles: new Set(rows.map((r) => r.file)).size,
    withToolbarMarkup: rows.filter((r) => r.hasToolbar).length,
    withTmActRail: rows.filter((r) => r.tmActRail).length,
    withDashboardPill: rows.filter((r) => r.hasDashboardPill).length,
    withPairPill: rows.filter((r) => r.hasPairPill).length,
    withCrosslink: rows.filter((r) => r.hasCrosslink).length,
    missingFiles: rows.filter((r) => !r.exists).map((r) => r.file)
};

const byArea = {};
for (const r of rows) {
    (byArea[r.area] ||= []).push(r);
}

const md = [];
md.push('# Inventar: IT-Werkzeug-Header / Zwischen-Nav');
md.push('');
md.push('Stand: ' + summary.generatedAt.slice(0, 10));
md.push('');
md.push('## Kurzfassung');
md.push('');
md.push(
    'Die **Breadcrumbs + Titel + Kurztext** kommen zentral aus `src/shared/app-tool-chrome.js` (Subheader unter dem Sticky-App-Header).'
);
md.push(
    'Die **grünen Pillen** (Dashboard, Zur Anwendung, Querverweise) sind die Toolbar `.toolbar` / `.app-tool-chrome__nav` – optisch zentral in `app-tool-chrome.css`, inhaltlich aber oft **pro Tool hardcoded** und zusätzlich vom Chrome um „Zur Anwendung“/„Zum Setup“ ergänzt.'
);
md.push(
    'Bei **Stammdaten** (`body.ts-admin-page`) ist diese Zwischen-Nav bereits ausgeblendet; Aktionen liegen in der **grauen Aktionsleiste** (`.ts-work-toolbar--rail` / `.tm-act-rail`).'
);
md.push('');
md.push('## Kennzahlen (IT-Nav-Katalog)');
md.push('');
md.push('| Kennzahl | Wert |');
md.push('| --- | ---: |');
md.push('| Katalog-Einträge | ' + summary.totalCatalogEntries + ' |');
md.push('| Eindeutige HTML-Dateien | ' + summary.uniqueFiles + ' |');
md.push('| Mit `<div class="toolbar">` | ' + summary.withToolbarMarkup + ' |');
md.push('| Bereits `tm-act-rail` | ' + summary.withTmActRail + ' |');
md.push('| Explizite Dashboard-Pille im Markup | ' + summary.withDashboardPill + ' |');
md.push('| Explizite „Zur Anwendung“-Pille im Markup | ' + summary.withPairPill + ' |');
md.push('| Tool-eigene Querverweis-Pillen | ' + summary.withCrosslink + ' |');
md.push('');
md.push('## Zielbild (zentral)');
md.push('');
md.push('1. **Oben bleibt:** Sticky App-Header + Breadcrumb + kompakter Titel/Lead.');
md.push(
    '2. **Weg:** Zeile mit Pillen „← Dashboard“, „Zur Anwendung“, lose Querverweise als zweite Header-Stufe.'
);
md.push(
    '3. **Stattdessen:** eine graue **Aktionsleiste** (Ribbon) wie in Stammdaten – nur **werkzeugbezogene** Aktionen und echte Cross-Links des Fachkontexts.'
);
md.push(
    '4. **Umsetzung:** Stil + Verhalten zentral (`app-tool-chrome` + gemeinsames CSS); Tool-HTML liefert nur noch fachliche Actions, keine globale Navigation.'
);
md.push('');
md.push('## Bereiche');
md.push('');

for (const [area, list] of Object.entries(byArea)) {
    md.push('### ' + area + ' (' + list.length + ')');
    md.push('');
    md.push('| Werkzeug | Datei | Toolbar | Pillen (Markup) |');
    md.push('| --- | --- | --- | --- |');
    for (const r of list) {
        const status = r.tmActRail
            ? '`tm-act-rail`'
            : r.hasToolbar
              ? 'klassisch'
              : 'keine/Chrome';
        const pills =
            r.pills.length > 0
                ? r.pills.map((p) => p.label + ' _(' + p.kind + ')_').join('; ')
                : '—';
        md.push(
            '| ' +
                r.label +
                (r.expert ? ' *(Expert)*' : '') +
                ' | `' +
                r.file +
                '` | ' +
                status +
                ' | ' +
                pills +
                ' |'
        );
    }
    md.push('');
}

md.push('## Zentrale Dateien');
md.push('');
md.push('| Datei | Rolle |');
md.push('| --- | --- |');
md.push('| `src/shared/it-nav-catalog.js` | Menübaum IT-Admin (Bereiche + Tools) |');
md.push('| `src/shared/app-tool-chrome.js` | Breadcrumb, Intro-Normalisierung, injiziert Pair-Link / Dashboard |');
md.push('| `src/shared/app-tool-chrome.css` | Optik der Pillen-Nav (aktuell tealfarbene Capsules) |');
md.push('| `src/shared/portal-app-link.js` | „Zur Anwendung“ / „Zum Setup“-Zielauflösung |');
md.push('| `src/shared/tenant-register-ui.css` | Stammdaten: Zwischen-Nav aus, graue Rails an |');
md.push('| `src/shared/tool-modern.css` | `.tm-act-rail` für Satelliten |');
md.push('');
md.push('## Nächste Schritte (Vorschlag)');
md.push('');
md.push('1. Zwischen-Nav global auf **ausgeblendet in `it-workspace-shell`** (Dashboard steckt in linker Nav / Breadcrumb).');
md.push('2. Pair-Link „Zur Anwendung/Setup“ nur noch in der **grauen Aktionsleiste**, kompakt, nicht als Pille unter dem Titel.');
md.push('3. Tool-Querverweise (Klassengruppen, Stammdaten, Lehrer↔Schüler) als Rail-Actions migrieren.');
md.push('4. Pilot: Bereich **MS365 Mitgliedschaft** (Screenshots), dann restliche Katalog-Bereiche.');
md.push('');

fs.mkdirSync(path.resolve('docs'), { recursive: true });
const outMd = path.resolve('docs/inventar-it-tool-header-aktionsleiste.md');
const outJson = path.resolve('docs/inventar-it-tool-header-aktionsleiste.json');
fs.writeFileSync(outMd, md.join('\n'), 'utf8');
fs.writeFileSync(outJson, JSON.stringify({ summary, byArea, rows }, null, 2), 'utf8');
console.log(JSON.stringify(summary, null, 2));
console.log('wrote', outMd);
console.log('wrote', outJson);

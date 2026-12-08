/**
 * SharePoint-CRUD für ABA-Portal-Abschlussarbeiten.
 */
import {
    abschlussarbeitenListTitleCandidates,
    abschlussarbeitenListTitleForYear,
    buildAbschlussarbeitenColumns
} from './srdp-abschlussarbeiten-schema.js';
import { toGraphColumnBody } from './srdp-anmeldung-schema.js';

const SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Sites.ReadWrite.All'
];

function G() {
    const api = typeof window !== 'undefined' ? window.ms365SpoGraph : null;
    if (!api) throw new Error('SharePoint-Graph-Hilfen nicht geladen (spo-graph-shared).');
    return api;
}

async function token() {
    return G().getGraphToken(SCOPES);
}

function fieldStr(fields, name) {
    const f = fields || {};
    const v = f[name];
    if (v == null) return '';
    if (typeof v === 'object' && v.DisplayName) return String(v.DisplayName).trim();
    return String(v).trim();
}

/**
 * @param {object} item
 */
export function mapAbschlussarbeitFromItem(item) {
    const f = (item && item.fields) || {};
    return {
        itemId: item && item.id != null ? String(item.id) : '',
        title: fieldStr(f, 'Title'),
        titel: fieldStr(f, 'Titel') || fieldStr(f, 'Title'),
        schuelerName: fieldStr(f, 'SchuelerName'),
        klasseRoh: fieldStr(f, 'KlasseRoh'),
        klasseCode: fieldStr(f, 'KlasseCode'),
        schuljahr: fieldStr(f, 'Schuljahr'),
        betreuer: fieldStr(f, 'Betreuer'),
        status: fieldStr(f, 'Status'),
        schule: fieldStr(f, 'Schule'),
        quelle: fieldStr(f, 'Quelle'),
        importBatch: fieldStr(f, 'ImportBatch'),
        terminJahr: fieldStr(f, 'TerminJahr'),
        schulform: fieldStr(f, 'Schulform'),
        webUrl: (item && item.webUrl) || ''
    };
}

async function findListByTitle(tok, siteId, listTitle) {
    const title = String(listTitle || '').trim();
    if (!title) return null;
    try {
        const path =
            G().graphPathSite(siteId) +
            '/lists?$filter=' +
            encodeURIComponent("displayName eq '" + title.replace(/'/g, "''") + "'") +
            '&$select=id,displayName,webUrl,name';
        const data = await G().graphJson('GET', path, tok, undefined, 'v1.0');
        const hit = ((data && data.value) || [])[0] || null;
        if (hit && hit.id) return hit;
    } catch {
        /* ignore */
    }
    try {
        const direct = await G().graphJson(
            'GET',
            G().graphPathSite(siteId) +
                '/lists/' +
                encodeURIComponent(title) +
                '?$select=id,displayName,webUrl,name',
            tok,
            undefined,
            'v1.0'
        );
        if (direct && direct.id) return direct;
    } catch {
        /* ignore */
    }
    return null;
}

async function fetchAllItems(tok, siteId, listId) {
    const out = [];
    let path =
        G().graphPathSite(siteId) +
        '/lists/' +
        encodeURIComponent(listId) +
        '/items?$expand=fields&$top=100';
    while (path) {
        const data = await G().graphJson(
            'GET',
            path.indexOf('http') === 0 ? path : path,
            tok,
            undefined,
            'v1.0'
        );
        (data && data.value ? data.value : []).forEach((row) => out.push(row));
        path = data && data['@odata.nextLink'] ? data['@odata.nextLink'] : '';
    }
    return out;
}

async function addMissingColumns(tok, siteId, listId, defs, siteWebUrl, listTitle) {
    const g = G();
    const existing = await g.graphJson(
        'GET',
        g.graphPathSite(siteId) +
            '/lists/' +
            encodeURIComponent(listId) +
            '/columns?$select=name,displayName&$top=200',
        tok,
        undefined,
        'v1.0'
    );
    const have = new Set(
        ((existing && existing.value) || []).map((c) => String(c.name || '').toLowerCase())
    );
    const base = g.graphPathSite(siteId) + '/lists/' + encodeURIComponent(listId) + '/columns';
    const titleForSpo = String(listTitle || '').trim();
    let graphColumnsOk = true;
    let spoCtx = null;

    async function ensureSpoCtx() {
        if (spoCtx) return spoCtx;
        const url = String(siteWebUrl || '').trim();
        if (!url) throw new Error('Keine Site-URL für SharePoint-REST-Spalten.');
        let host = '';
        try {
            host = new URL(url).hostname;
        } catch {
            host = '';
        }
        if (!host) throw new Error('Site-URL ungültig für SharePoint-REST.');
        const spoToken = await g.getGraphToken(['https://' + host + '/AllSites.FullControl']);
        const digest = await g.getSpoRequestDigest(url, spoToken);
        spoCtx = { url: url, spoToken: spoToken, digest: digest };
        return spoCtx;
    }

    let added = 0;
    for (let i = 0; i < defs.length; i++) {
        const def = defs[i];
        if (have.has(String(def.name || '').toLowerCase())) continue;
        let created = false;
        if (graphColumnsOk) {
            try {
                await g.graphJson('POST', base, tok, toGraphColumnBody(def), 'v1.0');
                created = true;
            } catch (e) {
                const msg = String((e && e.message) || e || '');
                if (!/access denied|accessdenied|403|forbidden/i.test(msg)) throw e;
                graphColumnsOk = false;
            }
        }
        if (!created) {
            if (typeof g.spoCreateListFieldFromGraphDef !== 'function') {
                throw new Error(
                    'Spalte „' +
                        def.name +
                        '“: Graph accessDenied und kein SPO-Feld-Helper geladen (Seite neu laden).'
                );
            }
            const ctx = await ensureSpoCtx();
            await g.spoCreateListFieldFromGraphDef(
                ctx.url,
                ctx.spoToken,
                ctx.digest,
                titleForSpo,
                toGraphColumnBody(def),
                listId
            );
        }
        have.add(String(def.name || '').toLowerCase());
        added += 1;
    }
    return added;
}

/**
 * @param {string} webUrl
 * @param {{ profileId?: string, jahr?: string|number }} opts
 */
export async function ensureAbschlussarbeitenList(webUrl, opts) {
    const url = String(webUrl || '').trim();
    if (!url) throw new Error('SharePoint-URL fehlt.');
    const o = opts || {};
    const jahr = String(o.jahr || '').trim();
    const profileId = o.profileId || 'hak';
    const title = abschlussarbeitenListTitleForYear(jahr, profileId);
    const tok = await token();
    const site = await G().resolveSiteFromWebUrl(tok, url);
    const siteId = site && site.id ? String(site.id) : '';
    if (!siteId) throw new Error('Site-ID fehlt.');

    const candidates = abschlussarbeitenListTitleCandidates(jahr, profileId);
    let list = null;
    for (let i = 0; i < candidates.length; i++) {
        list = await findListByTitle(tok, siteId, candidates[i]);
        if (list) break;
    }
    if (!list) {
        // Graph POST /lists oft accessDenied trotz Site-Besitzer → SPO REST zuerst.
        const description =
            'Abschlussarbeiten aus ABA-Portal-Export für ' +
            profileId.toUpperCase() +
            ' ' +
            jahr +
            '.';
        const g = G();
        if (typeof g.createGenericListPreferGraph === 'function') {
            const created = await g.createGenericListPreferGraph(
                siteId,
                url,
                tok,
                title,
                description
            );
            const listId = created && created.id ? String(created.id) : '';
            if (!listId) throw new Error('Listen-ID fehlt.');
            list = {
                id: listId,
                displayName: title,
                webUrl: created.webUrl || ''
            };
        } else {
            const created = await g.graphJson(
                'POST',
                g.graphPathSite(siteId) + '/lists',
                tok,
                {
                    displayName: title,
                    description,
                    list: { template: 'genericList' }
                },
                'v1.0'
            );
            list = {
                id: String(created.id),
                displayName: title,
                webUrl: created.webUrl || ''
            };
        }
    }
    await addMissingColumns(
        tok,
        siteId,
        list.id,
        buildAbschlussarbeitenColumns(),
        url,
        list.displayName || title
    );
    return {
        webUrl: url,
        siteId,
        list: {
            id: String(list.id),
            webUrl: list.webUrl || '',
            title: list.displayName || title
        }
    };
}

/**
 * @param {{ siteId: string, list: { id: string } }} ctx
 */
export async function loadAbschlussarbeiten(ctx) {
    const tok = await token();
    const rows = await fetchAllItems(tok, ctx.siteId, ctx.list.id);
    return rows.map(mapAbschlussarbeitFromItem);
}

/**
 * Ersetzt alle Items des Terminjahrs (bzw. der Liste) durch neue Import-Zeilen.
 * @param {{ siteId: string, list: { id: string } }} ctx
 * @param {Array<object>} rows parseAbaPortalRows().rows
 * @param {{ jahr?: string, profileId?: string, batchId?: string }} meta
 */
export async function replaceAbschlussarbeiten(ctx, rows, meta) {
    const m = meta || {};
    const tok = await token();
    const existing = await fetchAllItems(tok, ctx.siteId, ctx.list.id);
    for (let i = 0; i < existing.length; i++) {
        const id = existing[i] && existing[i].id;
        if (!id) continue;
        await G().graphJson(
            'DELETE',
            G().graphPathSite(ctx.siteId) +
                '/lists/' +
                encodeURIComponent(ctx.list.id) +
                '/items/' +
                encodeURIComponent(String(id)),
            tok,
            undefined,
            'v1.0'
        );
    }
    const batch = String(m.batchId || new Date().toISOString()).slice(0, 80);
    const created = [];
    for (let i = 0; i < (rows || []).length; i++) {
        const r = rows[i];
        const titel = String((r && r.titel) || '').trim();
        const schuelerName = String((r && r.schuelerName) || '').trim();
        const fields = {
            Title: schuelerName || titel || 'Abschlussarbeit',
            Titel: titel,
            SchuelerName: schuelerName,
            KlasseRoh: String((r && r.klasseRoh) || '').trim(),
            KlasseCode: String((r && r.klasseCode) || '').trim(),
            Schuljahr: String((r && r.schuljahr) || '').trim(),
            Betreuer: String((r && r.betreuer) || '').trim(),
            Status: String((r && r.status) || '').trim(),
            Schule: String((r && r.schule) || '').trim(),
            Quelle: 'ABA-Portal',
            ImportBatch: batch,
            TerminJahr: String(m.jahr || '').trim(),
            Schulform: String(m.profileId || 'hak')
                .trim()
                .toUpperCase()
        };
        Object.keys(fields).forEach((k) => {
            if (fields[k] === '' || fields[k] == null) delete fields[k];
        });
        fields.Title = schuelerName || titel || 'Abschlussarbeit';
        const item = await G().graphJson(
            'POST',
            G().graphPathSite(ctx.siteId) +
                '/lists/' +
                encodeURIComponent(ctx.list.id) +
                '/items',
            tok,
            { fields },
            'v1.0'
        );
        created.push(mapAbschlussarbeitFromItem(item));
    }
    return { count: created.length, items: created, batchId: batch };
}

/**
 * SharePoint-CRUD: Förderkurse.
 */
import {
    LIST_TITLE_DEFAULT,
    FOERDERKURSE_COLUMNS,
    newAntragId,
    toGraphColumnBody
} from './foerderkurse-planer-schema.js';
import {
    normalizeStatus,
    toIsoDateOnly,
    toSharePointDateTime,
    countTeilnehmende,
    buildTitle,
    syncTermineFields
} from './foerderkurse-planer-logic.js';
import { loadSetupCfg } from './foerderkurse-planer-state.js';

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
    return await G().getGraphToken(SCOPES);
}

async function findListByTitle(tok, siteId, listTitle) {
    const title = String(listTitle || '').trim();
    const path =
        G().graphPathSite(siteId) +
        '/lists?$filter=' +
        encodeURIComponent("displayName eq '" + title.replace(/'/g, "''") + "'") +
        '&$select=id,displayName,webUrl';
    const data = await G().graphJson('GET', path, tok, undefined, 'v1.0');
    return ((data && data.value) || [])[0] || null;
}

async function fetchAllItems(tok, siteId, listId) {
    let path =
        G().graphPathSite(siteId) +
        '/lists/' +
        encodeURIComponent(listId) +
        '/items?$expand=fields&$top=100';
    const out = [];
    while (path) {
        const data = await G().graphJson(
            'GET',
            path.indexOf('http') === 0 ? path : path,
            tok,
            undefined,
            'v1.0'
        );
        const rows = (data && data.value) || [];
        for (let i = 0; i < rows.length; i++) out.push(rows[i]);
        path = data && data['@odata.nextLink'] ? data['@odata.nextLink'] : '';
    }
    return out;
}

function fieldStr(fields, key) {
    const v = fields && fields[key];
    if (v == null) return '';
    if (typeof v === 'object') {
        return String(v.Email || v.EMail || v.UserPrincipalName || v.LookupValue || v.Value || '').trim();
    }
    return String(v).trim();
}

function fieldStrCI(fields, keys) {
    const list = Array.isArray(keys) ? keys : [keys];
    for (let i = 0; i < list.length; i++) {
        const hit = fieldStr(fields, list[i]);
        if (hit) return hit;
    }
    const map = {};
    Object.keys(fields || {}).forEach((k) => {
        map[String(k).toLowerCase()] = k;
    });
    for (let i = 0; i < list.length; i++) {
        const real = map[String(list[i] || '').toLowerCase()];
        if (real) {
            const hit = fieldStr(fields, real);
            if (hit) return hit;
        }
    }
    return '';
}

/**
 * @param {string} webUrl
 */
export async function resolveFkSite(webUrl) {
    const url = String(webUrl || '').trim();
    if (!url) throw new Error('Bitte die SharePoint-Website-URL eintragen.');
    const tok = await token();
    const site = await G().resolveSiteFromWebUrl(tok, url);
    const siteId = site && site.id ? String(site.id) : '';
    if (!siteId) throw new Error('Site-ID fehlt.');
    return {
        webUrl: url.replace(/\/$/, ''),
        siteId,
        siteName: site.displayName || '',
        list: { id: '', title: LIST_TITLE_DEFAULT, webUrl: '' }
    };
}

/**
 * @param {string} webUrl
 * @param {{ listName?: string, listId?: string }} [opts]
 */
export async function resolveFkContext(webUrl, opts) {
    const url = String(webUrl || '').trim();
    if (!url) throw new Error('Bitte die SharePoint-Website-URL eintragen.');
    const setup = loadSetupCfg();
    const options = opts || {};
    const listName =
        String(options.listName || setup.listName || LIST_TITLE_DEFAULT).trim() || LIST_TITLE_DEFAULT;
    const hintId = String(options.listId || setup.listId || '').trim();

    const base = await resolveFkSite(url);
    const tok = await token();
    const siteId = base.siteId;
    const site = { displayName: base.siteName };

    let list = null;
    if (hintId) {
        try {
            list = await G().graphJson(
                'GET',
                G().graphPathSite(siteId) +
                    '/lists/' +
                    encodeURIComponent(hintId) +
                    '?$select=id,displayName,webUrl',
                tok,
                undefined,
                'v1.0'
            );
        } catch {
            list = null;
        }
    }
    if (!list || !list.id) list = await findListByTitle(tok, siteId, listName);
    if (!list || !list.id) {
        throw new Error(
            'Liste „' + listName + '“ fehlt. Unter Einrichtung oder im IT-Setup anlegen.'
        );
    }
    return {
        webUrl: base.webUrl,
        siteId,
        siteName: site.displayName || base.siteName || '',
        list: { id: String(list.id), title: list.displayName || listName, webUrl: list.webUrl || '' }
    };
}

export function mapItemFromSp(item) {
    const f = (item && item.fields) || {};
    const author =
        (item && item.createdBy && item.createdBy.user && item.createdBy.user.email) ||
        (item && item.createdBy && item.createdBy.user && item.createdBy.user.userPrincipalName) ||
        '';
    const row = {
        itemId: item && item.id != null ? String(item.id) : '',
        antragId: fieldStrCI(f, ['AntragId', 'AntragID']),
        titel: fieldStrCI(f, ['Title', 'Titel']),
        status: normalizeStatus(fieldStrCI(f, ['Status']) || 'beantragt'),
        fach: fieldStrCI(f, ['Fach']),
        klasse: fieldStrCI(f, ['Klasse']),
        fachlehrerName: fieldStrCI(f, ['FachlehrerName']),
        fachlehrerEmail: fieldStrCI(f, ['FachlehrerEmail']).toLowerCase(),
        trainingslehrerName: fieldStrCI(f, ['TrainingslehrerName']),
        trainingslehrerEmail: fieldStrCI(f, ['TrainingslehrerEmail']).toLowerCase(),
        teilnehmendeText: fieldStrCI(f, ['TeilnehmendeText']),
        teilnehmendeEmails: fieldStrCI(f, ['TeilnehmendeEmails']),
        anzahlTeilnehmende: Number(fieldStrCI(f, ['AnzahlTeilnehmende'])) || 0,
        bemerkungen: fieldStrCI(f, ['Bemerkungen']),
        antragstellerName: fieldStrCI(f, ['AntragstellerName']),
        antragstellerEmail:
            fieldStrCI(f, ['AntragstellerEmail']).toLowerCase() || String(author).toLowerCase(),
        antragstellerTyp: fieldStrCI(f, ['AntragstellerTyp']) || 'lehrer',
        termin1Start: fieldStrCI(f, ['Termin1Start']),
        termin1Ende: fieldStrCI(f, ['Termin1Ende']),
        termin2Start: fieldStrCI(f, ['Termin2Start']),
        termin2Ende: fieldStrCI(f, ['Termin2Ende']),
        termin3Start: fieldStrCI(f, ['Termin3Start']),
        termin3Ende: fieldStrCI(f, ['Termin3Ende']),
        termineJson: fieldStrCI(f, ['TermineJson']),
        outlookEventId1: fieldStrCI(f, ['OutlookEventId1']),
        outlookEventId2: fieldStrCI(f, ['OutlookEventId2']),
        outlookEventId3: fieldStrCI(f, ['OutlookEventId3']),
        kalenderStatus: fieldStrCI(f, ['KalenderStatus']) || 'offen',
        genehmigtVonKoordinator: fieldStrCI(f, ['GenehmigtVonKoordinator']),
        genehmigtAmKoordinator: fieldStrCI(f, ['GenehmigtAmKoordinator']),
        bemerkungKoordinator: fieldStrCI(f, ['BemerkungKoordinator']),
        genehmigtVonTL: fieldStrCI(f, ['GenehmigtVonTL']),
        genehmigtAmTL: fieldStrCI(f, ['GenehmigtAmTL']),
        bemerkungTL: fieldStrCI(f, ['BemerkungTL']),
        abgelehntVon: fieldStrCI(f, ['AbgelehntVon']),
        abgelehntAm: fieldStrCI(f, ['AbgelehntAm']),
        ablehnungsgrund: fieldStrCI(f, ['Ablehnungsgrund']),
        nachforderungsText: fieldStrCI(f, ['NachforderungsText'])
    };
    return syncTermineFields(row);
}

export function mapItemToFields(row, opts) {
    const includeId = !opts || opts.includeId !== false;
    const synced = syncTermineFields({ ...(row || {}) });
    const anzahl = Number(synced.anzahlTeilnehmende) || countTeilnehmende(synced);
    const fields = {
        Title: String(synced.titel || '').trim() || buildTitle(synced),
        Status: normalizeStatus(synced.status || 'entwurf'),
        Fach: String(synced.fach || '').trim(),
        Klasse: String(synced.klasse || '').trim(),
        FachlehrerName: String(synced.fachlehrerName || '').trim(),
        FachlehrerEmail: String(synced.fachlehrerEmail || '').trim().toLowerCase(),
        TrainingslehrerName: String(synced.trainingslehrerName || '').trim(),
        TrainingslehrerEmail: String(synced.trainingslehrerEmail || '').trim().toLowerCase(),
        TeilnehmendeText: String(synced.teilnehmendeText || ''),
        TeilnehmendeEmails: String(synced.teilnehmendeEmails || ''),
        AnzahlTeilnehmende: anzahl,
        Bemerkungen: String(synced.bemerkungen || ''),
        AntragstellerName: String(synced.antragstellerName || '').trim(),
        AntragstellerEmail: String(synced.antragstellerEmail || '').trim().toLowerCase(),
        AntragstellerTyp: String(synced.antragstellerTyp || 'lehrer'),
        Termin1Start: toSharePointDateTime(synced.termin1Start) || null,
        Termin1Ende: toSharePointDateTime(synced.termin1Ende) || null,
        Termin2Start: toSharePointDateTime(synced.termin2Start) || null,
        Termin2Ende: toSharePointDateTime(synced.termin2Ende) || null,
        Termin3Start: toSharePointDateTime(synced.termin3Start) || null,
        Termin3Ende: toSharePointDateTime(synced.termin3Ende) || null,
        TermineJson: String(synced.termineJson || '[]'),
        OutlookEventId1: String(synced.outlookEventId1 || ''),
        OutlookEventId2: String(synced.outlookEventId2 || ''),
        OutlookEventId3: String(synced.outlookEventId3 || ''),
        KalenderStatus: String(synced.kalenderStatus || 'offen'),
        BemerkungKoordinator: String(synced.bemerkungKoordinator || ''),
        BemerkungTL: String(synced.bemerkungTL || ''),
        Ablehnungsgrund: String(synced.ablehnungsgrund || ''),
        NachforderungsText: String(synced.nachforderungsText || '')
    };
    if (synced.genehmigtVonKoordinator) {
        fields.GenehmigtVonKoordinator = synced.genehmigtVonKoordinator;
    }
    if (synced.genehmigtAmKoordinator) {
        fields.GenehmigtAmKoordinator = toIsoDateOnly(synced.genehmigtAmKoordinator);
    }
    if (synced.genehmigtVonTL) fields.GenehmigtVonTL = synced.genehmigtVonTL;
    if (synced.genehmigtAmTL) fields.GenehmigtAmTL = toIsoDateOnly(synced.genehmigtAmTL);
    if (synced.abgelehntVon) fields.AbgelehntVon = synced.abgelehntVon;
    if (synced.abgelehntAm) fields.AbgelehntAm = toIsoDateOnly(synced.abgelehntAm);
    if (includeId) fields.AntragId = String(synced.antragId || '').trim() || newAntragId();

    Object.keys(fields).forEach((k) => {
        if (fields[k] == null || fields[k] === '') delete fields[k];
    });
    return fields;
}

export async function loadAllItems(ctx) {
    const tok = await token();
    const rows = await fetchAllItems(tok, ctx.siteId, ctx.list.id);
    return rows.map(mapItemFromSp);
}

/**
 * Einzelnes Listenelement frisch laden (Doppelweg / Re-Read vor Patch).
 * @param {object} ctx
 * @param {string} itemId
 */
export async function loadItemById(ctx, itemId) {
    const tok = await token();
    const id = String(itemId || '').trim();
    if (!id) throw new Error('Listen-ID fehlt.');
    const row = await G().graphJson(
        'GET',
        G().graphPathSite(ctx.siteId) +
            '/lists/' +
            encodeURIComponent(ctx.list.id) +
            '/items/' +
            encodeURIComponent(id) +
            '?$expand=fields',
        tok,
        undefined,
        'v1.0'
    );
    return mapItemFromSp(row);
}

export async function createItem(ctx, row) {
    const tok = await token();
    const fields = mapItemToFields({
        ...row,
        antragId: row.antragId || newAntragId(),
        status: row.status || 'beantragt'
    });
    const created = await G().graphJson(
        'POST',
        G().graphPathSite(ctx.siteId) + '/lists/' + encodeURIComponent(ctx.list.id) + '/items',
        tok,
        { fields },
        'v1.0'
    );
    return mapItemFromSp(created);
}

export async function updateItem(ctx, itemId, row) {
    const tok = await token();
    const fields = mapItemToFields(row, { includeId: true });
    await G().graphJson(
        'PATCH',
        G().graphPathSite(ctx.siteId) +
            '/lists/' +
            encodeURIComponent(ctx.list.id) +
            '/items/' +
            encodeURIComponent(itemId) +
            '/fields',
        tok,
        fields,
        'v1.0'
    );
    return row;
}

export async function ensureListColumns(ctx, columnDefs, write) {
    const tok = await token();
    const g = G();
    const listId = ctx.list.id;
    const defs = columnDefs || FOERDERKURSE_COLUMNS;
    if (typeof g.addMissingColumnsPreferSpo === 'function') {
        return g.addMissingColumnsPreferSpo({
            siteId: ctx.siteId,
            listId,
            graphToken: tok,
            defs,
            siteWebUrl: ctx.webUrl || '',
            listTitle: (ctx.list && ctx.list.title) || '',
            write: write || function () {},
            toBody: toGraphColumnBody,
            updateChoices: false,
            skipTitleIfExists: true
        });
    }
    const existing = await g.graphJson(
        'GET',
        g.graphPathSite(ctx.siteId) + '/lists/' + encodeURIComponent(listId) + '/columns',
        tok,
        undefined,
        'v1.0'
    );
    const names = new Set(
        ((existing && existing.value) || []).map((c) => String(c.name || '').toLowerCase())
    );
    for (const col of defs) {
        const n = String(col.name || '').toLowerCase();
        if (!n || names.has(n)) continue;
        if (write) write('Spalte: ' + col.displayName);
        await g.graphJson(
            'POST',
            g.graphPathSite(ctx.siteId) + '/lists/' + encodeURIComponent(listId) + '/columns',
            tok,
            toGraphColumnBody(col),
            'v1.0'
        );
        names.add(n);
    }
}

export async function createListIfMissing(ctx, listTitle, write) {
    const tok = await token();
    const title = String(listTitle || LIST_TITLE_DEFAULT).trim();
    let list = await findListByTitle(tok, ctx.siteId, title);
    if (list && list.id) {
        const next = { ...ctx, list: { id: String(list.id), title, webUrl: list.webUrl || '' } };
        await ensureListColumns(next, FOERDERKURSE_COLUMNS, write);
        return next;
    }
    if (write) write('Liste anlegen: ' + title);
    const g = G();
    const siteWebUrl = ctx.webUrl || '';
    let id = '';
    let listWebUrl = '';
    if (typeof g.createGenericListPreferGraph === 'function') {
        const created = await g.createGenericListPreferGraph(
            ctx.siteId,
            siteWebUrl,
            tok,
            title,
            '',
            write
        );
        id = created && created.id ? String(created.id) : '';
        listWebUrl = created && created.webUrl ? String(created.webUrl) : '';
    } else {
        const created = await g.graphJson(
            'POST',
            g.graphPathSite(ctx.siteId) + '/lists',
            tok,
            { displayName: title, list: { template: 'genericList' } },
            'v1.0'
        );
        id = created && created.id ? String(created.id) : '';
        listWebUrl = created && created.webUrl ? String(created.webUrl) : '';
    }
    if (!id) throw new Error('Liste konnte nicht angelegt werden.');
    const next = { ...ctx, list: { id, title, webUrl: listWebUrl } };
    await ensureListColumns(next, FOERDERKURSE_COLUMNS, write);
    return next;
}

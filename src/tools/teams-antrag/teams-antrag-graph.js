/**
 * Graph: Team aus genehmigtem Antrag anlegen.
 * Transport: shared/graph-client.js (R22 / b11).
 */
import { graphJson as sharedGraphJson } from '../../shared/graph-client.js';

import { buildProvisionPlan } from './teams-antrag-logic.js';
import { STATUS, normalizeAntrag } from './teams-antrag-model.js';
import { getAntrag, setAntragStatus } from './teams-antrag-store.js';
import { LIST_TITLES } from './teams-antrag-schema.js';
import {
    loadTeamsAntragSpSettings,
    resolveTeamsAntragSiteUrl
} from './teams-antrag-settings.js';

function graphApi() {
    return typeof window !== 'undefined' ? window.ms365GraphUnifiedGroups : null;
}

function spoGraphApi() {
    return typeof window !== 'undefined' ? window.ms365SpoGraph : null;
}

const SPO_SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Sites.ReadWrite.All'
];

async function spoToken() {
    const api = spoGraphApi();
    if (!api || typeof api.getGraphToken !== 'function') {
        throw new Error('SharePoint-Graph-Hilfen nicht geladen (spo-graph-shared).');
    }
    return api.getGraphToken(SPO_SCOPES);
}

async function graphJson(method, pathOrUrl, token, body) {
    return sharedGraphJson(method, pathOrUrl, token, body, undefined, { version: 'v1.0' });
}

function fieldStr(fields, key) {
    const v = fields && fields[key];
    return v == null ? '' : String(v).trim();
}

async function findListByTitle(token, siteId, listTitle) {
    const api = spoGraphApi();
    const title = String(listTitle || '').trim();
    const path =
        api.graphPathSite(siteId) +
        '/lists?$filter=' +
        encodeURIComponent("displayName eq '" + title.replace(/'/g, "''") + "'") +
        '&$select=id,displayName,webUrl';
    const data = await graphJson('GET', path, token);
    return ((data && data.value) || [])[0] || null;
}

async function fetchAllItems(token, siteId, listId) {
    const api = spoGraphApi();
    let path =
        api.graphPathSite(siteId) +
        '/lists/' +
        encodeURIComponent(listId) +
        '/items?$expand=fields&$top=100';
    const out = [];
    while (path) {
        const data = await graphJson('GET', path, token);
        const rows = (data && data.value) || [];
        out.push(...rows);
        path = data && data['@odata.nextLink'] ? data['@odata.nextLink'] : '';
    }
    return out;
}

export function mapTeamsAntragFromItem(item) {
    const f = (item && item.fields) || {};
    return normalizeAntrag({
        id: fieldStr(f, 'AntragId') || (item && item.id != null ? 'spo-' + item.id : ''),
        title: fieldStr(f, 'Title'),
        zweck: fieldStr(f, 'Zweck'),
        art: fieldStr(f, 'Art'),
        namensvorschlag: fieldStr(f, 'Namensvorschlag'),
        besitzerMails: fieldStr(f, 'BesitzerMails'),
        mitgliederMails: fieldStr(f, 'MitgliederMails'),
        schuljahr: fieldStr(f, 'Schuljahr'),
        status: fieldStr(f, 'Status'),
        antragstellerEmail: fieldStr(f, 'AntragstellerEmail'),
        antragstellerName: fieldStr(f, 'AntragstellerName'),
        finalDisplayName: fieldStr(f, 'FinalDisplayName'),
        finalMailNickname: fieldStr(f, 'FinalMailNickname'),
        teamId: fieldStr(f, 'TeamId'),
        teamWebUrl: fieldStr(f, 'TeamWebUrl'),
        ablehnungsgrund: fieldStr(f, 'Ablehnungsgrund'),
        notizIt: fieldStr(f, 'NotizIt'),
        quelle: fieldStr(f, 'Quelle') || 'ui',
        spoItemId: item && item.id != null ? String(item.id) : '',
        createdAt: fieldStr(f, 'CreatedAt') || (item && item.createdDateTime) || '',
        updatedAt: fieldStr(f, 'UpdatedAt') || (item && item.lastModifiedDateTime) || '',
        genehmigtAt: fieldStr(f, 'GenehmigtAt'),
        angelegtAt: fieldStr(f, 'AngelegtAt'),
        lastError: fieldStr(f, 'LastError')
    });
}

export function mapTeamsAntragToFields(antrag) {
    const a = normalizeAntrag(antrag);
    const fields = {
        Title: a.title || 'Teams-Antrag',
        AntragId: a.id,
        Zweck: a.zweck,
        Art: a.art,
        Namensvorschlag: a.namensvorschlag,
        BesitzerMails: a.besitzerMails,
        MitgliederMails: a.mitgliederMails,
        Schuljahr: a.schuljahr,
        Status: a.status,
        AntragstellerEmail: a.antragstellerEmail,
        AntragstellerName: a.antragstellerName,
        FinalDisplayName: a.finalDisplayName,
        FinalMailNickname: a.finalMailNickname,
        TeamId: a.teamId,
        TeamWebUrl: a.teamWebUrl,
        Ablehnungsgrund: a.ablehnungsgrund,
        NotizIt: a.notizIt,
        Quelle: a.quelle,
        CreatedAt: a.createdAt,
        UpdatedAt: a.updatedAt,
        GenehmigtAt: a.genehmigtAt,
        AngelegtAt: a.angelegtAt,
        LastError: a.lastError
    };
    Object.keys(fields).forEach((key) => {
        if (fields[key] === '' || fields[key] == null) delete fields[key];
    });
    fields.Title = a.title || 'Teams-Antrag';
    if (a.id) fields.AntragId = a.id;
    return fields;
}

export async function resolveTeamsAntragContext(webUrl) {
    const settings = loadTeamsAntragSpSettings();
    const url =
        String(webUrl || settings.siteUrl || resolveTeamsAntragSiteUrl() || '').trim();
    if (!url) {
        throw new Error(
            'Keine SharePoint-Site hinterlegt. Bitte Listen-Assistent oder System nutzen.'
        );
    }
    const listTitle = settings.listAntraege || LIST_TITLES.antraege;
    const token = await spoToken();
    const api = spoGraphApi();
    const site = await api.resolveSiteFromWebUrl(token, url);
    const siteId = site && site.id ? String(site.id) : '';
    if (!siteId) throw new Error('Site-ID fehlt.');
    const list = await findListByTitle(token, siteId, listTitle);
    if (!list) {
        throw new Error(
            'Liste „' + listTitle + '“ fehlt. Bitte zuerst unter „Listen einrichten“ anlegen.'
        );
    }
    return {
        webUrl: url,
        siteId,
        siteName: site.displayName || '',
        list: {
            id: String(list.id),
            webUrl: list.webUrl || '',
            title: list.displayName || listTitle
        }
    };
}

export async function loadAllTeamsAntraege(opts = {}) {
    const ctx = await resolveTeamsAntragContext(opts.webUrl);
    const token = await spoToken();
    const rows = await fetchAllItems(token, ctx.siteId, ctx.list.id);
    return { ctx, items: rows.map(mapTeamsAntragFromItem) };
}

export async function createTeamsAntragItem(ctx, antrag) {
    const token = await spoToken();
    const api = spoGraphApi();
    const path =
        api.graphPathSite(ctx.siteId) +
        '/lists/' +
        encodeURIComponent(ctx.list.id) +
        '/items';
    let fields = mapTeamsAntragToFields(antrag);
    let created;
    try {
        created = await graphJson('POST', path, token, { fields });
    } catch (e) {
        const msg = String((e && e.message) || e || '');
        if (/GenehmigtAt|AngelegtAt|LastError|CreatedAt|UpdatedAt/i.test(msg)) {
            fields = mapTeamsAntragToFields(antrag);
            for (const key of [
                'GenehmigtAt',
                'AngelegtAt',
                'LastError',
                'CreatedAt',
                'UpdatedAt'
            ]) {
                delete fields[key];
            }
            created = await graphJson('POST', path, token, { fields });
        } else {
            throw e;
        }
    }
    const mapped = mapTeamsAntragFromItem(created);
    const local = normalizeAntrag(antrag);
    return {
        ...local,
        ...mapped,
        id: local.id || mapped.id,
        spoItemId: mapped.spoItemId || local.spoItemId
    };
}

export async function updateTeamsAntragItem(ctx, antrag) {
    const spoId = String(antrag.spoItemId || '').trim();
    if (!spoId) throw new Error('spoItemId fehlt – Antrag noch nicht in SharePoint.');
    const token = await spoToken();
    const api = spoGraphApi();
    const path =
        api.graphPathSite(ctx.siteId) +
        '/lists/' +
        encodeURIComponent(ctx.list.id) +
        '/items/' +
        encodeURIComponent(spoId) +
        '/fields';
    let fields = mapTeamsAntragToFields(antrag);
    try {
        await graphJson('PATCH', path, token, fields);
    } catch (e) {
        const msg = String((e && e.message) || e || '');
        if (/GenehmigtAt|AngelegtAt|LastError|CreatedAt|UpdatedAt/i.test(msg)) {
            for (const key of [
                'GenehmigtAt',
                'AngelegtAt',
                'LastError',
                'CreatedAt',
                'UpdatedAt'
            ]) {
                delete fields[key];
            }
            await graphJson('PATCH', path, token, fields);
        } else {
            throw e;
        }
    }
    return { ...normalizeAntrag(antrag), spoItemId: spoId };
}

export async function deleteTeamsAntragItem(ctx, antragOrSpoId) {
    const spoId =
        typeof antragOrSpoId === 'object'
            ? String((antragOrSpoId && antragOrSpoId.spoItemId) || '').trim()
            : String(antragOrSpoId || '').trim();
    if (!spoId) return { ok: true, skipped: true };
    const token = await spoToken();
    const api = spoGraphApi();
    const path =
        api.graphPathSite(ctx.siteId) +
        '/lists/' +
        encodeURIComponent(ctx.list.id) +
        '/items/' +
        encodeURIComponent(spoId);
    await graphJson('DELETE', path, token);
    return { ok: true, skipped: false };
}

/**
 * @param {string[]} scopes
 */
async function getToken(scopes) {
    const G = graphApi();
    if (!G || typeof G.getGraphToken !== 'function') {
        throw new Error('Graph-Modul nicht geladen.');
    }
    return G.getGraphToken(scopes);
}

/**
 * @param {string} token
 * @param {string} email
 */
async function resolveUserId(token, email) {
    const G = graphApi();
    const em = String(email || '')
        .trim()
        .toLowerCase();
    if (!em) return '';
    if (typeof G.resolveUserIdByEmail === 'function') {
        return (await G.resolveUserIdByEmail(token, em)) || '';
    }
    try {
        const data = await sharedGraphJson(
            'GET',
            "/users?$filter=mail eq '" +
                em.replace(/'/g, "''") +
                "' or userPrincipalName eq '" +
                em.replace(/'/g, "''") +
                "'&$select=id&$top=1",
            token,
            undefined
        );
        const u = data && data.value && data.value[0];
        return u && u.id ? String(u.id) : '';
    } catch {
        return '';
    }
}

/**
 * @param {string} token
 * @param {string} groupId
 * @param {string} userId
 * @param {'owner'|'member'} role
 */
async function addMember(token, groupId, userId, role) {
    const G = graphApi();
    if (!userId || !groupId) return;
    const path =
        role === 'owner'
            ? '/groups/' + encodeURIComponent(groupId) + '/owners/$ref'
            : '/groups/' + encodeURIComponent(groupId) + '/members/$ref';
    try {
        await sharedGraphJson('POST', path, token, {
            '@odata.id': 'https://graph.microsoft.com/v1.0/directoryObjects/' + userId
        });
    } catch (e) {
        const msg = e && e.message ? String(e.message) : String(e || '');
        if (/already exist|AlreadyExists|added object references/i.test(msg)) return;
        throw e;
    }
}

export function formatTeamsAntragGraphError(error) {
    const msg = String((error && error.message) || error || 'Unbekannter Fehler');
    if (/403|Forbidden|Authorization_RequestDenied|AccessDenied/i.test(msg)) {
        return 'Die Microsoft-365-Berechtigung für die Anlage fehlt. Bitte Freigabe/Consent durch die Schul-IT prüfen.';
    }
    if (/404|NotFound|ItemNotFound|ResourceNotFound|Failed to execute MS Graph backend request/i.test(msg)) {
        return 'Die neue Gruppe ist in Microsoft Graph noch nicht vollständig sichtbar. Bitte die Anlage in einigen Minuten erneut versuchen; die Gruppe/Team-IDs können dabei weiter bestehen.';
    }
    if (/409|Conflict|already exist|already provisioned/i.test(msg)) {
        return 'Die Gruppe oder das Team ist bereits angelegt. Bitte den Antrag aktualisieren oder die Anlage über „Alle Anträge“ nachprüfen.';
    }
    if (/429|TooManyRequests/i.test(msg)) {
        return 'Microsoft Graph ist aktuell ausgelastet. Bitte kurz warten und die Anlage erneut versuchen.';
    }
    return msg.length > 500 ? msg.slice(0, 500) + ' …' : msg;
}

/**
 * Genehmigen und Team anlegen.
 * @param {string} antragId
 * @param {{ onLog?: (msg: string) => void }} [opts]
 */
export async function approveAndCreateTeam(antragId, opts) {
    const log = (msg) => {
        if (opts && typeof opts.onLog === 'function') opts.onLog(msg);
    };
    const statusChanged = async (item) => {
        if (opts && typeof opts.onStatus === 'function') {
            await opts.onStatus(item);
        }
    };
    const antrag = getAntrag(antragId);
    if (!antrag) throw new Error('Antrag nicht gefunden.');
    const plan = buildProvisionPlan(antrag);
    if (!plan.ok) throw new Error(plan.issues.join(', '));

    const approved = setAntragStatus(antragId, STATUS.GENEHMIGT, {
        finalDisplayName: plan.displayName,
        finalMailNickname: plan.mailNickname,
        lastError: ''
    });
    if (approved.item) await statusChanged(approved.item);

    const G = graphApi();
    if (!G) throw new Error('Graph-Modul nicht geladen.');

    const scopes = [
        'https://graph.microsoft.com/User.Read',
        'https://graph.microsoft.com/Group.ReadWrite.All',
        'https://graph.microsoft.com/Team.Create',
        'https://graph.microsoft.com/Directory.Read.All'
    ];

    try {
        log('Token …');
        const token = await getToken(scopes);
        let gid = String(antrag.teamId || '').trim();
        if (gid) {
            log('Bestehende Gruppe verwenden: ' + gid);
        } else {
            let existing = [];
            try {
                existing = await G.searchUnifiedGroups(token, plan.displayName);
            } catch {
                existing = [];
            }
            const exact = (existing || []).find((group) =>
                String(group.displayName || '').trim().toLowerCase() ===
                    plan.displayName.trim().toLowerCase() ||
                String(group.mailNickname || '').trim().toLowerCase() ===
                    plan.mailNickname.trim().toLowerCase()
            );
            if (exact && exact.id) {
                gid = String(exact.id);
                log('Bestehendes Team gefunden: ' + plan.displayName);
            } else {
                log('Gruppe anlegen: ' + plan.displayName);
                const group = await G.createUnifiedGroup(
                    token,
                    plan.displayName,
                    plan.mailNickname,
                    plan.description
                );
                gid = group && group.id ? String(group.id) : '';
            }
            if (!gid) throw new Error('Gruppe ohne ID.');
            const withGroupId = setAntragStatus(antragId, STATUS.GENEHMIGT, {
                teamId: gid,
                finalDisplayName: plan.displayName,
                finalMailNickname: plan.mailNickname,
                lastError: ''
            });
            if (withGroupId.item) await statusChanged(withGroupId.item);
        }
        log('Team provisionieren …');
        await G.provisionTeamForGroup(token, gid);

        for (const em of plan.ownerEmails) {
            const uid = await resolveUserId(token, em);
            if (uid) {
                log('Besitzer: ' + em);
                await addMember(token, gid, uid, 'owner');
            }
        }
        for (const em of plan.memberEmails) {
            const uid = await resolveUserId(token, em);
            if (uid) {
                log('Mitglied: ' + em);
                await addMember(token, gid, uid, 'member');
            }
        }

        let webUrl = '';
        try {
            const team = await sharedGraphJson(
                'GET',
                '/teams/' + encodeURIComponent(gid) + '?$select=id,webUrl',
                token,
                undefined
            );
            webUrl = team && team.webUrl ? String(team.webUrl) : '';
        } catch {
            webUrl = '';
        }

        const provisioned = setAntragStatus(antragId, STATUS.ANGELEGT, {
            teamId: gid,
            teamWebUrl: webUrl,
            finalDisplayName: plan.displayName,
            finalMailNickname: plan.mailNickname,
            lastError: ''
        });
        if (provisioned.item) await statusChanged(provisioned.item);
        return provisioned;
    } catch (e) {
        const msg = formatTeamsAntragGraphError(e);
        const failed = setAntragStatus(antragId, STATUS.ANLAGE_FEHLGESCHLAGEN, { lastError: msg });
        if (failed.item) await statusChanged(failed.item);
        throw new Error(msg);
    }
}

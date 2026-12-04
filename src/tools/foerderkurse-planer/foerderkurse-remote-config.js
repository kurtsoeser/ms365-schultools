/**
 * Förderkurse-Rollen-Config mandantenweit auf der SharePoint-Site
 * (Site Assets / Standard-Bibliothek), analog Freistellung.
 */
import {
    normalizeFkPermissionsConfig,
    loadFkPermissionsConfig,
    saveFkPermissionsConfig,
    loadEffectiveFkPermissionsConfig,
    withKoordinatorAsAdmin,
    fkAudienceHasGrant
} from './foerderkurse-permissions-ui.js';
import {
    loadSetupCfg,
    persistSetupCfg,
    loadKoordinatorEmails,
    loadSavedSiteUrl
} from './foerderkurse-planer-state.js';
import { LIST_TITLE_DEFAULT } from './foerderkurse-planer-schema.js';

export const FK_REMOTE_CONFIG_REL_PATH = 'ms365/foerderkurse-role-config.json';
export const FK_REMOTE_CONFIG_VERSION = 1;
export const FK_LIST_DESCRIPTION_MARKER = 'MS365_FK_ROLES:';

const SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Sites.ReadWrite.All'
];

const SCOPES_READ = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Sites.Read.All'
];

function G() {
    const api = typeof window !== 'undefined' ? window.ms365SpoGraph : null;
    if (!api) throw new Error('SharePoint-Graph-Hilfen nicht geladen (spo-graph-shared).');
    return api;
}

function encodeDriveRootPath(relativePath) {
    const parts = String(relativePath || '')
        .replace(/^\/+/, '')
        .split('/')
        .filter(Boolean);
    if (!parts.length) return 'root:';
    return 'root:/' + parts.map((p) => encodeURIComponent(p)).join('/') + ':';
}

function compactUsers(users) {
    return (Array.isArray(users) ? users : [])
        .map((u) => ({
            id: String((u && u.id) || ''),
            mail: String((u && (u.mail || u.email)) || '')
                .trim()
                .toLowerCase(),
            displayName: String((u && (u.displayName || u.name)) || '').trim()
        }))
        .filter((u) => u.mail.includes('@') || u.id);
}

/**
 * @param {ReturnType<typeof normalizeFkPermissionsConfig>} perms
 * @param {{ emailKoordinator?: string, listId?: string, listName?: string, siteUrl?: string }} [meta]
 */
export function buildFkRemotePayload(perms, meta) {
    const c = normalizeFkPermissionsConfig(perms || {});
    const m = meta || {};
    const koords = [];
    const fromMeta = String(m.emailKoordinator || '')
        .trim()
        .toLowerCase();
    if (fromMeta.includes('@')) koords.push(fromMeta);
    loadKoordinatorEmails().forEach((e) => {
        if (e && !koords.includes(e)) koords.push(e);
    });
    return {
        version: FK_REMOTE_CONFIG_VERSION,
        updatedAt: new Date().toISOString(),
        siteUrl: String(m.siteUrl || '').trim().replace(/\/$/, ''),
        listId: String(m.listId || '').trim(),
        listName: String(m.listName || LIST_TITLE_DEFAULT).trim() || LIST_TITLE_DEFAULT,
        emailKoordinator: koords[0] || '',
        koordinatorEmails: koords,
        adminGroups: c.adminGroups,
        leserGroups: c.leserGroups,
        einreicherGroups: c.einreicherGroups,
        adminUsers: compactUsers(c.adminUsers),
        leserUsers: compactUsers(c.leserUsers),
        einreicherUsers: compactUsers(c.einreicherUsers),
        skipPerms: !!c.skipPerms
    };
}

export function remotePayloadToFkLocal(raw) {
    if (!raw || typeof raw !== 'object') {
        return { perms: normalizeFkPermissionsConfig({}), setup: {} };
    }
    const perms = normalizeFkPermissionsConfig(raw);
    const koords = [];
    const primary = String(raw.emailKoordinator || '')
        .trim()
        .toLowerCase();
    if (primary.includes('@')) koords.push(primary);
    (Array.isArray(raw.koordinatorEmails) ? raw.koordinatorEmails : []).forEach((e) => {
        const m = String(e || '')
            .trim()
            .toLowerCase();
        if (m.includes('@') && !koords.includes(m)) koords.push(m);
    });
    return {
        perms,
        setup: {
            emailKoordinator: koords.join(';'),
            siteUrl: String(raw.siteUrl || '')
                .trim()
                .replace(/\/$/, ''),
            listId: String(raw.listId || '').trim(),
            listName: String(raw.listName || '').trim()
        }
    };
}

async function resolveSite(tok, siteWebUrl) {
    const site = await G().resolveSiteFromWebUrl(tok, siteWebUrl);
    if (!site || !site.id) throw new Error('SharePoint-Site nicht gefunden.');
    return site;
}

async function resolveConfigDrive(tok, siteWebUrl) {
    const site = await resolveSite(tok, siteWebUrl);
    const siteId = site.id;
    try {
        const filter = encodeURIComponent("displayName eq 'Site Assets'");
        const lists = await G().graphJson(
            'GET',
            G().graphPathSite(siteId) + '/lists?$filter=' + filter + '&$select=id,displayName',
            tok,
            undefined,
            'v1.0'
        );
        const sa = (lists && lists.value && lists.value[0]) || null;
        if (sa && sa.id) {
            const drive = await G().graphJson(
                'GET',
                G().graphPathSite(siteId) +
                    '/lists/' +
                    encodeURIComponent(sa.id) +
                    '/drive?$select=id',
                tok,
                undefined,
                'v1.0'
            );
            if (drive && drive.id) {
                return { siteId, driveId: drive.id, driveLabel: 'Site Assets' };
            }
        }
    } catch {
        /* fallback */
    }
    const drive = await G().graphJson(
        'GET',
        G().graphPathSite(siteId) + '/drive?$select=id',
        tok,
        undefined,
        'v1.0'
    );
    if (!drive || !drive.id) throw new Error('Dokumentbibliothek der Site nicht gefunden.');
    return { siteId, driveId: drive.id, driveLabel: 'Standard-Bibliothek' };
}

async function fetchJsonFromDrive(driveId, relPath, tok) {
    const enc = encodeDriveRootPath(relPath);
    const getUrl =
        G().graphBase('v1.0') + '/drives/' + encodeURIComponent(driveId) + '/' + enc + '/content';
    const res = await fetch(getUrl, {
        method: 'GET',
        headers: { Authorization: 'Bearer ' + tok }
    });
    if (res.status === 404) return null;
    if (!res.ok) {
        const text = await res.text();
        throw new Error('Förderkurse-Rollenconfig von SharePoint: ' + (text || res.status));
    }
    return JSON.parse(await res.text());
}

function fkRemoteHasData(raw) {
    if (!raw || typeof raw !== 'object') return false;
    const c = normalizeFkPermissionsConfig(raw);
    const koord = String(raw.emailKoordinator || '').includes('@');
    return (
        koord ||
        fkAudienceHasGrant(c, 'admin') ||
        fkAudienceHasGrant(c, 'leser') ||
        fkAudienceHasGrant(c, 'einreicher')
    );
}

/**
 * IT: Rollen-Config auf die Site legen (damit Koordination/Vollzugriff auf jedem Gerät greift).
 * @param {string} siteWebUrl
 * @param {object} [opts]
 */
export async function publishFkRoleConfigToSite(siteWebUrl, opts) {
    const url = String(siteWebUrl || '')
        .trim()
        .replace(/\/$/, '');
    if (!url) return { ok: false, reason: 'no-site' };
    const o = opts || {};
    let perms = normalizeFkPermissionsConfig(o.perms || loadEffectiveFkPermissionsConfig());
    const setup = loadSetupCfg();
    const emailKoordinator = String(
        o.emailKoordinator || setup.emailKoordinator || loadKoordinatorEmails()[0] || ''
    )
        .trim()
        .toLowerCase();
    if (emailKoordinator.includes('@')) {
        perms = withKoordinatorAsAdmin(perms, emailKoordinator);
    }
    if (!fkRemoteHasData({ ...perms, emailKoordinator })) {
        return { ok: false, reason: 'no-data' };
    }
    const payload = buildFkRemotePayload(perms, {
        emailKoordinator,
        listId: o.listId || setup.listId || '',
        listName: o.listName || setup.listName || LIST_TITLE_DEFAULT,
        siteUrl: url
    });
    const tok = await G().getGraphToken(SCOPES);
    const { driveId, driveLabel } = await resolveConfigDrive(tok, url);
    const enc = encodeDriveRootPath(FK_REMOTE_CONFIG_REL_PATH);
    const putUrl =
        G().graphBase('v1.0') + '/drives/' + encodeURIComponent(driveId) + '/' + enc + '/content';
    const res = await fetch(putUrl, {
        method: 'PUT',
        headers: {
            Authorization: 'Bearer ' + tok,
            'Content-Type': 'application/json; charset=utf-8'
        },
        body: JSON.stringify(payload, null, 2)
    });
    if (!res.ok) {
        const text = await res.text();
        throw new Error(
            'Förderkurse-Rollenconfig konnte nicht auf SharePoint gespeichert werden: ' + text
        );
    }

    // Kompakt in Listen-Beschreibung (lesbar mit Listen-Zugriff)
    const listId = String(payload.listId || '').trim();
    if (listId) {
        try {
            const site = await resolveSite(tok, url);
            const marker =
                FK_LIST_DESCRIPTION_MARKER +
                JSON.stringify({
                    v: FK_REMOTE_CONFIG_VERSION,
                    k: payload.emailKoordinator,
                    au: compactUsers(payload.adminUsers).map((u) => u.mail),
                    lu: compactUsers(payload.leserUsers).map((u) => u.mail),
                    ag: (payload.adminGroups || []).map((g) => g.groupId).filter(Boolean),
                    lg: (payload.leserGroups || []).map((g) => g.groupId).filter(Boolean)
                });
            await G().graphJson(
                'PATCH',
                G().graphPathSite(site.id) + '/lists/' + encodeURIComponent(listId),
                tok,
                { description: marker },
                'v1.0'
            );
        } catch {
            /* Datei reicht */
        }
    }

    return { ok: true, path: FK_REMOTE_CONFIG_REL_PATH, driveLabel };
}

/**
 * @param {string} siteWebUrl
 */
export async function fetchFkRoleConfigFromSite(siteWebUrl) {
    const url = String(siteWebUrl || '')
        .trim()
        .replace(/\/$/, '');
    if (!url) return null;
    const tok = await G().getGraphToken(SCOPES_READ);
    const { driveId } = await resolveConfigDrive(tok, url);
    return await fetchJsonFromDrive(driveId, FK_REMOTE_CONFIG_REL_PATH, tok);
}

/**
 * Remote-Config → localStorage, damit resolveFkRolesForAccount greift.
 * @param {string} [siteWebUrl]
 * @returns {Promise<{ source: string, changed: boolean }>}
 */
export async function syncFkRoleConfigFromSite(siteWebUrl) {
    const url = String(siteWebUrl || loadSavedSiteUrl() || '')
        .trim()
        .replace(/\/$/, '');
    if (!url) return { source: 'none', changed: false };
    let raw = null;
    try {
        raw = await fetchFkRoleConfigFromSite(url);
    } catch {
        raw = null;
    }
    if (!raw || !fkRemoteHasData(raw)) return { source: 'none', changed: false };
    const { perms, setup } = remotePayloadToFkLocal(raw);
    saveFkPermissionsConfig(perms);
    const prev = loadSetupCfg();
    persistSetupCfg({
        ...prev,
        emailKoordinator: setup.emailKoordinator || prev.emailKoordinator || '',
        siteUrl: setup.siteUrl || prev.siteUrl || url,
        listId: setup.listId || prev.listId || '',
        listName: setup.listName || prev.listName || LIST_TITLE_DEFAULT
    });
    return { source: 'site-file', changed: true };
}

/**
 * Wenn jemand fremde Kurszeilen sehen kann, ist er mind. Gesamtliste/Koordination.
 * @param {object} state
 * @param {{ itemOwnedByAccount: Function, itemParticipating?: Function }} helpers
 */
export function refineFkRoleFromVisibleItems(state, helpers) {
    if (!state || normalizeRoleSafe(state.role) !== 'einreicher') return state;
    const email = String(state.accountEmail || '')
        .trim()
        .toLowerCase();
    if (!email || !Array.isArray(state.items) || !state.items.length) return state;
    const ownedFn = helpers && helpers.itemOwnedByAccount;
    const partFn = helpers && helpers.itemParticipating;
    if (typeof ownedFn !== 'function') return state;
    const foreign = state.items.some((it) => {
        if (ownedFn(it, email)) return false;
        if (typeof partFn === 'function' && partFn(it, email)) return false;
        return true;
    });
    if (!foreign) return state;
    state.role = 'koordinator';
    state.planerRoles = Array.from(new Set([...(state.planerRoles || []), 'koordinator']));
    state.planerRoleSources = Object.assign({}, state.planerRoleSources, {
        koordinator: 'spo-list-visibility'
    });
    state.roleSource = 'spo-list-visibility';
    state.roleHint = 'Koordination · Liste sichtbar (SharePoint)';
    return state;
}

function normalizeRoleSafe(role) {
    const s = String(role || '').toLowerCase();
    if (s === 'koordinator' || s === 'trainingslehrer' || s === 'admin' || s === 'einreicher') {
        return s;
    }
    return 'einreicher';
}

export function fkRemoteConfigPathHint() {
    return 'SiteAssets/' + FK_REMOTE_CONFIG_REL_PATH + ' (oder Standard-Bibliothek/ms365/…)';
}

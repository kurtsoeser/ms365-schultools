/**
 * Live-Sync Teams-Anträge ↔ SharePoint (local-first).
 * 403/Fehler wipe't lokalen Cache und Demo-Daten nicht.
 */

import {
    createTeamsAntragItem,
    deleteTeamsAntragItem,
    loadAllTeamsAntraege,
    resolveTeamsAntragContext,
    updateTeamsAntragItem
} from './teams-antrag-graph.js';
import {
    resolveTeamsAntragSiteUrl
} from './teams-antrag-settings.js';
import { loadState, saveState, upsertAntrag } from './teams-antrag-store.js';

export const PENDING_PUSH_KEY = 'ms365-teams-antrag-pending-v1';

/** @type {{
 *   ok: boolean,
 *   source: 'live'|'local'|'demo'|'none',
 *   error: string,
 *   siteUrl: string,
 *   listTitle: string,
 *   lastPullAt: string,
 *   connected: boolean,
 *   itemCount: number
 * }} */
let syncMeta = {
    ok: false,
    source: 'none',
    error: '',
    siteUrl: '',
    listTitle: '',
    lastPullAt: '',
    connected: false,
    itemCount: 0
};

/** @type {object|null} */
let cachedCtx = null;

export function getTeamsAntragSyncMeta() {
    return { ...syncMeta };
}

function storage() {
    if (typeof localStorage === 'undefined') return null;
    return localStorage;
}

export function loadPendingTeamsAntragIds() {
    const ls = storage();
    if (!ls) return [];
    try {
        const raw = ls.getItem(PENDING_PUSH_KEY);
        const ids = raw ? JSON.parse(raw) : [];
        return Array.isArray(ids)
            ? Array.from(new Set(ids.map((id) => String(id || '').trim()).filter(Boolean)))
            : [];
    } catch {
        return [];
    }
}

function savePendingTeamsAntragIds(ids) {
    const ls = storage();
    const unique = Array.from(new Set((ids || []).map((id) => String(id || '').trim()).filter(Boolean)));
    if (ls) ls.setItem(PENDING_PUSH_KEY, JSON.stringify(unique));
    return unique;
}

export function queueTeamsAntragPush(antrag) {
    const id = String((antrag && antrag.id) || '').trim();
    if (!id) return [];
    return savePendingTeamsAntragIds(loadPendingTeamsAntragIds().concat(id));
}

export function removeTeamsAntragFromPushQueue(antragOrId) {
    const id = String(
        typeof antragOrId === 'object'
            ? ((antragOrId && antragOrId.id) || '')
            : (antragOrId || '')
    ).trim();
    return savePendingTeamsAntragIds(
        loadPendingTeamsAntragIds().filter((pendingId) => pendingId !== id)
    );
}

export function getTeamsAntragPendingCount() {
    return loadPendingTeamsAntragIds().length;
}

export function isTeamsAntragAccessDeniedError(err) {
    const msg = String((err && err.message) || err || '');
    return /403|Forbidden|Zugriff verweigert|accessDenied|Authorization_RequestDenied/i.test(msg);
}

function setMeta(partial) {
    syncMeta = { ...syncMeta, ...partial };
    return getTeamsAntragSyncMeta();
}

export function mergeTeamsAntragStates(localState, liveItems) {
    const local = localState && Array.isArray(localState.antraege) ? localState.antraege : [];
    const live = Array.isArray(liveItems) ? liveItems.filter((a) => a && (a.title || a.id)) : [];
    const unsyncedLocal = local.filter((a) =>
        a &&
        String(a.quelle || '') !== 'demo' &&
        !String(a.spoItemId || '').trim()
    );
    const remoteIds = new Set(live.map((a) => String(a.id || '').trim()).filter(Boolean));
    const unsyncedOnly = unsyncedLocal.filter((a) =>
        !remoteIds.has(String(a.id || '').trim())
    );
    const merged = live.map((remote) => {
        const localItem = local.find((a) =>
            String(a.id || '').trim() === String(remote.id || '').trim()
        );
        if (!localItem) return remote;
        return { ...localItem, ...remote, spoItemId: remote.spoItemId || localItem.spoItemId };
    }).concat(unsyncedOnly);
    return merged;
}

export async function ensureTeamsAntragContext(opts = {}) {
    if (cachedCtx && !opts.force) return cachedCtx;
    const siteUrl = resolveTeamsAntragSiteUrl();
    if (!siteUrl) {
        cachedCtx = null;
        setMeta({
            ok: false,
            connected: false,
            source: syncMeta.source === 'demo' ? 'demo' : 'none',
            error: 'Keine Site-URL – Listen-Assistent oder System nutzen.',
            siteUrl: ''
        });
        return null;
    }
    cachedCtx = await resolveTeamsAntragContext(siteUrl);
    setMeta({
        siteUrl: cachedCtx.webUrl,
        listTitle: (cachedCtx.list && cachedCtx.list.title) || '',
        connected: true
    });
    return cachedCtx;
}

export async function pullTeamsAntraegeFromSharePoint() {
    const siteUrl = resolveTeamsAntragSiteUrl();
    if (!siteUrl) {
        const state = loadState();
        const demo = (state.antraege || []).length > 0 &&
            (state.antraege || []).every((a) => String(a.quelle || '') === 'demo');
        setMeta({
            ok: demo,
            connected: false,
            source: demo ? 'demo' : (state.antraege || []).length ? 'local' : 'none',
            error: 'Keine Site-URL hinterlegt.',
            siteUrl: '',
            itemCount: 0
        });
        return { ok: false, state, meta: getTeamsAntragSyncMeta() };
    }

    try {
        const { ctx, items } = await loadAllTeamsAntraege({ webUrl: siteUrl });
        cachedCtx = ctx;
        const live = (items || []).filter((a) => a && (a.title || a.id));
        const localState = loadState();
        const merged = mergeTeamsAntragStates(localState, live);
        const next = saveState({ antraege: merged, updatedAt: new Date().toISOString() });
        setMeta({
            ok: true,
            connected: true,
            source: 'live',
            error: '',
            siteUrl: ctx.webUrl,
            listTitle: (ctx.list && ctx.list.title) || '',
            lastPullAt: new Date().toISOString(),
            itemCount: live.length
        });
        return { ok: true, state: next, meta: getTeamsAntragSyncMeta() };
    } catch (e) {
        const denied = isTeamsAntragAccessDeniedError(e);
        const msg = String((e && e.message) || e || 'SharePoint nicht erreichbar.');
        const state = loadState();
        const demo = (state.antraege || []).length > 0 &&
            (state.antraege || []).every((a) => String(a.quelle || '') === 'demo');
        setMeta({
            ok: false,
            connected: false,
            source: demo ? 'demo' : (state.antraege || []).length ? 'local' : 'none',
            error: denied ? '' : msg,
            siteUrl,
            lastPullAt: '',
            itemCount: 0
        });
        return {
            ok: false,
            state,
            meta: getTeamsAntragSyncMeta(),
            softError: denied
                ? 'Kein SharePoint-Zugriff – lokal weiterarbeiten.'
                : msg
        };
    }
}

export async function pushTeamsAntrag(antrag) {
    if (!antrag || String(antrag.quelle || '') === 'demo') {
        return { ok: true, skipped: true, item: antrag };
    }
    try {
        const ctx = await ensureTeamsAntragContext();
        if (!ctx) {
            queueTeamsAntragPush(antrag);
            return {
                ok: false,
                item: antrag,
                error: 'Keine SharePoint-Site – nur lokal gespeichert.'
            };
        }
        const remote = antrag.spoItemId
            ? await updateTeamsAntragItem(ctx, antrag)
            : await createTeamsAntragItem(ctx, antrag);
        const merged = {
            ...antrag,
            ...remote,
            id: antrag.id || remote.id,
            spoItemId: remote.spoItemId || antrag.spoItemId
        };
        const res = upsertAntrag(merged);
        setMeta({
            ok: true,
            connected: true,
            source: 'live',
            error: '',
            siteUrl: ctx.webUrl,
            listTitle: (ctx.list && ctx.list.title) || ''
        });
        removeTeamsAntragFromPushQueue(antrag);
        return { ok: true, item: res.item || merged, state: res.state };
    } catch (e) {
        const denied = isTeamsAntragAccessDeniedError(e);
        const msg = String((e && e.message) || e || '');
        queueTeamsAntragPush(antrag);
        setMeta({
            ok: false,
            connected: !denied,
            source: 'local',
            error: denied ? '' : msg
        });
        return {
            ok: false,
            item: antrag,
            error: denied
                ? 'Kein Schreibzugriff auf SharePoint – lokal gespeichert.'
                : msg
        };
    }
}

export async function deleteTeamsAntrag(antrag) {
    if (!antrag || !String(antrag.spoItemId || '').trim()) {
        removeTeamsAntragFromPushQueue(antrag);
        return { ok: true, skipped: true };
    }
    try {
        const ctx = await ensureTeamsAntragContext();
        if (!ctx) return { ok: false, error: 'Keine SharePoint-Site.' };
        await deleteTeamsAntragItem(ctx, antrag);
        removeTeamsAntragFromPushQueue(antrag);
        return { ok: true, skipped: false };
    } catch (e) {
        return {
            ok: false,
            error: String((e && e.message) || e || 'SharePoint-Löschung fehlgeschlagen.')
        };
    }
}

export async function flushPendingTeamsAntragPushes() {
    const ids = loadPendingTeamsAntragIds();
    if (!ids.length) return { ok: true, pushed: 0, failed: 0 };
    const state = loadState();
    let pushed = 0;
    let failed = 0;
    for (const id of ids) {
        const antrag = (state.antraege || []).find((item) =>
            String(item.id || '').trim() === id
        );
        if (!antrag) {
            removeTeamsAntragFromPushQueue(id);
            continue;
        }
        const result = await pushTeamsAntrag(antrag);
        if (result.ok && !result.skipped) pushed++;
        else if (!result.skipped) failed++;
    }
    return { ok: failed === 0, pushed, failed };
}

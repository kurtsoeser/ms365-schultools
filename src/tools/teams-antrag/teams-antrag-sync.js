/**
 * Live-Sync Teams-Anträge ↔ SharePoint (local-first).
 * 403/Fehler wipe't lokalen Cache und Demo-Daten nicht.
 */

import {
    createTeamsAntragItem,
    loadAllTeamsAntraege,
    resolveTeamsAntragContext,
    updateTeamsAntragItem
} from './teams-antrag-graph.js';
import {
    resolveTeamsAntragSiteUrl
} from './teams-antrag-settings.js';
import { loadState, saveState, upsertAntrag } from './teams-antrag-store.js';

/** @type {{
 *   ok: boolean,
 *   source: 'live'|'local'|'demo'|'none',
 *   error: string,
 *   siteUrl: string,
 *   listTitle: string,
 *   lastPullAt: string,
 *   connected: boolean
 * }} */
let syncMeta = {
    ok: false,
    source: 'none',
    error: '',
    siteUrl: '',
    listTitle: '',
    lastPullAt: '',
    connected: false
};

/** @type {object|null} */
let cachedCtx = null;

export function getTeamsAntragSyncMeta() {
    return { ...syncMeta };
}

export function isTeamsAntragAccessDeniedError(err) {
    const msg = String((err && err.message) || err || '');
    return /403|Forbidden|Zugriff verweigert|accessDenied|Authorization_RequestDenied/i.test(msg);
}

function setMeta(partial) {
    syncMeta = { ...syncMeta, ...partial };
    return getTeamsAntragSyncMeta();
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
            siteUrl: ''
        });
        return { ok: false, state, meta: getTeamsAntragSyncMeta() };
    }

    try {
        const { ctx, items } = await loadAllTeamsAntraege({ webUrl: siteUrl });
        cachedCtx = ctx;
        const live = (items || []).filter((a) => a && (a.title || a.id));
        const localState = loadState();
        const unsyncedLocal = (localState.antraege || []).filter((a) =>
            a &&
            String(a.quelle || '') !== 'demo' &&
            !String(a.spoItemId || '').trim()
        );
        const remoteIds = new Set(live.map((a) => String(a.id || '').trim()).filter(Boolean));
        const unsyncedOnly = unsyncedLocal.filter((a) =>
            !remoteIds.has(String(a.id || '').trim())
        );
        const merged = live
            .map((remote) => {
                const local = (localState.antraege || []).find((a) =>
                    String(a.id || '').trim() === String(remote.id || '').trim()
                );
                if (!local) return remote;
                const remoteUpdated = Date.parse(remote.updatedAt || '') || 0;
                const localUpdated = Date.parse(local.updatedAt || '') || 0;
                return localUpdated >= remoteUpdated
                    ? { ...remote, ...local, spoItemId: remote.spoItemId || local.spoItemId }
                    : remote;
            })
            .concat(unsyncedOnly);
        const next = saveState({ antraege: merged, updatedAt: new Date().toISOString() });
        setMeta({
            ok: true,
            connected: true,
            source: 'live',
            error: '',
            siteUrl: ctx.webUrl,
            listTitle: (ctx.list && ctx.list.title) || '',
            lastPullAt: new Date().toISOString()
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
            lastPullAt: ''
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
        return { ok: true, item: res.item || merged, state: res.state };
    } catch (e) {
        const denied = isTeamsAntragAccessDeniedError(e);
        const msg = String((e && e.message) || e || '');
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

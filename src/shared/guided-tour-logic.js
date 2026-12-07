/**
 * Guided Tours – Persistenz, Audience-/Seiten-Filter, What’s-new (ohne DOM).
 */

/** @typedef {'lehrer'|'schueler'|'it'|'all'} GuidedTourAudience */
/** @typedef {'idle'|'running'|'done'|'skipped'} GuidedTourPhase */

export const GUIDED_TOUR_PROGRESS_PREFIX = 'ms365-guide-';

/**
 * @param {unknown} raw
 * @returns {{ v: number, phase: GuidedTourPhase, step: number, updatedAt: number }}
 */
export function normalizeGuidedTourState(raw) {
    const base = {
        v: 1,
        phase: /** @type {GuidedTourPhase} */ ('idle'),
        step: 0,
        updatedAt: 0
    };
    if (!raw || typeof raw !== 'object') return base;
    const o = /** @type {Record<string, unknown>} */ (raw);
    const phase = String(o.phase || '').trim();
    const allowed = new Set(['idle', 'running', 'done', 'skipped']);
    return {
        v: 1,
        phase: /** @type {GuidedTourPhase} */ (allowed.has(phase) ? phase : 'idle'),
        step: Math.max(0, Number(o.step) || 0),
        updatedAt: Math.max(0, Number(o.updatedAt) || 0)
    };
}

/**
 * @param {string} storageKey
 */
export function guidedTourStorageKey(storageKey) {
    const key = String(storageKey || '').trim();
    if (!key) return '';
    if (key.startsWith(GUIDED_TOUR_PROGRESS_PREFIX) || key.startsWith('ms365-')) return key;
    return GUIDED_TOUR_PROGRESS_PREFIX + key;
}

/**
 * @param {Storage | null | undefined} store
 * @param {string} storageKey
 */
export function readGuidedTourState(store, storageKey) {
    const key = guidedTourStorageKey(storageKey);
    if (!key) return normalizeGuidedTourState(null);
    try {
        if (!store || typeof store.getItem !== 'function') return normalizeGuidedTourState(null);
        const raw = store.getItem(key);
        if (!raw) return normalizeGuidedTourState(null);
        return normalizeGuidedTourState(JSON.parse(raw));
    } catch {
        return normalizeGuidedTourState(null);
    }
}

/**
 * @param {Storage | null | undefined} store
 * @param {string} storageKey
 * @param {{ phase?: GuidedTourPhase, step?: number }} patch
 */
export function patchGuidedTourState(store, storageKey, patch) {
    const key = guidedTourStorageKey(storageKey);
    const cur = readGuidedTourState(store, key);
    const next = normalizeGuidedTourState({
        ...cur,
        ...(patch || {}),
        updatedAt: Date.now()
    });
    if (!key) return next;
    try {
        if (!store || typeof store.setItem !== 'function') return next;
        store.setItem(key, JSON.stringify(next));
    } catch {
        /* ignore */
    }
    return next;
}

/**
 * @param {Storage | null | undefined} store
 * @param {string} storageKey
 */
export function resetGuidedTourState(store, storageKey) {
    const key = guidedTourStorageKey(storageKey);
    if (!key) return normalizeGuidedTourState(null);
    try {
        if (store && typeof store.removeItem === 'function') store.removeItem(key);
    } catch {
        /* ignore */
    }
    return normalizeGuidedTourState(null);
}

/**
 * @param {GuidedTourPhase | string} phase
 */
export function isGuidedTourCompleted(phase) {
    const p = String(phase || '');
    return p === 'done' || p === 'skipped';
}

/**
 * @param {{
 *   audience?: GuidedTourAudience | GuidedTourAudience[],
 *   viewer?: GuidedTourAudience | null,
 *   pages?: string[] | '*',
 *   pageId?: string,
 *   triggers?: string[],
 *   trigger?: string,
 *   force?: boolean,
 *   phase?: GuidedTourPhase
 * }} opts
 */
export function isGuidedTourEligible(opts) {
    const o = opts || {};
    if (o.force) return true;

    const viewer = /** @type {GuidedTourAudience|null} */ (o.viewer || null);
    const audiences = normalizeAudienceList(o.audience);
    const pages = o.pages;
    const pageId = String(o.pageId || '').trim();

    if (viewer) {
        if (audiences.length && !audienceMatches(audiences, viewer)) return false;
    } else if (pageId === 'dashboard' && !audiences.includes('all')) {
        // Ohne Persona keine Rollen-Portal-Touren im Menü
        return false;
    }

    if (pages && pages !== '*' && Array.isArray(pages) && pages.length && pageId) {
        if (!pages.includes(pageId) && !pages.includes('*')) return false;
    }

    if (o.trigger && Array.isArray(o.triggers) && o.triggers.length) {
        if (!o.triggers.includes(String(o.trigger))) return false;
    }

    return true;
}

/**
 * Auto-Start nur bei first-run / empty-state / whats-new, nicht wenn schon erledigt.
 * @param {{
 *   trigger?: string,
 *   phase?: GuidedTourPhase,
 *   force?: boolean,
 *   eligible?: boolean
 * }} opts
 */
export function shouldAutoStartGuidedTour(opts) {
    const o = opts || {};
    if (o.force) return true;
    if (o.eligible === false) return false;
    const trigger = String(o.trigger || '');
    if (trigger !== 'first-run' && trigger !== 'empty-state' && trigger !== 'whats-new') return false;
    if (isGuidedTourCompleted(o.phase || 'idle')) return false;
    return true;
}

/**
 * Menü: Touren für aktuelle Seite + Audience (auch wenn schon gesehen).
 * @param {{
 *   audience?: GuidedTourAudience | GuidedTourAudience[],
 *   viewer?: GuidedTourAudience | null,
 *   pages?: string[] | '*',
 *   pageId?: string,
 *   menu?: boolean
 * }} tour
 * @param {{ viewer?: GuidedTourAudience | null, pageId?: string }} ctx
 */
export function shouldListGuidedTourInMenu(tour, ctx) {
    const t = tour || {};
    if (t.menu === false) return false;
    return isGuidedTourEligible({
        audience: t.audience,
        viewer: ctx && ctx.viewer,
        pages: t.pages,
        pageId: ctx && ctx.pageId,
        trigger: 'manual',
        triggers: ['manual', 'menu', 'first-run', 'empty-state', 'whats-new', 'deeplink']
    });
}

/**
 * @param {unknown} audience
 * @returns {GuidedTourAudience[]}
 */
export function normalizeAudienceList(audience) {
    if (audience == null || audience === '') return ['all'];
    const list = Array.isArray(audience) ? audience : [audience];
    const out = [];
    for (const a of list) {
        const v = String(a || '')
            .trim()
            .toLowerCase();
        if (v === 'lehrer' || v === 'schueler' || v === 'it' || v === 'all') {
            if (!out.includes(v)) out.push(/** @type {GuidedTourAudience} */ (v));
        }
    }
    return out.length ? out : ['all'];
}

/**
 * @param {GuidedTourAudience[]} audiences
 * @param {GuidedTourAudience} viewer
 */
export function audienceMatches(audiences, viewer) {
    const list = normalizeAudienceList(audiences);
    const who = String(viewer || '')
        .trim()
        .toLowerCase();
    if (!who) return list.includes('all');
    if (list.includes('all')) return true;
    return list.includes(/** @type {GuidedTourAudience} */ (who));
}

/**
 * @param {{
 *   isLehrer?: boolean,
 *   isSchueler?: boolean,
 *   isIt?: boolean,
 *   loggedIn?: boolean
 * }} personas
 * @returns {GuidedTourAudience | null}
 */
export function viewerFromPersonas(personas) {
    const p = personas || {};
    if (!p.loggedIn) return null;
    if (p.isIt) return 'it';
    if (p.isLehrer) return 'lehrer';
    if (p.isSchueler) return 'schueler';
    return null;
}

/**
 * @param {string} pathname
 * @param {string} [href]
 */
export function detectGuidedTourPageId(pathname, href) {
    const path = String(pathname || '');
    const url = String(href || path);
    if (/freistellung-planer\.html/i.test(path) || /freistellung-planer\.html/i.test(url)) {
        return 'freistellung-planer';
    }
    if (/tenant\.html/i.test(path)) return 'tenant';
    if (/\/tools\//i.test(path)) {
        const m = path.match(/\/tools\/([^/?#]+)\.html/i);
        if (m && m[1]) return String(m[1]).toLowerCase();
        return 'tool';
    }
    if (/index\.html$/i.test(path)) return 'dashboard';
    const last = path.split('/').filter(Boolean).pop() || '';
    if (!/\.html$/i.test(last)) return 'dashboard';
    return 'other';
}

/**
 * Query `guide` / Legacy `tour` wenn id in der Registry liegt.
 * @param {URLSearchParams | { get?: (k: string) => string|null }} params
 * @param {(id: string) => boolean} hasTour
 */
export function readGuideQueryId(params, hasTour) {
    const get = (k) => {
        try {
            if (params && typeof params.get === 'function') return String(params.get(k) || '').trim();
        } catch {
            /* ignore */
        }
        return '';
    };
    const guide = get('guide');
    if (guide && (!hasTour || hasTour(guide))) return guide;
    const tour = get('tour');
    // Bekannte First-Run-Force-Parameter nicht als Guide interpretieren
    const reserved = new Set([
        'lehrer',
        'teacher',
        'portal',
        'it',
        '1',
        'first-run',
        'save',
        'first-save',
        'backup',
        'schueler',
        'student'
    ]);
    if (tour && !reserved.has(tour.toLowerCase()) && (!hasTour || hasTour(tour))) return tour;
    return '';
}

/**
 * What’s-new: optionales guideId auf Release-Notes.
 * @param {{ guideId?: string } | null | undefined} note
 * @param {(id: string) => boolean} hasTour
 */
export function guideIdFromReleaseNote(note, hasTour) {
    const id = String((note && note.guideId) || '').trim();
    if (!id) return '';
    if (hasTour && !hasTour(id)) return '';
    return id;
}

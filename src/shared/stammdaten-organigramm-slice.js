/**
 * Generischer Organigramm-Ausschnitt für Stammdaten-Canvas (Klassen / Lehrer / Schüler / …).
 */
import {
    childrenOf,
    normalizeSchulOrganigramm
} from '../tools/schul-organigramm/schul-organigramm-logic.js';

/**
 * @param {object} [layout]
 * @param {string[]|string} rootIds
 * @returns {{
 *   layout: object,
 *   keepIds: Set<string>,
 *   originalParent: Map<string, string>,
 *   rootIds: string[]
 * }}
 */
export function buildOrganigrammSubtreeSlice(layout, rootIds) {
    const base = normalizeSchulOrganigramm(layout);
    const roots = (Array.isArray(rootIds) ? rootIds : [rootIds])
        .map(function (id) {
            return String(id || '').trim();
        })
        .filter(Boolean);
    /** @type {Set<string>} */
    const keepIds = new Set();
    function walk(id) {
        const key = String(id || '');
        if (!key || keepIds.has(key)) return;
        keepIds.add(key);
        childrenOf(base, key).forEach(function (ch) {
            if (ch && ch.id) walk(ch.id);
        });
    }
    roots.forEach(function (id) {
        if (base.nodes.some(function (n) {
            return n && String(n.id) === id;
        })) {
            walk(id);
        }
    });

    /** @type {Map<string, string>} */
    const originalParent = new Map();
    const nodes = base.nodes
        .filter(function (n) {
            return n && keepIds.has(String(n.id));
        })
        .map(function (n) {
            const id = String(n.id);
            const pid = n.parentId == null || n.parentId === '' ? '' : String(n.parentId);
            originalParent.set(id, pid);
            const copy = Object.assign({}, n);
            if (pid && !keepIds.has(pid)) {
                copy.parentId = '';
            }
            return copy;
        });

    return {
        layout: {
            version: base.version || 2,
            nodes: nodes,
            view: base.view && typeof base.view === 'object' ? Object.assign({}, base.view) : {}
        },
        keepIds: keepIds,
        originalParent: originalParent,
        rootIds: roots
    };
}

/**
 * Canvas-Änderungen zurück in das volle Organigramm mergen.
 * @param {object} fullLayout
 * @param {object} sliceLayout
 * @param {{ keepIds: Set<string>, originalParent: Map<string, string> }} meta
 */
export function mergeOrganigrammSubtreeSlice(fullLayout, sliceLayout, meta) {
    const full = normalizeSchulOrganigramm(fullLayout);
    const sliceNodes = (sliceLayout && Array.isArray(sliceLayout.nodes) ? sliceLayout.nodes : []) || [];
    /** @type {Map<string, object>} */
    const sliceById = new Map();
    sliceNodes.forEach(function (n) {
        if (n && n.id) sliceById.set(String(n.id), n);
    });
    const keepIds = (meta && meta.keepIds) || new Set();
    const originalParent = (meta && meta.originalParent) || new Map();

    const nodes = full.nodes.map(function (n) {
        const id = String(n.id);
        const s = sliceById.get(id);
        if (!s) return n;
        const next = Object.assign({}, n, {
            x: s.x,
            y: s.y,
            w: s.w,
            h: s.h,
            collapsed: s.collapsed
        });
        const slicePid = s.parentId == null || s.parentId === '' ? '' : String(s.parentId);
        const origPid = originalParent.get(id) || '';
        if (slicePid && keepIds.has(slicePid)) {
            next.parentId = slicePid;
        } else if (!slicePid && origPid && !keepIds.has(origPid)) {
            next.parentId = origPid;
        } else if (slicePid) {
            next.parentId = slicePid;
        }
        if (s.label != null && String(s.label).trim()) next.label = s.label;
        return next;
    });

    sliceById.forEach(function (s, id) {
        if (
            full.nodes.some(function (n) {
                return String(n.id) === id;
            })
        ) {
            return;
        }
        nodes.push(s);
    });

    return Object.assign({}, full, {
        nodes: nodes,
        view: (sliceLayout && sliceLayout.view) || full.view || {}
    });
}

/** @type {Record<string, string[]>} */
export const STAMMDATEN_SCOPE_ORG_ROOTS = {
    klassen: ['sec_schueler'],
    schueler: ['sec_schueler'],
    eltern: ['sec_eltern'],
    lehrer: ['sec_lehrer', 'sec_klassenvorstand'],
    schulleitung: ['sec_schulleitung'],
    verwaltung: ['sec_verwaltung'],
    sga: ['sga_board'],
    schuelervertretung: ['sga_gruppe_schueler']
};

/**
 * @param {object} [settings]
 * @param {string} scopeId
 */
export function buildStammdatenScopeCanvasSlice(settings, scopeId) {
    const roots = STAMMDATEN_SCOPE_ORG_ROOTS[String(scopeId || '')] || [];
    const s = settings && typeof settings === 'object' ? settings : {};
    const slice = buildOrganigrammSubtreeSlice(s.schulOrganigramm, roots);
    return Object.assign({}, slice, { scope: String(scopeId || '') });
}

export default {
    buildOrganigrammSubtreeSlice,
    mergeOrganigrammSubtreeSlice,
    buildStammdatenScopeCanvasSlice,
    STAMMDATEN_SCOPE_ORG_ROOTS
};

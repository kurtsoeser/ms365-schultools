/**
 * Verwaltung → flache Tabellen-Abschnitte + Canvas-Layout-Ausschnitt.
 */
import {
    areaMatchesAdminStructureScope,
    buildVerwaltungStammdatenTree,
    normalizeAdminStructureScope
} from './verwaltung-stammdaten-tree.js';
import {
    childrenOf,
    listSchulOrgRoleParentAreas,
    normalizeSchulOrganigramm
} from '../tools/schul-organigramm/schul-organigramm-logic.js';

/**
 * @param {object} areaNode Baum-Knoten kind=area
 * @param {object[]} out
 * @param {string} [pathLabel]
 */
function collectSections(areaNode, out, pathLabel) {
    if (!areaNode || areaNode.kind !== 'area') return;
    const label = String(areaNode.label || areaNode.id || 'Bereich');
    const path = pathLabel ? pathLabel + ' › ' + label : label;

    /** @type {object[]} */
    const roleRows = [];
    /** @type {object[]} */
    const childAreas = [];

    (areaNode.children || []).forEach(function (ch) {
        if (!ch) return;
        if (ch.kind === 'area') {
            childAreas.push(ch);
            return;
        }
        if (ch.kind === 'role') {
            const people = (ch.children || []).filter(function (p) {
                return p && p.kind === 'person';
            });
            roleRows.push({
                kind: 'role',
                id: String(ch.id),
                code: String(ch.code || ''),
                label: String(ch.label || ch.code || 'Funktion'),
                people: people.map(function (p) {
                    return {
                        id: String(p.id),
                        name: String(p.label || ''),
                        email: String(p.email || ''),
                        sourceRoleId: String(ch.id),
                        sourceRoleCode: String(ch.code || '')
                    };
                }),
                areaId: String(areaNode.id),
                areaLabel: label
            });
            return;
        }
        if (ch.kind === 'person') {
            // Direkte Bereichsperson ohne Funktion → eigene Zeile
            roleRows.push({
                kind: 'area-person',
                id: String(ch.id),
                code: '',
                label: '—',
                people: [
                    {
                        id: String(ch.id),
                        name: String(ch.label || ''),
                        email: String(ch.email || ''),
                        sourceAreaId: String(areaNode.id)
                    }
                ],
                areaId: String(areaNode.id),
                areaLabel: label,
                personNode: ch
            });
        }
    });

    out.push({
        areaId: String(areaNode.id),
        label: label,
        pathLabel: path,
        depth: Number(areaNode.depth) || 0,
        audienceId: String(areaNode.audienceId || ''),
        roleCount: roleRows.filter(function (r) {
            return r.kind === 'role';
        }).length,
        peopleCount: roleRows.reduce(function (n, r) {
            return n + ((r.people && r.people.length) || 0);
        }, 0),
        rows: roleRows,
        areaNode: areaNode
    });

    childAreas
        .slice()
        .sort(function (a, b) {
            return String(a.label || '').localeCompare(String(b.label || ''), 'de');
        })
        .forEach(function (ch) {
            collectSections(ch, out, path);
        });
}

/**
 * @param {object} [settings]
 * @param {{ scope?: string }} [opts]
 * @returns {{
 *   sections: object[],
 *   counts: { areas: number, roles: number, people: number },
 *   tree: object,
 *   source: string,
 *   scope: string
 * }}
 */
export function presentVerwaltungTableSections(settings, opts) {
    const scope = normalizeAdminStructureScope(opts && opts.scope);
    const tree = buildVerwaltungStammdatenTree(settings, { scope: scope });
    /** @type {object[]} */
    const sections = [];
    (tree.roots || []).forEach(function (root) {
        collectSections(root, sections, '');
    });
    return {
        sections: sections,
        counts: tree.counts || { areas: 0, roles: 0, people: 0 },
        tree: tree,
        source: tree.source || 'empty',
        scope: scope
    };
}

/**
 * Organigramm-Ausschnitt nur Verwaltungs-/Rollen-Bereiche für den Canvas.
 * Top-Bereiche ohne Parent im Ausschnitt werden zu Canvas-Wurzeln (parentId leer),
 * Original-Parents bleiben in meta.originalParent fürs Zurückschreiben.
 *
 * @param {object} [settings]
 * @param {{ scope?: string }} [opts]
 * @returns {{
 *   layout: object,
 *   keepIds: Set<string>,
 *   originalParent: Map<string, string>,
 *   scope: string
 * }}
 */
export function buildVerwaltungCanvasSlice(settings, opts) {
    const scope = normalizeAdminStructureScope(opts && opts.scope);
    const s = settings && typeof settings === 'object' ? settings : {};
    const base = normalizeSchulOrganigramm(s.schulOrganigramm);
    const areas = listSchulOrgRoleParentAreas(base).filter(function (a) {
        return areaMatchesAdminStructureScope(base, a, scope);
    });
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
    areas.forEach(function (a) {
        if (a && a.id) walk(a.id);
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
        scope: scope
    };
}

/**
 * Canvas-Änderungen zurück in das volle Organigramm mergen.
 * @param {object} fullLayout
 * @param {object} sliceLayout
 * @param {{ keepIds: Set<string>, originalParent: Map<string, string> }} meta
 */
export function mergeVerwaltungCanvasSlice(fullLayout, sliceLayout, meta) {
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
        if (full.nodes.some(function (n) {
            return String(n.id) === id;
        })) {
            return;
        }
        nodes.push(s);
    });

    return Object.assign({}, full, {
        nodes: nodes,
        view: (sliceLayout && sliceLayout.view) || full.view || {}
    });
}

export default {
    presentVerwaltungTableSections,
    buildVerwaltungCanvasSlice,
    mergeVerwaltungCanvasSlice
};

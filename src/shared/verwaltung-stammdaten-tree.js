/**
 * Stammdaten-Verwaltung / Schulleitung: Baum aus Schul-Organigramm.
 * Quelle der Wahrheit: core.schulOrganigramm (+ admin / adminRoles).
 */
import {
    audienceIdForArea,
    childrenOf,
    isAreaNode,
    listSchulOrgRoleParentAreas,
    normalizeSchulOrganigramm,
    NODE
} from '../tools/schul-organigramm/schul-organigramm-logic.js';
import { normalizeAdminAudienceMemberships } from './administration-audience-groups.js';

/** @typedef {'schulleitung'|'verwaltung'} AdminStructureScope */

function normStr(v) {
    return String(v ?? '').trim();
}

function normEmail(v) {
    return normStr(v).toLowerCase();
}

/**
 * @param {AdminStructureScope|string} [scope]
 * @returns {AdminStructureScope}
 */
export function normalizeAdminStructureScope(scope) {
    return String(scope || '').toLowerCase() === 'schulleitung' ? 'schulleitung' : 'verwaltung';
}

/**
 * @param {AdminStructureScope|string} [scope]
 * @returns {string}
 */
export function adminStructureScopeRootId(scope) {
    return normalizeAdminStructureScope(scope) === 'schulleitung'
        ? 'sec_schulleitung'
        : 'sec_verwaltung';
}

/**
 * @param {object} layout
 * @param {object} area
 * @param {AdminStructureScope|string} scope
 * @returns {boolean}
 */
export function areaMatchesAdminStructureScope(layout, area, scope) {
    if (!area || !area.id) return false;
    const want = adminStructureScopeRootId(scope);
    const base = normalizeSchulOrganigramm(layout);
    /** @type {Map<string, object>} */
    const byId = new Map();
    (base.nodes || []).forEach(function (n) {
        if (n && n.id) byId.set(String(n.id), n);
    });
    let walk = /** @type {object|null} */ (area);
    let guard = 0;
    while (walk && guard < 48) {
        guard += 1;
        if (String(walk.id) === want) return true;
        const pid =
            walk.parentId == null || walk.parentId === '' ? '' : String(walk.parentId);
        if (!pid) {
            // Top-Level ohne Parent: Schulleitung nur lead / Label; sonst Verwaltung
            const isLead =
                String(walk.tone || '').toLowerCase() === 'lead' ||
                /schulleitung/i.test(String(walk.label || ''));
            return normalizeAdminStructureScope(scope) === 'schulleitung' ? isLead : !isLead;
        }
        walk = byId.get(pid) || null;
    }
    return false;
}

/**
 * @param {object} settings
 * @param {{ code?: string, name?: string }|null|undefined} role
 */
function peopleForAdminRole(settings, role) {
    if (!role) return [];
    const name = normStr(role.name).toLowerCase();
    const code = normStr(role.code).toLowerCase();
    return (Array.isArray(settings.admin) ? settings.admin : []).filter(function (p) {
        const r = normStr(p && p.role).toLowerCase();
        const dk = normStr(p && p.defaultKey).toLowerCase();
        const hasIdentity = normStr(p && p.name) || (normEmail(p && p.email).indexOf('@') !== -1);
        if (!hasIdentity) return false;
        return (name && (r === name || dk === name)) || (code && (r === code || dk === code));
    });
}

/**
 * @param {object} settings
 * @param {string} code
 */
function findAdminRole(settings, code) {
    const want = normStr(code).toUpperCase();
    if (!want) return null;
    return (
        (Array.isArray(settings.adminRoles) ? settings.adminRoles : []).find(function (r) {
            return normStr(r && r.code).toUpperCase() === want;
        }) || null
    );
}

/**
 * Direkte Bereichspersonen (Audience + Area-Slots), ohne Rollenbesetzungen.
 * @param {object} settings
 * @param {object} areaNode
 * @param {object} layout
 */
function directAreaPeople(settings, areaNode, layout) {
    /** @type {Array<{ name: string, email: string }>} */
    const out = [];
    const seen = new Set();
    const audId = audienceIdForArea(areaNode);
    if (audId) {
        normalizeAdminAudienceMemberships(settings.adminAudienceMemberships).forEach(function (m) {
            if (String(m.groupId) !== audId) return;
            const em = normEmail(m.email);
            if (!em || seen.has(em)) return;
            seen.add(em);
            out.push({ name: normStr(m.name), email: em });
        });
    }
    childrenOf(layout, areaNode.id).forEach(function (ch) {
        if (!ch || ch.type !== NODE.PERSON || normStr(ch.refKind) !== 'adminPerson') return;
        const em = normEmail(ch.refKey);
        if (!em || seen.has(em)) return;
        seen.add(em);
        out.push({ name: normStr(ch.label), email: em });
    });
    return out.sort(function (a, b) {
        return (a.name || a.email).localeCompare(b.name || b.email, 'de');
    });
}

/**
 * Verwaltungs-/Schulleitungs-Baum aus Organigramm + Stammdaten-Rollen/Personen.
 * @param {object} settings
 * @param {{ scope?: AdminStructureScope|string }} [opts]
 * @returns {{
 *   roots: Array<object>,
 *   counts: { areas: number, roles: number, people: number },
 *   source: 'organigramm' | 'empty',
 *   scope: AdminStructureScope
 * }}
 */
export function buildVerwaltungStammdatenTree(settings, opts) {
    const scope = normalizeAdminStructureScope(opts && opts.scope);
    const s = settings && typeof settings === 'object' ? settings : {};
    const layout = normalizeSchulOrganigramm(s.schulOrganigramm);
    const parentAreas = listSchulOrgRoleParentAreas(layout).filter(function (a) {
        return areaMatchesAdminStructureScope(layout, a, scope);
    });
    /** @type {Map<string, object>} */
    const areaById = new Map();
    parentAreas.forEach(function (a) {
        if (a && a.id) areaById.set(String(a.id), a);
    });

    /** @type {Set<string>} */
    const onRoles = new Set();
    let roleCount = 0;
    let peopleCount = 0;

    /**
     * @param {object} area
     * @param {number} depth
     */
    function buildAreaNode(area, depth) {
        const areaId = String(area.id);
        /** @type {object[]} */
        const children = [];

        // Unterbereiche (nur Verwaltungs-/Rollen-fähige)
        childrenOf(layout, areaId)
            .filter(function (ch) {
                return isAreaNode(ch) && areaById.has(String(ch.id));
            })
            .sort(function (a, b) {
                return (a.order || 0) - (b.order || 0) ||
                    normStr(a.label).localeCompare(normStr(b.label), 'de');
            })
            .forEach(function (ch) {
                children.push(buildAreaNode(ch, depth + 1));
            });

        // Funktionen / Rollen
        childrenOf(layout, areaId)
            .filter(function (ch) {
                const t = normStr(ch && ch.type).toLowerCase();
                return t === NODE.ROLE || t === 'role';
            })
            .sort(function (a, b) {
                return (a.order || 0) - (b.order || 0) ||
                    normStr(a.label).localeCompare(normStr(b.label), 'de');
            })
            .forEach(function (roleNode) {
                roleCount += 1;
                const role = findAdminRole(s, roleNode.refKey) || {
                    code: normStr(roleNode.refKey),
                    name: normStr(roleNode.label) || normStr(roleNode.refKey)
                };
                const people = peopleForAdminRole(s, role).map(function (p) {
                    const em = normEmail(p.email);
                    if (em) onRoles.add(em);
                    peopleCount += 1;
                    return {
                        kind: 'person',
                        id: 'person:' + (em || normStr(p.name)),
                        label: normStr(p.name) || em || 'Person',
                        email: em,
                        depth: depth + 2,
                        source: 'role',
                        sourceRoleId: String(roleNode.id),
                        sourceRoleCode: normStr(role.code) || normStr(roleNode.refKey),
                        children: []
                    };
                });
                children.push({
                    kind: 'role',
                    id: String(roleNode.id),
                    label: normStr(roleNode.label) || normStr(role.name) || normStr(role.code),
                    code: normStr(role.code),
                    depth: depth + 1,
                    children: people
                });
            });

        // Direkte Bereichspersonen (nicht schon auf Rollen)
        directAreaPeople(s, area, layout).forEach(function (p) {
            if (p.email && onRoles.has(p.email)) return;
            peopleCount += 1;
            children.push({
                kind: 'person',
                id: 'area-person:' + areaId + ':' + p.email,
                label: p.name || p.email,
                email: p.email,
                depth: depth + 1,
                source: 'area',
                sourceAreaId: areaId,
                children: []
            });
        });

        const audId = audienceIdForArea(area);
        return {
            kind: 'area',
            id: areaId,
            label: normStr(area.label) || areaId,
            depth: depth,
            audienceId: audId || '',
            children: children
        };
    }

    const roots = parentAreas
        .filter(function (a) {
            const pid = a.parentId == null || a.parentId === '' ? '' : String(a.parentId);
            return !pid || !areaById.has(pid);
        })
        .sort(function (a, b) {
            return (a.order || 0) - (b.order || 0) ||
                normStr(a.label).localeCompare(normStr(b.label), 'de');
        })
        .map(function (a) {
            return buildAreaNode(a, 0);
        });

    return {
        roots: roots,
        counts: {
            areas: parentAreas.length,
            roles: roleCount,
            people: peopleCount
        },
        source: parentAreas.length ? 'organigramm' : 'empty',
        scope: scope
    };
}

export default {
    buildVerwaltungStammdatenTree: buildVerwaltungStammdatenTree,
    normalizeAdminStructureScope: normalizeAdminStructureScope,
    adminStructureScopeRootId: adminStructureScopeRootId,
    areaMatchesAdminStructureScope: areaMatchesAdminStructureScope
};

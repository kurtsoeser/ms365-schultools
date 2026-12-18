/**
 * Ablauf-Apps (Einsammler, Elternbrief, Krankmeldung, Kollegium):
 * Rollen getrennt ausweisen (Direktion / Verwaltung / IT / Tool-Admin),
 * `isAdmin` bleibt als Kompatibilitäts-Summe. Docs: identitaets-resolver.md.
 */
import { readDemoRoleOverrideFromUrl } from './app-role-switcher-policy.js';
import { userIsDesignatedSchoolIt } from './designated-school-it.js';
import { loadSchoolAdminGroups } from './school-admin-groups.js';
import { loadSchoolAudienceGroups } from './school-audience-groups.js';
import {
    fetchUserMemberGroupIds,
    userIsEntraGlobalAdministrator
} from '../tools/schularbeiten-planer/schularbeiten-planer-entra-role.js';
import { loadEffectivePermissionsConfig as loadSaPerms } from '../tools/schularbeiten-planer/schularbeiten-planer-permissions.js';
import { loadEffectivePermissionsConfig as loadFrPerms } from '../tools/freistellung-planer/freistellung-planer-permissions.js';
import { accountIsPlannerUserInList } from '../tools/freistellung-planer/freistellung-planer-direktion-users.js';

/**
 * @returns {string[]}
 */
export function ablaufAdminGroupIds() {
    /** @type {string[]} */
    const ids = [];
    try {
        const aud = loadSchoolAdminGroups();
        if (aud.schulleitungGroupId) ids.push(aud.schulleitungGroupId);
        if (aud.verwaltungGroupId) ids.push(aud.verwaltungGroupId);
    } catch {
        /* ignore */
    }
    try {
        const sa = loadSaPerms();
        if (sa.groupAdminId) ids.push(sa.groupAdminId);
    } catch {
        /* ignore */
    }
    try {
        const fr = loadFrPerms();
        if (fr.groupDirektionId) ids.push(fr.groupDirektionId);
    } catch {
        /* ignore */
    }
    return [...new Set(ids.map((x) => String(x).trim()).filter(Boolean))];
}

/**
 * Gruppen je getrennter Ablauf-Rolle (IT-Einstellungen der Tools).
 * @returns {{direktion: string[], verwaltung: string[], admin: string[]}}
 */
export function ablaufAdminGroupIdsByRole() {
    const out = { direktion: [], verwaltung: [], admin: [] };
    try {
        const aud = loadSchoolAdminGroups();
        if (aud.schulleitungGroupId) out.direktion.push(aud.schulleitungGroupId);
        if (aud.verwaltungGroupId) out.verwaltung.push(aud.verwaltungGroupId);
    } catch {
        /* ignore */
    }
    try {
        const sa = loadSaPerms();
        if (sa.groupAdminId) out.admin.push(sa.groupAdminId);
    } catch {
        /* ignore */
    }
    try {
        const fr = loadFrPerms();
        if (fr.groupDirektionId) out.direktion.push(fr.groupDirektionId);
        if (fr.groupVerwaltungStaffId) out.verwaltung.push(fr.groupVerwaltungStaffId);
    } catch {
        /* ignore */
    }
    for (const k of Object.keys(out)) {
        out[k] = [...new Set(out[k].map((x) => String(x).trim()).filter(Boolean))];
    }
    return out;
}

/**
 * @returns {string[]}
 */
export function ablaufLehrerGroupIds() {
    /** @type {string[]} */
    const ids = [];
    try {
        const stamm = loadSchoolAudienceGroups();
        if (stamm.groupLehrerId) ids.push(stamm.groupLehrerId);
    } catch {
        /* ignore */
    }
    try {
        const sa = loadSaPerms();
        if (sa.groupLehrerId) ids.push(sa.groupLehrerId);
    } catch {
        /* ignore */
    }
    return [...new Set(ids.map((x) => String(x).trim()).filter(Boolean))];
}

/**
 * @returns {string[]}
 */
export function ablaufKvGroupIds() {
    /** @type {string[]} */
    const ids = [];
    try {
        const fr = loadFrPerms();
        if (fr.groupKvId) ids.push(fr.groupKvId);
    } catch {
        /* ignore */
    }
    try {
        const g =
            typeof globalThis !== 'undefined'
                ? globalThis
                : typeof window !== 'undefined'
                  ? window
                  : {};
        const api = g.ms365AppDataV2;
        if (api && typeof api.getSetup === 'function') {
            const matched = (api.getSetup() || {}).matched || {};
            if (matched.kvGroupId) ids.push(String(matched.kvGroupId).trim());
        }
    } catch {
        /* ignore */
    }
    return [...new Set(ids.map((x) => String(x).trim()).filter(Boolean))];
}

/**
 * Stammdaten-Administration (Schulleitung / Verwaltung / IT) – Legacy-Fallback.
 * @param {string} email
 * @param {{ includeIt?: boolean, includeVerwaltung?: boolean }} [opts]
 */
export function isAblaufAdminFromStammdaten(email, opts) {
    const em = String(email || '')
        .trim()
        .toLowerCase();
    if (!em) return false;
    const includeIt = !opts || opts.includeIt !== false;
    const includeVerwaltung = !opts || opts.includeVerwaltung !== false;
    try {
        if (typeof window === 'undefined' || typeof window.ms365TenantSettingsLoad !== 'function') {
            return false;
        }
        const core = window.ms365TenantSettingsLoad();
        const data = (core && core.data) || core || {};
        for (const a of Array.isArray(data.admin) ? data.admin : []) {
            if (String((a && a.email) || '').trim().toLowerCase() === em) return true;
        }
        for (const a of Array.isArray(data.administration) ? data.administration : []) {
            const mail = String((a && a.email) || '')
                .trim()
                .toLowerCase();
            if (mail !== em) continue;
            const role = String((a && (a.role || a.group || a.code || a.tier)) || '').toLowerCase();
            if (!role) return true;
            if (role.includes('schulleitung') || role.includes('direktion') || role.includes('admin')) {
                return true;
            }
            if (includeVerwaltung && (role.includes('verwaltung') || role.includes('sekretariat'))) {
                return true;
            }
            if (includeIt && (role.includes('it') || role.includes('technik'))) return true;
        }
    } catch {
        /* ignore */
    }
    return false;
}

/**
 * Getrennte Stammdaten-Rollen statt pauschalem Admin.
 * @param {string} email
 * @returns {string[]} Teilmenge von direktion/verwaltung/it/admin
 */
export function ablaufStammdatenRoles(email) {
    const em = String(email || '').trim().toLowerCase();
    if (!em) return [];
    const roles = new Set();
    try {
        if (typeof window === 'undefined' || typeof window.ms365TenantSettingsLoad !== 'function') {
            return [];
        }
        const core = window.ms365TenantSettingsLoad();
        const data = (core && core.data) || core || {};
        for (const a of Array.isArray(data.admin) ? data.admin : []) {
            if (String((a && a.email) || '').trim().toLowerCase() === em) roles.add('admin');
        }
        for (const a of Array.isArray(data.administration) ? data.administration : []) {
            if (String((a && a.email) || '').trim().toLowerCase() !== em) continue;
            const role = String((a && (a.role || a.group || a.code || a.tier)) || '').toLowerCase();
            if (!role) roles.add('admin');
            else if (role.includes('schulleitung') || role.includes('direktion')) roles.add('direktion');
            else if (role.includes('verwaltung') || role.includes('sekretariat')) roles.add('verwaltung');
            else if (role.includes('it') || role.includes('technik')) roles.add('it');
            else if (role.includes('admin')) roles.add('admin');
        }
    } catch {
        /* ignore */
    }
    return [...roles];
}

/**
 * @param {string} [email]
 * @param {{
 *   legacyAdminEmails?: string[],
 *   includeVerwaltung?: boolean,
 *   includeIt?: boolean
 * }} [opts]
 * @returns {Promise<{ isAdmin: boolean, sources: string[], demo: boolean, entraConfigured: boolean }>}
 */
export async function resolveAblaufAdminAccess(email, opts) {
    const em = String(email || '')
        .trim()
        .toLowerCase();
    const demo = readDemoRoleOverrideFromUrl(false);
    if (demo) {
        return {
            isAdmin: true,
            roles: ['direktion', 'verwaltung', 'it'],
            sources: ['demo'],
            demo: true,
            entraConfigured: true
        };
    }

    /** @type {string[]} */
    const sources = [];
    const roles = new Set();
    const byRole = ablaufAdminGroupIdsByRole();
    const groupIds = ablaufAdminGroupIds();
    const entraConfigured = groupIds.length > 0;

    try {
        if (await userIsEntraGlobalAdministrator()) {
            sources.push('global-admin');
            roles.add('it');
        }
    } catch {
        /* ignore */
    }
    try {
        if (await userIsDesignatedSchoolIt()) {
            sources.push('school-it');
            roles.add('it');
        }
    } catch {
        /* ignore */
    }

    if (groupIds.length) {
        try {
            const member = await fetchUserMemberGroupIds(groupIds);
            const memberLower = new Set([...member].map((id) => String(id).toLowerCase()));
            for (const [role, ids] of Object.entries(byRole)) {
                if (ids.some((id) => memberLower.has(String(id).toLowerCase()))) {
                    roles.add(role);
                    sources.push('entra-' + role);
                }
            }
        } catch {
            /* ignore */
        }
    }

    try {
        const sa = loadSaPerms();
        if (em && accountIsPlannerUserInList(em, sa.adminUsers || [])) {
            sources.push('admin-user');
            roles.add('admin');
        }
    } catch {
        /* ignore */
    }

    for (const role of ablaufStammdatenRoles(em)) {
        roles.add(role);
        sources.push('stammdaten-' + role);
    }

    const legacy = (opts && opts.legacyAdminEmails) || [];
    if (em && legacy.map((x) => String(x).toLowerCase()).includes(em)) {
        sources.push('legacy-admin-emails');
        roles.add('admin');
    }

    try {
        if (
            typeof window !== 'undefined' &&
            window.ms365OperatorAccess &&
            typeof window.ms365OperatorAccess.isOperatorCached === 'function' &&
            window.ms365OperatorAccess.isOperatorCached()
        ) {
            sources.push('operator');
            roles.add('it');
        }
    } catch {
        /* ignore */
    }

    const includeIt = !opts || opts.includeIt !== false;
    const includeVerwaltung = !opts || opts.includeVerwaltung !== false;
    const effective = [...roles].filter((role) => {
        if (role === 'it') return includeIt;
        if (role === 'verwaltung') return includeVerwaltung;
        return true;
    });

    return {
        isAdmin: effective.length > 0,
        roles: effective,
        sources,
        demo: false,
        entraConfigured
    };
}

/**
 * Mitgliedschaft Lehrer-Sammelgruppe (für Kollegium-Zielgruppe).
 * @param {string[]} [extraGroupIds]
 * @returns {Promise<boolean>}
 */
export async function resolveIsAblaufTeacherMember(extraGroupIds) {
    const ids = [...ablaufLehrerGroupIds(), ...(extraGroupIds || [])].filter(Boolean);
    if (!ids.length) return false;
    try {
        const member = await fetchUserMemberGroupIds(ids);
        return ids.some((id) => member.has(String(id).toLowerCase()));
    } catch {
        return false;
    }
}

/**
 * Mitgliedschaft KV-Gruppe.
 * @returns {Promise<boolean>}
 */
export async function resolveIsAblaufKvMember() {
    const ids = ablaufKvGroupIds();
    if (!ids.length) return false;
    try {
        const member = await fetchUserMemberGroupIds(ids);
        return ids.some((id) => member.has(String(id).toLowerCase()));
    } catch {
        return false;
    }
}

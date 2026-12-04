/**
 * App-Rollen Förderkurse: Demo, Setup-Koordinator, Vollzugriff (Entra), Gesamtliste, Direktion.
 */
import { userIsDesignatedSchoolIt } from '../../shared/designated-school-it.js';
import { MS365_DEMO_DIREKTOR_EMAIL } from '../../shared/demo-portal-teacher.js';
import { appRoleSourceLabel } from '../../shared/app-role-chrome.js';
import { getGraphToken, graphJson } from '../../shared/graph-client.js';
import {
    fetchUserMemberGroupIds,
    userIsEntraGlobalAdministrator
} from '../schularbeiten-planer/schularbeiten-planer-entra-role.js';
import {
    accountIsPlannerUserInList,
    direktionUsersFromTenantStammdaten,
    normalizePlannerUsers
} from '../freistellung-planer/freistellung-planer-direktion-users.js';
import { loadEffectivePermissionsConfig as loadFrPerms } from '../freistellung-planer/freistellung-planer-permissions.js';
import { loadEffectiveFkPermissionsConfig } from './foerderkurse-permissions-ui.js';
import { loadKoordinatorEmails, normalizeRole, persistRole } from './foerderkurse-planer-state.js';
import { emailsMatch } from './foerderkurse-planer-logic.js';

export const FK_ROLE_ORDER = ['admin', 'koordinator', 'trainingslehrer', 'einreicher'];

const FK_ROLE_LABELS = {
    admin: 'Direktion / Leitung',
    koordinator: 'Koordination',
    trainingslehrer: 'Trainingslehrer:in',
    einreicher: 'Einreicher:in'
};

export function isFkDemoRoleUiEnabled() {
    try {
        return /(?:\?|&)demoRole=1(?:&|$)/.test(String(window.location.search || ''));
    } catch {
        return false;
    }
}

export function readDemoRoleOverrideFromUrl() {
    try {
        const u = new URL(window.location.href);
        const r = String(u.searchParams.get('role') || '').toLowerCase();
        if (r === 'koordinator' || r === 'trainingslehrer' || r === 'admin' || r === 'einreicher') {
            return r;
        }
    } catch {
        /* ignore */
    }
    return '';
}

export function fkRoleLabel(role) {
    const r = normalizeRole(role);
    return FK_ROLE_LABELS[r] || r;
}

export function fkRoleSourceLabel(source) {
    const s = String(source || '');
    if (s === 'setup-koordinator') return 'Koordination (Setup)';
    if (s === 'fk-admin-user') return 'Vollzugriff (Person)';
    if (s === 'fk-admin-group') return 'Vollzugriff (Gruppe)';
    if (s === 'fk-leser-user') return 'Gesamtliste (Person)';
    if (s === 'fk-leser-group') return 'Gesamtliste (Gruppe)';
    if (s === 'spo-list-visibility') return 'Liste sichtbar (SharePoint)';
    if (s === 'remote-config') return 'Site-Konfiguration';
    return appRoleSourceLabel(s) || s;
}

function normEmail(email) {
    return String(email || '')
        .trim()
        .toLowerCase();
}

function groupIdsOf(groups) {
    return (Array.isArray(groups) ? groups : [])
        .map((g) => String((g && g.groupId) || '').trim())
        .filter(Boolean);
}

function portalIsSchoolIt() {
    try {
        const p = typeof window !== 'undefined' ? window.__ms365DashboardPersonasLast : null;
        return !!(p && p.loggedIn && p.isIt);
    } catch {
        return false;
    }
}

/**
 * Mail und UPN können auseinanderlaufen – für Abgleich Alias-Set bauen.
 * @param {string} primaryEmail
 * @returns {Promise<Set<string>>}
 */
export async function collectAccountEmailAliases(primaryEmail) {
    /** @type {Set<string>} */
    const out = new Set();
    const primary = normEmail(primaryEmail);
    if (primary.includes('@')) out.add(primary);
    try {
        const tok = await getGraphToken(['https://graph.microsoft.com/User.Read']);
        const me = await graphJson(
            'GET',
            '/me?$select=' + encodeURIComponent('mail,userPrincipalName,otherMails'),
            tok
        );
        [me && me.mail, me && me.userPrincipalName]
            .concat(Array.isArray(me && me.otherMails) ? me.otherMails : [])
            .forEach((v) => {
                const n = normEmail(v);
                if (n.includes('@')) out.add(n);
            });
    } catch {
        /* offline / consent – nur Primary nutzen */
    }
    return out;
}

/**
 * @param {Set<string>|string[]} emails
 * @param {unknown} users
 */
export function accountEmailsMatchPlannerUsers(emails, users) {
    const set =
        emails instanceof Set
            ? emails
            : new Set((Array.isArray(emails) ? emails : []).map(normEmail).filter((e) => e.includes('@')));
    if (!set.size) return false;
    if ([...set].some((em) => accountIsPlannerUserInList(em, users))) return true;
    return normalizePlannerUsers(users).some((u) => {
        const mail = normEmail(u && u.mail);
        return mail && set.has(mail);
    });
}

/**
 * Rohdaten der Picker oft mit email/upn statt mail.
 * @param {Set<string>|string[]} emails
 * @param {unknown} users
 */
export function accountEmailsMatchAudienceUsers(emails, users) {
    if (accountEmailsMatchPlannerUsers(emails, users)) return true;
    const set =
        emails instanceof Set
            ? emails
            : new Set((Array.isArray(emails) ? emails : []).map(normEmail).filter((e) => e.includes('@')));
    return (Array.isArray(users) ? users : []).some((u) => {
        if (!u || typeof u !== 'object') return false;
        const candidates = [u.mail, u.email, u.userPrincipalName, u.upn, u.username];
        return candidates.some((c) => {
            const n = normEmail(c);
            return n.includes('@') && set.has(n);
        });
    });
}

/**
 * Fallback, wenn Mail in Pickern fehlt, Anzeigename aber stimmt (z. B. „Dave Grohl“).
 * @param {string} accountName
 * @param {unknown} users
 */
export function accountNameMatchesAudienceUsers(accountName, users) {
    const name = String(accountName || '')
        .trim()
        .toLowerCase();
    if (!name || name.length < 3) return false;
    return (Array.isArray(users) ? users : []).some((u) => {
        if (!u || typeof u !== 'object') return false;
        const dn = String(u.displayName || u.name || '')
            .trim()
            .toLowerCase();
        return !!dn && dn === name;
    });
}

/**
 * @param {string[]} roles
 */
export function sortFkRoles(roles) {
    const set = new Set((Array.isArray(roles) ? roles : []).map((r) => normalizeRole(r)));
    return FK_ROLE_ORDER.filter((r) => set.has(r));
}

/**
 * @param {string[]|object} rolesOrState
 * @param {string} [preferred]
 */
export function shellPreferredFkRole(rolesOrState, preferred) {
    if (rolesOrState && typeof rolesOrState === 'object' && !Array.isArray(rolesOrState)) {
        return normalizeRole((rolesOrState && rolesOrState.role) || preferred || 'einreicher');
    }
    const list = sortFkRoles(rolesOrState);
    const pref = normalizeRole(preferred);
    if (pref && list.includes(pref)) return pref;
    if (list.includes('admin')) return 'admin';
    if (list.includes('koordinator')) return 'koordinator';
    if (list.includes('trainingslehrer')) return 'trainingslehrer';
    return 'einreicher';
}

/**
 * @param {object} state
 * @returns {Promise<{ roles: string[], sources: Record<string, string>, active: string }>}
 */
export async function resolveFkRolesForAccount(state) {
    const em = normEmail(state && state.accountEmail);
    /** @type {Record<string, string>} */
    const sources = {};
    /** @type {Set<string>} */
    const roleSet = new Set();

    if (!em) {
        sources.einreicher = 'konto-offen';
        return { roles: ['einreicher'], sources, active: 'einreicher' };
    }

    const aliases = await collectAccountEmailAliases(em);
    const anyAlias = (pred) => [...aliases].some(pred);

    if (aliases.has(MS365_DEMO_DIREKTOR_EMAIL)) {
        roleSet.add('admin');
        sources.admin = 'demo-direktor';
    }

    let isIt = portalIsSchoolIt();
    if (isIt) {
        roleSet.add('admin');
        sources.admin = 'designated-it';
    }
    try {
        if (await userIsEntraGlobalAdministrator()) {
            isIt = true;
            roleSet.add('admin');
            sources.admin = 'global-admin';
        }
    } catch {
        /* ignore */
    }
    try {
        if (await userIsDesignatedSchoolIt()) {
            roleSet.add('admin');
            if (!sources.admin) sources.admin = 'designated-it';
        }
    } catch {
        /* ignore */
    }

    let fk = {
        adminGroups: [],
        adminUsers: [],
        leserGroups: [],
        leserUsers: [],
        einreicherGroups: [],
        einreicherUsers: []
    };
    let fr = { groupDirektionId: '', direktionUsers: [] };
    try {
        fk = loadEffectiveFkPermissionsConfig() || fk;
    } catch {
        /* ignore */
    }
    try {
        fr = loadFrPerms() || fr;
    } catch {
        /* ignore */
    }

    const adminIds = groupIdsOf(fk.adminGroups);
    const leserIds = groupIdsOf(fk.leserGroups);
    const dirId = String(fr.groupDirektionId || '').trim();
    const watch = adminIds.concat(leserIds);
    if (dirId) watch.push(dirId);

    let member = new Set();
    if (watch.length) {
        try {
            member = await fetchUserMemberGroupIds(watch);
        } catch {
            member = new Set();
        }
    }
    const has = (id) => {
        const key = String(id || '')
            .trim()
            .toLowerCase();
        if (!key) return false;
        if (member && typeof member.has === 'function' && member.has(key)) return true;
        if (member && typeof member.has === 'function' && member.has(String(id || '').trim())) {
            return true;
        }
        return false;
    };

    if (adminIds.some(has)) {
        roleSet.add('admin');
        if (!sources.admin) sources.admin = 'fk-admin-group';
    }
    if (accountEmailsMatchAudienceUsers(aliases, fk.adminUsers || [])) {
        roleSet.add('admin');
        if (!sources.admin) sources.admin = 'fk-admin-user';
    } else if (accountNameMatchesAudienceUsers(state && state.accountName, fk.adminUsers || [])) {
        roleSet.add('admin');
        if (!sources.admin) sources.admin = 'fk-admin-user';
    }

    // Gesamtliste lesen → Koordinations-/Überblicks-Ansicht (Alle Kurse)
    if (leserIds.some(has)) {
        roleSet.add('koordinator');
        if (!sources.koordinator) sources.koordinator = 'fk-leser-group';
    }
    if (accountEmailsMatchAudienceUsers(aliases, fk.leserUsers || [])) {
        roleSet.add('koordinator');
        if (!sources.koordinator) sources.koordinator = 'fk-leser-user';
    } else if (accountNameMatchesAudienceUsers(state && state.accountName, fk.leserUsers || [])) {
        roleSet.add('koordinator');
        if (!sources.koordinator) sources.koordinator = 'fk-leser-user';
    }

    if (dirId && has(dirId)) {
        roleSet.add('admin');
        if (!sources.admin) sources.admin = 'entra';
    }
    if (accountEmailsMatchAudienceUsers(aliases, fr.direktionUsers || [])) {
        roleSet.add('admin');
        if (!sources.admin) sources.admin = 'direktion-user';
    }
    try {
        if (accountEmailsMatchAudienceUsers(aliases, direktionUsersFromTenantStammdaten())) {
            roleSet.add('admin');
            if (!sources.admin) sources.admin = 'stammdaten-direktion';
        }
    } catch {
        /* ignore */
    }

    const koords = loadKoordinatorEmails();
    if (koords.some((k) => anyAlias((a) => emailsMatch(k, a)))) {
        roleSet.add('koordinator');
        // Setup-Koordinator ist fachlich Koordination; Vollzugriff kommt zusätzlich über withKoordinatorAsAdmin
        sources.koordinator = 'setup-koordinator';
        if (!roleSet.has('admin') && accountEmailsMatchAudienceUsers(aliases, fk.adminUsers || [])) {
            roleSet.add('admin');
            if (!sources.admin) sources.admin = 'fk-admin-user';
        }
    }

    if (!roleSet.size) {
        roleSet.add('einreicher');
        sources.einreicher = 'default';
    }

    const roles = sortFkRoles(Array.from(roleSet));
    // Preferenz: Setup-Koordinator mit Vollzugriff sieht Koordinations-Arbeit, nicht nur Direktion-Chip.
    // Wenn admin + koordinator: shellPreferred nimmt admin – für Dave als Koordinator wollen wir
    // koordinator aktiv, sofern die Quelle Setup/Vollzugriff-Koordination ist und nicht nur Direktion.
    let active = shellPreferredFkRole(roles, state && state.role);
    if (
        roles.includes('koordinator') &&
        roles.includes('admin') &&
        (sources.koordinator === 'setup-koordinator' ||
            sources.admin === 'fk-admin-user' ||
            sources.admin === 'fk-admin-group') &&
        sources.admin !== 'demo-direktor' &&
        sources.admin !== 'stammdaten-direktion' &&
        sources.admin !== 'direktion-user' &&
        sources.admin !== 'global-admin' &&
        sources.admin !== 'designated-it'
    ) {
        active = 'koordinator';
    }
    if (active === 'einreicher' && !sources.einreicher) sources.einreicher = 'default';
    return { roles, sources, active };
}

/**
 * Sync-Hilfsfunktion (Demo + Koordinator-Mails). Für Tests und Fallback ohne Graph.
 * @param {object} state
 * @param {string} accountEmail
 */
export function applyFkRoleFromSetup(state, accountEmail) {
    const email = normEmail(accountEmail);
    const demo = isFkDemoRoleUiEnabled();
    const urlRole = readDemoRoleOverrideFromUrl();
    if (demo && urlRole) {
        state.role = normalizeRole(urlRole);
        state.demoRoleOverride = true;
        state.planerRoles = [state.role];
        state.planerRoleSources = { [state.role]: 'demo' };
        state.roleSource = 'demo';
        if (email) persistRole(state.role);
        state.roleHint = 'Demo-Rolle per URL';
        return state;
    }
    const koords = loadKoordinatorEmails();
    if (email && koords.some((k) => emailsMatch(k, email))) {
        state.role = 'koordinator';
        state.planerRoles = ['koordinator', 'admin'];
        state.planerRoleSources = {
            koordinator: 'setup-koordinator',
            admin: 'fk-admin-user'
        };
        state.roleSource = 'setup-koordinator';
        persistRole('koordinator');
        state.roleHint = 'Koordination (Setup)';
        return state;
    }
    if (email === MS365_DEMO_DIREKTOR_EMAIL) {
        state.role = 'admin';
        state.planerRoles = ['admin'];
        state.planerRoleSources = { admin: 'demo-direktor' };
        state.roleSource = 'demo-direktor';
        persistRole('admin');
        state.roleHint = 'Demo-Direktor';
        return state;
    }
    if (!state.demoRoleOverride) {
        if (!email) {
            state.planerRoles = ['einreicher'];
            state.planerRoleSources = { einreicher: 'konto-offen' };
            state.roleSource = 'konto-offen';
            state.role = 'einreicher';
            state.roleHint = 'Konto wird gelesen …';
            return state;
        }
        // Sync-Fallback: Vollzugriff-/Gesamtliste-Personen ohne Graph
        try {
            const fk = loadEffectiveFkPermissionsConfig();
            const aliases = new Set([email]);
            if (accountEmailsMatchAudienceUsers(aliases, fk.adminUsers || [])) {
                state.role = 'admin';
                state.planerRoles = ['admin'];
                state.planerRoleSources = { admin: 'fk-admin-user' };
                state.roleSource = 'fk-admin-user';
                persistRole('admin');
                state.roleHint = fkRoleLabel('admin') + ' · ' + fkRoleSourceLabel('fk-admin-user');
                return state;
            }
            if (accountEmailsMatchAudienceUsers(aliases, fk.leserUsers || [])) {
                state.role = 'koordinator';
                state.planerRoles = ['koordinator'];
                state.planerRoleSources = { koordinator: 'fk-leser-user' };
                state.roleSource = 'fk-leser-user';
                persistRole('koordinator');
                state.roleHint =
                    fkRoleLabel('koordinator') + ' · ' + fkRoleSourceLabel('fk-leser-user');
                return state;
            }
        } catch {
            /* ignore */
        }
        state.role = 'einreicher';
        state.planerRoles = ['einreicher'];
        state.planerRoleSources = { einreicher: 'default' };
        state.roleSource = 'default';
        persistRole('einreicher');
        state.roleHint = '';
    }
    return state;
}

/**
 * Volle Auflösung inkl. Entra / Vollzugriff / Direktion.
 * @param {object} state
 * @param {string} [accountEmail]
 */
export async function applyFkRoleFromEntra(state, accountEmail) {
    if (accountEmail != null) {
        state.accountEmail = normEmail(accountEmail);
    }
    const email = normEmail(state.accountEmail);
    const demo = isFkDemoRoleUiEnabled();
    const urlRole = readDemoRoleOverrideFromUrl();
    if (demo && urlRole) {
        applyFkRoleFromSetup(state, email);
        return state;
    }

    if (!email) {
        applyFkRoleFromSetup(state, '');
        state.authRolePending = true;
        return state;
    }

    state.authRolePending = false;
    try {
        const resolved = await resolveFkRolesForAccount(state);
        state.planerRoles = resolved.roles;
        state.planerRoleSources = resolved.sources || {};
        state.role = normalizeRole(resolved.active);
        state.roleSource = String(
            (state.planerRoleSources && state.planerRoleSources[state.role]) || ''
        );
        persistRole(state.role);
        const src = fkRoleSourceLabel(state.roleSource);
        state.roleHint = src ? fkRoleLabel(state.role) + ' · ' + src : fkRoleLabel(state.role);
    } catch {
        applyFkRoleFromSetup(state, email);
    }
    return state;
}

/**
 * Zentraler Identitäts-Resolver der Live-App.
 *
 * Modell (docs/identitaets-resolver.md):
 *   MS365-Anmeldung -> Mitgliedschaften/Gruppen/Stammdaten/Personenlisten
 *   -> Basisrollen (Mehrfachrollen, mit Quelle)
 *   -> Tool-Rechte je Tool (IT-Einstellungen schlagen sichere Defaults).
 *
 * Fail-closed: Ohne bekannte Rolle gibt es keine Tool-Rechte.
 * UI-Rechte ersetzen keine SharePoint-/Graph-Rechte im Tenant.
 */
import { userIsDesignatedSchoolIt } from './designated-school-it.js';
import { loadSchoolAdminGroups } from './school-admin-groups.js';
import { loadSchoolAudienceGroups } from './school-audience-groups.js';
import {
    loadEffectiveTeachersForPersona,
    loadLiveSchoolStammdatenCache
} from './live-school-stammdaten-cache.js';
import {
    fetchUserMemberGroupIds,
    userIsEntraGlobalAdministrator
} from '../tools/schularbeiten-planer/schularbeiten-planer-entra-role.js';
import { loadEffectivePermissionsConfig as loadSaPerms } from '../tools/schularbeiten-planer/schularbeiten-planer-permissions.js';
import {
    matchStudentByEmail,
    matchTeacherByEmail
} from '../tools/schularbeiten-planer/schularbeiten-planer-state.js';
import { loadEffectivePermissionsConfig as loadFrPerms } from '../tools/freistellung-planer/freistellung-planer-permissions.js';
import {
    accountIsPlannerUserInList,
    direktionUsersFromTenantStammdaten
} from '../tools/freistellung-planer/freistellung-planer-direktion-users.js';
import {
    loadToolPermissionSettings,
    mergeToolSettings
} from './tool-settings-store.js';
import { isPublicDemoActive, publicDemoIdentitySignals } from './public-demo-session.js';

export const IDENTITY_ROLES = ['it', 'direktion', 'verwaltung', 'kv', 'lehrer', 'schueler'];
export const IDENTITY_CACHE_KEY = 'ms365-identity-cache-v1';
const IDENTITY_CACHE_TTL_MS = 20 * 60 * 1000;

const ACTIONS = ['sehen', 'erstellen', 'entscheiden', 'bearbeiten', 'admin'];

/**
 * Sichere Defaults aus docs/demo-berechtigungen.md.
 * Wert je Rolle: Aktionen + Scope. IT bekommt Admin für Einrichtung,
 * aber keine pädagogische Entscheidung als Default.
 */
export const DEFAULT_TOOL_PERMISSIONS = {
    freistellungen: {
        direktion: { sehen: true, entscheiden: true, scope: 'alle' },
        kv: { sehen: true, erstellen: true, entscheiden: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, erstellen: true, scope: 'eigene' },
        schueler: { sehen: true, erstellen: true, scope: 'eigene' },
        verwaltung: { scope: 'keine' },
        it: { admin: true, scope: 'einrichtung' }
    },
    krankmeldungen: {
        direktion: { sehen: true, scope: 'anzahl' },
        kv: { sehen: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, scope: 'eigene-klasse' },
        schueler: { sehen: true, erstellen: true, scope: 'eigene' },
        verwaltung: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    matura: {
        direktion: { sehen: true, entscheiden: true, scope: 'alle' },
        kv: { sehen: true, entscheiden: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, scope: 'eigene-klasse' },
        schueler: { sehen: true, erstellen: true, scope: 'eigene' },
        verwaltung: { sehen: true, bearbeiten: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    elternbrief: {
        direktion: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        kv: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, erstellen: true, scope: 'eigene-klasse' },
        schueler: { sehen: true, scope: 'eigene-klasse-ohne-lesestatus' },
        verwaltung: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    einsammler: {
        direktion: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        kv: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, erstellen: true, scope: 'eigene-klasse' },
        schueler: { sehen: true, erstellen: true, scope: 'eigene' },
        verwaltung: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    elternsprechtag: {
        direktion: { sehen: true, bearbeiten: true, scope: 'alle' },
        kv: { sehen: true, bearbeiten: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, bearbeiten: true, scope: 'eigene' },
        schueler: { sehen: true, erstellen: true, scope: 'eigene-klasse' },
        verwaltung: { sehen: true, bearbeiten: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    schulaktivitaeten: {
        direktion: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        kv: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, erstellen: true, scope: 'eigene-klasse' },
        schueler: { sehen: true, erstellen: true, scope: 'eigene-klasse' },
        verwaltung: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    projekttage: {
        direktion: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        kv: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, erstellen: true, scope: 'eigene-klasse' },
        schueler: { sehen: true, erstellen: true, scope: 'eigene-klasse' },
        verwaltung: { sehen: true, erstellen: true, bearbeiten: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    schularbeiten: {
        direktion: { sehen: true, scope: 'alle' },
        kv: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene-klasse' },
        schueler: { sehen: true, scope: 'eigene-klasse' },
        verwaltung: { sehen: true, erstellen: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    aufgaben: {
        direktion: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene' },
        kv: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene' },
        lehrer: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene' },
        schueler: { sehen: true, scope: 'eigene' },
        verwaltung: { sehen: true, erstellen: true, bearbeiten: true, scope: 'eigene' },
        it: { admin: true, scope: 'einrichtung' }
    },
    kursteams: {
        direktion: { sehen: true, scope: 'alle' },
        kv: { sehen: true, scope: 'eigene-klasse' },
        lehrer: { sehen: true, scope: 'eigene-klasse' },
        schueler: { sehen: true, scope: 'eigene-klasse' },
        verwaltung: { sehen: true, scope: 'alle' },
        it: { admin: true, scope: 'einrichtung' }
    },
    schulwahl: {
        direktion: { sehen: true, scope: 'ergebnis' },
        kv: { sehen: true, scope: 'ergebnis' },
        lehrer: { sehen: true, scope: 'ergebnis' },
        schueler: { sehen: true, erstellen: true, scope: 'eigene-stimme' },
        verwaltung: { sehen: true, bearbeiten: true, scope: 'ergebnis' },
        it: { admin: true, scope: 'einrichtung' }
    },
    it: {
        it: { sehen: true, erstellen: true, bearbeiten: true, admin: true, scope: 'einrichtung' }
    }
};

function norm(v) {
    return String(v || '').trim().toLowerCase();
}
function uniq(list) {
    return [...new Set((list || []).map((x) => String(x || '').trim()).filter(Boolean))];
}
function emptyActions(scope) {
    return {
        sehen: false,
        erstellen: false,
        entscheiden: false,
        bearbeiten: false,
        admin: false,
        scope: scope || 'keine'
    };
}

/**
 * Tool-Rechte aus Basisrollen + optionalen IT-Einstellungen.
 * Einstellung je Tool/Aktion ersetzt den Default, z. B.
 * { freistellungen: { entscheiden: { roles: ['direktion'], groups: ['<id>'] } } }
 * oder { freistellungen: { entscheiden: { roles: [], groups: [] } } } = niemand.
 * @param {{roles?: string[], groups?: string[], user?: {email?: string}}} identity
 * @param {Record<string, Record<string, {roles?: string[], groups?: string[], users?: string[]}>>} [toolSettings]
 */
export function toolPermissionsForIdentity(identity, toolSettings) {
    const roles = uniq((identity && identity.roles) || []).map(norm);
    const groups = new Set(uniq((identity && identity.groups) || []).map(norm));
    const email = norm(identity && identity.user && identity.user.email);
    const settings = toolSettings && typeof toolSettings === 'object' ? toolSettings : {};
    const out = {};
    const tools = uniq([...Object.keys(DEFAULT_TOOL_PERMISSIONS), ...Object.keys(settings)]);
    for (const tool of tools) {
        const defaults = DEFAULT_TOOL_PERMISSIONS[tool] || {};
        const merged = emptyActions('keine');
        for (const role of roles) {
            const grant = defaults[role];
            if (!grant) continue;
            for (const action of ACTIONS) if (grant[action]) merged[action] = true;
            if (grant.scope && grant.scope !== 'keine') {
                // Engster sinnvoller Scope bleibt sichtbar; 'alle' gewinnt nur
                // wenn eine Rolle ihn wirklich hat (Direktion/Verwaltung).
                if (merged.scope === 'keine' || grant.scope === 'alle') merged.scope = grant.scope;
            }
        }
        const toolSetting = settings[tool] && typeof settings[tool] === 'object' ? settings[tool] : {};
        for (const action of ACTIONS) {
            const rule = toolSetting[action];
            if (!rule || typeof rule !== 'object') continue;
            const byRole = (rule.roles || []).map(norm).some((r) => roles.includes(r));
            const byGroup = (rule.groups || []).map(norm).some((g) => groups.has(g));
            const byUser = email && (rule.users || []).map(norm).includes(email);
            merged[action] = !!(byRole || byGroup || byUser);
        }
        if (toolSetting.scope && typeof toolSetting.scope === 'string') {
            merged.scope = toolSetting.scope;
        }
        out[tool] = merged;
    }
    return out;
}

/**
 * Reine Identitätsbildung aus Signalen (testbar, keine Netzwerkzugriffe).
 * Signale: { user:{email,name,oid}, loggedIn, globalAdmin, designatedIt,
 * operator, memberGroupIds, groupRoles:{direktion:[ids],verwaltung:[ids],
 * kv:[ids],lehrer:[ids],schueler:[ids],it:[ids]}, personRoles:{direktion:bool,...},
 * stammdaten:{teacher,student,studentClass,kvClasses,schulleitung,verwaltung},
 * toolSettings }
 */
export function buildIdentity(signals) {
    const s = signals && typeof signals === 'object' ? signals : {};
    const user = {
        email: norm(s.user && s.user.email),
        name: String((s.user && s.user.name) || '').trim(),
        oid: String((s.user && s.user.oid) || '').trim()
    };
    const member = new Set(uniq(s.memberGroupIds || []).map(norm));
    const groupRoles = s.groupRoles && typeof s.groupRoles === 'object' ? s.groupRoles : {};
    const personRoles = s.personRoles && typeof s.personRoles === 'object' ? s.personRoles : {};
    const stamm = s.stammdaten && typeof s.stammdaten === 'object' ? s.stammdaten : {};
    /** @type {Record<string, string[]>} */
    const sources = {};
    const add = (role, source) => {
        if (!IDENTITY_ROLES.includes(role)) return;
        if (!sources[role]) sources[role] = [];
        if (!sources[role].includes(source)) sources[role].push(source);
    };

    if (s.globalAdmin) add('it', 'global-admin');
    if (s.designatedIt) add('it', 'designated-school-it');
    if (s.operator) add('it', 'operator');

    for (const role of IDENTITY_ROLES) {
        const ids = uniq(groupRoles[role] || []).map(norm);
        if (ids.some((id) => member.has(id))) add(role, 'entra-gruppe');
        if (personRoles[role]) add(role, 'personenliste');
    }

    if (stamm.schulleitung) add('direktion', 'stammdaten');
    if (stamm.verwaltung) add('verwaltung', 'stammdaten');
    const kvClasses = uniq(stamm.kvClasses || []);
    if (kvClasses.length) add('kv', 'stammdaten-kv');
    if (stamm.teacher) add('lehrer', 'stammdaten');
    if (stamm.student) add('schueler', 'stammdaten');

    // KV ist immer auch Lehrkraft; Direktion/Verwaltung sind Personal,
    // bekommen aber dadurch keine KV-/Entscheidungsrechte.
    if (sources.kv) add('lehrer', 'kv-ist-lehrkraft');

    const roles = IDENTITY_ROLES.filter((r) => sources[r] && sources[r].length);
    const studentClass = String(stamm.studentClass || '').trim();
    const classes = uniq([...kvClasses, ...(studentClass ? [studentClass] : []), ...(stamm.classes || [])]);
    const identity = {
        user,
        loggedIn: !!s.loggedIn,
        unknown: roles.length === 0,
        roles,
        sources,
        groups: [...member],
        classes,
        kvClasses,
        studentClass,
        primaryRole: roles[0] || '',
        resolvedAt: Date.now(),
        toolPermissions: {}
    };
    identity.toolPermissions = toolPermissionsForIdentity(identity, s.toolSettings);
    return identity;
}

export function identityHasRole(identity, role) {
    return !!(identity && Array.isArray(identity.roles) && identity.roles.includes(norm(role)));
}

export function identityCan(identity, tool, action) {
    const perms = identity && identity.toolPermissions && identity.toolPermissions[tool];
    return !!(perms && perms[action]);
}

/* ---------------- Async-Einsammeln aus der Live-App ---------------- */

function accountInfo() {
    try {
        if (typeof window !== 'undefined' && typeof window.ms365AuthGetAccountInfo === 'function') {
            const info = window.ms365AuthGetAccountInfo() || {};
            return {
                email: norm(info.username || info.upn || info.email),
                name: String(info.name || '').trim(),
                oid: String(info.oid || '').trim()
            };
        }
    } catch {
        /* ignore */
    }
    try {
        if (typeof window !== 'undefined' && typeof window.ms365AuthGetUserPrincipalName === 'function') {
            return { email: norm(window.ms365AuthGetUserPrincipalName()), name: '', oid: '' };
        }
    } catch {
        /* ignore */
    }
    return { email: '', name: '', oid: '' };
}

function isLoggedIn() {
    try {
        return !!(
            typeof window !== 'undefined' &&
            typeof window.ms365AuthIsLoggedIn === 'function' &&
            window.ms365AuthIsLoggedIn()
        );
    } catch {
        return false;
    }
}

function isOperator() {
    try {
        const oa = typeof window !== 'undefined' ? window.ms365OperatorAccess : null;
        if (!oa) return false;
        // operator-access.js bietet isCurrentUserOperator(); ein früher
        // abgefragtes isOperatorCached() existiert nicht und ließ den
        // Betreiber nie als IT durch (Kurt: „Kein Zugriff“ als IT-Admin).
        if (typeof oa.isCurrentUserOperator === 'function') return !!oa.isCurrentUserOperator();
        if (typeof oa.isOperatorCached === 'function') return !!oa.isOperatorCached();
        return false;
    } catch {
        return false;
    }
}

async function refreshOperator() {
    if (isOperator()) return true;
    try {
        const oa = typeof window !== 'undefined' ? window.ms365OperatorAccess : null;
        if (oa && typeof oa.refreshOperatorStatus === 'function') {
            return !!(await oa.refreshOperatorStatus({ force: false }));
        }
    } catch {
        /* fail-closed */
    }
    return isOperator();
}

export const IDENTITY_SOURCE_LABELS = {
    'global-admin': 'Globaler Administrator (Microsoft 365)',
    'designated-school-it': 'Eingetragener IT-Kontakt der Schule',
    operator: 'Betreiber der MS365-Schul-Tools',
    'entra-gruppe': 'Microsoft-365-Gruppe',
    personenliste: 'Personenliste in den Tool-Einstellungen',
    stammdaten: 'Stammdaten der Schule',
    'stammdaten-kv': 'Klassenvorstand laut Stammdaten',
    'kv-ist-lehrkraft': 'Klassenvorstand ist auch Lehrkraft'
};
export const IDENTITY_ROLE_LABELS = {
    it: 'IT',
    direktion: 'Direktion',
    verwaltung: 'Verwaltung',
    kv: 'Klassenvorstand',
    lehrer: 'Lehrkraft',
    schueler: 'Schüler:in'
};

/** Diagnose „Warum sehe ich das?“: erkannte Rollen mit Quelle in Klartext. */
export function identityDiagnosis(identity) {
    const roles = identity && Array.isArray(identity.roles) ? identity.roles : [];
    const sources = (identity && identity.sources) || {};
    return {
        loggedIn: !!(identity && identity.loggedIn),
        email: String((identity && identity.user && identity.user.email) || ''),
        unknown: !roles.length,
        roles: roles.map((role) => ({
            role,
            label: IDENTITY_ROLE_LABELS[role] || role,
            sources: (sources[role] || []).map(
                (src) => IDENTITY_SOURCE_LABELS[src] || src
            )
        }))
    };
}

function stammdatenSignals(email) {
    const out = {
        teacher: false,
        student: false,
        studentClass: '',
        kvClasses: [],
        schulleitung: false,
        verwaltung: false,
        classes: []
    };
    if (!email) return out;
    try {
        let teachers = [];
        let classes = [];
        let students = [];
        let administration = [];
        if (typeof window !== 'undefined' && typeof window.ms365TenantSettingsLoad === 'function') {
            const data = window.ms365TenantSettingsLoad() || {};
            teachers = Array.isArray(data.teachers) ? data.teachers : [];
            classes = Array.isArray(data.classes) ? data.classes : [];
            students = Array.isArray(data.students) ? data.students : [];
            administration = Array.isArray(data.administration) ? data.administration : [];
        }
        if (!teachers.length) teachers = loadEffectiveTeachersForPersona() || [];
        if (!classes.length) {
            const live = loadLiveSchoolStammdatenCache();
            if (Array.isArray(live.classes)) classes = live.classes;
        }
        out.teacher = !!matchTeacherByEmail(email, teachers);
        const student = matchStudentByEmail(email, students);
        out.student = !!student;
        out.studentClass = String(
            (student && (student.classCode || student.klasse || student.class)) || ''
        ).trim();
        out.kvClasses = (classes || [])
            .filter((c) => norm(c && (c.headEmail || c.kvEmail || c.classTeacherEmail)) === email)
            .map((c) => String((c && c.code) || '').trim())
            .filter(Boolean);
        out.schulleitung = accountIsPlannerUserInList(email, direktionUsersFromTenantStammdaten());
        out.verwaltung = administration.some((a) => {
            if (norm(a && a.email) !== email) return false;
            const role = norm(a && (a.role || a.group || a.code || a.tier));
            return role.includes('verwaltung') || role.includes('sekretariat');
        });
    } catch {
        /* fail-closed: keine Stammdaten-Rolle */
    }
    return out;
}

/** Tool-Einstellungen aus den bestehenden Planer-Konfigurationen. */
function toolSettingsFromConfigs(fr, sa) {
    return {
        freistellungen: {
            entscheiden: {
                roles: ['direktion', 'kv'],
                groups: uniq([fr.groupDirektionId, fr.groupKvId])
            },
            sehen: {
                roles: ['direktion', 'kv', 'lehrer', 'schueler'],
                groups: uniq([fr.groupDirektionId, fr.groupKvId, fr.groupSchuelerId])
            }
        },
        schularbeiten: {
            bearbeiten: {
                roles: ['lehrer', 'kv'],
                groups: uniq([sa.groupLehrerId])
            },
            admin: { roles: ['it'], groups: uniq([sa.groupAdminId]) }
        }
    };
}

let memoryCache = null;
let inFlight = null;

function cacheKeyFor(user) {
    return norm(user.oid || user.email) || 'anonymous';
}

function readSessionCache(key) {
    try {
        const raw = sessionStorage.getItem(IDENTITY_CACHE_KEY);
        if (!raw) return null;
        const data = JSON.parse(raw);
        if (!data || data.key !== key || !data.identity) return null;
        if (Date.now() - Number(data.at || 0) > IDENTITY_CACHE_TTL_MS) return null;
        return data.identity;
    } catch {
        return null;
    }
}

function writeSessionCache(key, identity) {
    try {
        sessionStorage.setItem(
            IDENTITY_CACHE_KEY,
            JSON.stringify({ key, at: Date.now(), identity })
        );
    } catch {
        /* ignore */
    }
}

export function clearIdentityCache() {
    memoryCache = null;
    inFlight = null;
    try {
        sessionStorage.removeItem(IDENTITY_CACHE_KEY);
    } catch {
        /* ignore */
    }
}

export function getCachedIdentity() {
    if (memoryCache) return memoryCache;
    const key = cacheKeyFor(accountInfo());
    const cached = readSessionCache(key);
    if (cached) memoryCache = cached;
    return cached;
}

async function gatherIdentity() {
    if (isPublicDemoActive()) {
        const signals = publicDemoIdentitySignals();
        if (signals) return buildIdentity(signals);
    }
    const user = accountInfo();
    const loggedIn = isLoggedIn() || !!user.email;
    if (!loggedIn) {
        return buildIdentity({ user, loggedIn: false });
    }
    const adminGroups = loadSchoolAdminGroups();
    const audience = loadSchoolAudienceGroups();
    let fr = {};
    let sa = {};
    try {
        fr = loadFrPerms() || {};
    } catch {
        fr = {};
    }
    try {
        sa = loadSaPerms() || {};
    } catch {
        sa = {};
    }
    const groupRoles = {
        direktion: uniq([adminGroups.schulleitungGroupId, fr.groupDirektionId]),
        verwaltung: uniq([adminGroups.verwaltungGroupId, fr.groupVerwaltungStaffId]),
        kv: uniq([fr.groupKvId]),
        lehrer: uniq([audience.groupLehrerId, sa.groupLehrerId]),
        schueler: uniq([audience.groupSchuelerId, fr.groupSchuelerId, sa.groupSchuelerId]),
        it: uniq([sa.groupAdminId])
    };
    const allGroupIds = uniq(Object.values(groupRoles).flat());
    const [globalAdmin, designatedIt, operator, member] = await Promise.all([
        userIsEntraGlobalAdministrator().catch(() => false),
        userIsDesignatedSchoolIt().catch(() => false),
        refreshOperator().catch(() => false),
        allGroupIds.length
            ? fetchUserMemberGroupIds(allGroupIds).catch(() => new Set())
            : Promise.resolve(new Set())
    ]);
    const email = user.email;
    return buildIdentity({
        user,
        loggedIn: true,
        globalAdmin: !!globalAdmin,
        designatedIt: !!designatedIt,
        operator: !!operator,
        memberGroupIds: [...member],
        groupRoles,
        personRoles: {
            direktion: accountIsPlannerUserInList(email, fr.direktionUsers || []),
            kv: accountIsPlannerUserInList(email, fr.kvUsers || []),
            lehrer: accountIsPlannerUserInList(email, sa.lehrerUsers || []),
            schueler:
                accountIsPlannerUserInList(email, fr.schuelerUsers || []) ||
                accountIsPlannerUserInList(email, sa.schuelerUsers || []),
            it: accountIsPlannerUserInList(email, sa.adminUsers || [])
        },
        stammdaten: stammdatenSignals(email),
        // Planer-Gruppen bleiben Basis, IT-Einstellungs-UI legt Rollen darüber.
        toolSettings: mergeToolSettings(
            toolSettingsFromConfigs(fr, sa),
            loadToolPermissionSettings()
        )
    });
}

/**
 * Einmal pro Session auflösen, danach Cache. Invalidierung über
 * clearIdentityCache() (Logout, Rollen-/Einstellungsänderung).
 * @param {{force?: boolean}} [opts]
 */
let identityListenersBound = false;
function bindIdentityInvalidation() {
    if (identityListenersBound || typeof window === 'undefined') return;
    identityListenersBound = true;
    ['ms365-auth-state-changed', 'ms365-license-changed'].forEach((name) => {
        window.addEventListener(name, () => clearIdentityCache());
    });
}

export async function resolveIdentity(opts) {
    bindIdentityInvalidation();
    const force = !!(opts && opts.force);
    const key = cacheKeyFor(accountInfo());
    if (!force) {
        const staleUnknown = (id) =>
            id &&
            id.unknown &&
            key !== 'anonymous' &&
            (isOperator() || Date.now() - Number(id.resolvedAt || 0) > 30000);
        if (memoryCache && cacheKeyFor(memoryCache.user || {}) === key && !staleUnknown(memoryCache)) {
            return memoryCache;
        }
        const cached = readSessionCache(key);
        if (cached && !staleUnknown(cached)) {
            memoryCache = cached;
            return cached;
        }
        if (inFlight) return inFlight;
    }
    inFlight = gatherIdentity()
        .then((identity) => {
            memoryCache = identity;
            // Unbekannt nicht in der Session festschreiben: Global-Admin-,
            // Lizenz- oder Betreiber-Token kann erst nach dem ersten
            // Auflösen da sein (sonst bleibt echte IT 20 Min. ausgesperrt).
            if (!identity.unknown) writeSessionCache(key, identity);
            try {
                if (typeof window !== 'undefined') {
                    window.__ms365IdentityLast = identity;
                    window.dispatchEvent(
                        new CustomEvent('ms365-identity-updated', { detail: { identity } })
                    );
                }
            } catch {
                /* ignore */
            }
            return identity;
        })
        .finally(() => {
            inFlight = null;
        });
    return inFlight;
}

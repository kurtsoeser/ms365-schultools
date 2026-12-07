/**
 * Bildungsportal (BIP) → Stammdaten-Import-Bundle.
 * Quelle: readorgdata + readuserdata_v3 (OpenAPI Bildungsportal).
 */
import { emptyStammdatenImportBundle } from './stammdaten-import-bundle.js';

export const ADAPTER_BIP_PORTAL = 'bip-portal';
export const BIP_SYNC_SETTINGS_KEY = 'bipSync';

function normStr(v) {
    return String(v == null ? '' : v).trim();
}

function preferredEmail(emails) {
    const list = Array.isArray(emails) ? emails : [];
    let preferred = '';
    let first = '';
    list.forEach(function (e) {
        const addr = normStr(e && (e.address || e.email || e.value)).toLowerCase();
        if (!addr || !addr.includes('@')) return;
        if (!first) first = addr;
        if (e && (e.preferred || e.official || e.type === 'preferred')) preferred = addr;
    });
    return preferred || first;
}

function firstSokratesId(user) {
    const ids = Array.isArray(user && user.sokratesids) ? user.sokratesids : [];
    for (let i = 0; i < ids.length; i++) {
        const id = normStr(ids[i]);
        if (id) return id;
    }
    return '';
}

function displayName(user) {
    const first = normStr(user && user.firstname);
    const mid = normStr(user && user.middlename);
    const last = normStr(user && user.lastname);
    return [first, mid, last].filter(Boolean).join(' ');
}

function teacherCodeFromUser(user) {
    const sok = firstSokratesId(user);
    if (sok && /^[A-Za-z0-9._-]{2,16}$/.test(sok)) return sok.toUpperCase();
    const last = normStr(user && user.lastname)
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[^A-Za-z]/g, '')
        .toUpperCase();
    if (last.length >= 2) return last.slice(0, 6);
    const email = preferredEmail(user && user.emails);
    const local = email.split('@')[0] || '';
    const cleaned = local.replace(/[^A-Za-z0-9]/g, '').toUpperCase();
    if (cleaned.length >= 2) return cleaned.slice(0, 8);
    const bpk = normStr(user && user.bpkbf).replace(/^BF:/i, '');
    return (bpk || 'TCH').slice(0, 8).toUpperCase();
}

function orgRoles(user, orgId) {
    const orgs = Array.isArray(user && user.orgs) ? user.orgs : [];
    const wanted = normStr(orgId);
    const roles = [];
    orgs.forEach(function (o) {
        if (wanted && normStr(o && o.orgid) && normStr(o.orgid) !== wanted) return;
        (Array.isArray(o && o.roles) ? o.roles : []).forEach(function (r) {
            const role = normStr(r).toLowerCase();
            if (role) roles.push(role);
        });
    });
    return roles;
}

function orgClassNames(user, orgId) {
    const orgs = Array.isArray(user && user.orgs) ? user.orgs : [];
    const wanted = normStr(orgId);
    const names = [];
    orgs.forEach(function (o) {
        if (wanted && normStr(o && o.orgid) && normStr(o.orgid) !== wanted) return;
        (Array.isArray(o && o.classes) ? o.classes : []).forEach(function (c) {
            const n = normStr(c && (c.name || c.classname || c.code));
            if (n) names.push(n);
        });
    });
    return names;
}

function isTeacherRole(roles) {
    return roles.some(function (r) {
        return r === 'tch' || r === 'dir' || r === 'teacher';
    });
}

function isStudentRole(roles) {
    return roles.some(function (r) {
        return r === 'std' || r === 'student';
    });
}

/**
 * Klassen aus readorgdata → Semikolon-Zeilen (code;year;name).
 * @param {object} orgPayload
 * @param {{ orgId?: string }} [opts]
 */
export function mapBipOrgToClassRows(orgPayload, opts) {
    const o = opts || {};
    const wanted = normStr(o.orgId);
    const orgs = Array.isArray(orgPayload && orgPayload.orgs)
        ? orgPayload.orgs
        : Array.isArray(orgPayload)
          ? orgPayload
          : orgPayload && orgPayload.orgid
            ? [orgPayload]
            : [];
    const byCode = new Map();
    orgs.forEach(function (org) {
        if (wanted && normStr(org && org.orgid) && normStr(org.orgid) !== wanted) return;
        (Array.isArray(org && org.classes) ? org.classes : []).forEach(function (c) {
            const code = normStr(c && (c.name || c.classname || c.code));
            if (!code) return;
            const key = code.toUpperCase();
            if (byCode.has(key)) return;
            byCode.set(key, {
                code: code,
                year: normStr(c && (c.year || c.schoolyear || '')),
                name: normStr(c && (c.longname || c.displayname)) || code,
                externalIds: { bip: key }
            });
        });
    });
    return Array.from(byCode.values()).sort(function (a, b) {
        return a.code.localeCompare(b.code, 'de');
    });
}

/**
 * Personen aus readuserdata_v3 → Lehrer- und Schülerzeilen.
 * @param {object} userPayload
 * @param {{ orgId?: string, includeDeleted?: boolean }} [opts]
 */
export function mapBipUsersToPersonRows(userPayload, opts) {
    const o = opts || {};
    const wanted = normStr(o.orgId);
    const includeDeleted = !!o.includeDeleted;
    const users = Array.isArray(userPayload && userPayload.users)
        ? userPayload.users
        : Array.isArray(userPayload)
          ? userPayload
          : [];

    const teachers = [];
    const students = [];
    let maxTimechanged = 0;
    let skippedDeleted = 0;

    users.forEach(function (u) {
        const tc = Number(u && u.timechanged) || 0;
        if (tc > maxTimechanged) maxTimechanged = tc;
        if (!includeDeleted && (u && (u.deleted || u.suspended))) {
            skippedDeleted += 1;
            return;
        }
        const roles = orgRoles(u, wanted);
        const name = displayName(u);
        const email = preferredEmail(u && u.emails);
        const sok = firstSokratesId(u);
        const bpk = normStr(u && u.bpkbf);
        const externalId = sok || bpk;

        if (isTeacherRole(roles)) {
            teachers.push({
                code: teacherCodeFromUser(u),
                name: name,
                email: email,
                externalIds: { bip: bpk || undefined, sokrates: sok || undefined }
            });
        }
        if (isStudentRole(roles)) {
            const classes = orgClassNames(u, wanted);
            const klasse = classes[0] || '';
            students.push({
                klasse: klasse,
                name: name,
                email: email,
                externalId: externalId,
                externalIds: { bip: bpk || undefined, sokrates: sok || undefined },
                deleted: !!(u && u.deleted),
                suspended: !!(u && u.suspended)
            });
        }
    });

    teachers.sort(function (a, b) {
        return a.code.localeCompare(b.code, 'de');
    });
    students.sort(function (a, b) {
        return (a.klasse + a.name).localeCompare(b.klasse + b.name, 'de');
    });

    return { teachers: teachers, students: students, maxTimechanged: maxTimechanged, skippedDeleted: skippedDeleted };
}

function teachersToLines(rows) {
    return (rows || [])
        .map(function (t) {
            return [normStr(t.code).toUpperCase(), normStr(t.name), normStr(t.email).toLowerCase()]
                .filter(Boolean)
                .join(';');
        })
        .filter(Boolean)
        .join('\n');
}

function classesToLines(rows) {
    return (rows || [])
        .map(function (c) {
            return [normStr(c.code), normStr(c.year), normStr(c.name) || normStr(c.code)].join(';');
        })
        .filter(Boolean)
        .join('\n');
}

function studentsToLines(rows) {
    return (rows || [])
        .map(function (s) {
            const parts = [normStr(s.klasse), normStr(s.name), normStr(s.email).toLowerCase()];
            const ext = normStr(s.externalId);
            if (ext) parts.push('#id:' + ext);
            return parts.join(';');
        })
        .filter(Boolean)
        .join('\n');
}

/**
 * Kombiniert Org- + User-Payloads zu einem Import-Bundle (WebUntis-kompatible lines).
 * @param {{ org?: object, users?: object, orgId?: string, includeDeleted?: boolean, mock?: boolean }} input
 */
export function mapBipPayloadToImportBundle(input) {
    const inp = input && typeof input === 'object' ? input : {};
    const orgId = normStr(inp.orgId);
    const classes = mapBipOrgToClassRows(inp.org || {}, { orgId: orgId });
    const people = mapBipUsersToPersonRows(inp.users || {}, {
        orgId: orgId,
        includeDeleted: !!inp.includeDeleted
    });

    const bundle = emptyStammdatenImportBundle(ADAPTER_BIP_PORTAL);
    bundle.provenance = {
        source: 'bildungsportal',
        bip: true,
        mock: !!inp.mock,
        orgId: orgId || undefined
    };
    bundle.lines = {
        teachersLines: teachersToLines(people.teachers),
        studentsLines: studentsToLines(people.students),
        subjectsLines: '',
        classesLines: classesToLines(classes)
    };
    bundle.counts = {
        teachers: people.teachers.length,
        students: people.students.length,
        subjects: 0,
        classes: classes.length
    };
    bundle.meta = {
        maxTimechanged: people.maxTimechanged,
        skippedDeleted: people.skippedDeleted,
        schoolName: '',
        orgId: orgId
    };

    const orgs = Array.isArray(inp.org && inp.org.orgs) ? inp.org.orgs : [];
    const match = orgs.find(function (o) {
        return !orgId || normStr(o && o.orgid) === orgId;
    });
    if (match) {
        bundle.meta.schoolName = normStr(match.officialname || match.name || match.shortname);
        const otc = Number(match.timechanged) || 0;
        if (otc > bundle.meta.maxTimechanged) bundle.meta.maxTimechanged = otc;
    }

    bundle.teachers = people.teachers;
    bundle.students = people.students;
    bundle.classes = classes;
    bundle.rawPayload = { org: inp.org || null, users: inp.users || null };
    return bundle;
}

/**
 * Handoff-Payload für tenant-panel (gleiche shape wie WebUntis-lines).
 */
export function bipBundleToHandoffPayload(bundle, opts) {
    const b = bundle || emptyStammdatenImportBundle(ADAPTER_BIP_PORTAL);
    const o = opts || {};
    return {
        teachersLines: String((b.lines && b.lines.teachersLines) || ''),
        studentsLines: String((b.lines && b.lines.studentsLines) || ''),
        subjectsLines: String((b.lines && b.lines.subjectsLines) || ''),
        classesLines: String((b.lines && b.lines.classesLines) || ''),
        counts: Object.assign({}, b.counts || {}),
        skipTenantReview: !!o.skipTenantReview,
        meta: Object.assign({ adapterId: ADAPTER_BIP_PORTAL }, b.meta || {}, b.provenance || {})
    };
}

/**
 * Sync-Meta für Tenant-Settings (`setup.bipSync` / core).
 */
export function buildBipSyncState(prev, patch) {
    const p = prev && typeof prev === 'object' ? prev : {};
    const n = patch && typeof patch === 'object' ? patch : {};
    return {
        orgId: normStr(n.orgId != null ? n.orgId : p.orgId),
        lastTimechanged: Number(n.lastTimechanged != null ? n.lastTimechanged : p.lastTimechanged) || 0,
        lastSyncAt: normStr(n.lastSyncAt != null ? n.lastSyncAt : p.lastSyncAt),
        lastMode: normStr(n.lastMode != null ? n.lastMode : p.lastMode) || 'demo',
        lastCounts: n.lastCounts != null ? n.lastCounts : p.lastCounts || null
    };
}

if (typeof window !== 'undefined') {
    window.ms365BipStammdatenMap = {
        ADAPTER_BIP_PORTAL,
        BIP_SYNC_SETTINGS_KEY,
        mapBipOrgToClassRows,
        mapBipUsersToPersonRows,
        mapBipPayloadToImportBundle,
        bipBundleToHandoffPayload,
        buildBipSyncState
    };
}

/**
 * Querschnitts-Übersicht: gematchte Gruppen vs. lokale Stammlisten.
 * @file
 */
import { normEmailList } from './membership-reconcile.js';
import { studentBelongsToClassRow } from './class-student-match.js';
import { splitAdminEmailsByAudienceTier } from './administration-audience-logic.js';

import { notifyAppLocalDataChanged } from './app-local-data-notify.js';

const SCAN_STORAGE_KEY = 'ms365-hygiene-scan-v2';

function normStr(v) {
    return String(v ?? '').trim();
}

function normCode(v) {
    return normStr(v).toUpperCase();
}

function collectTeacherEmails(teachers) {
    return normEmailList(
        (Array.isArray(teachers) ? teachers : []).map(function (r) {
            return r && r.email;
        })
    );
}

function collectStudentEmails(students) {
    return normEmailList(
        (Array.isArray(students) ? students : []).map(function (r) {
            return r && r.email;
        })
    );
}

function collectAdminEmails(admin) {
    return normEmailList(
        (Array.isArray(admin) ? admin : []).map(function (r) {
            return r && r.email;
        })
    );
}

function emailsForClassCode(students, classCode, className, classTeam) {
    const row = { code: classCode, name: className };
    const seen = new Set();
    const out = [];
    (Array.isArray(students) ? students : []).forEach(function (s) {
        if (!studentBelongsToClassRow(s, row, classTeam)) return;
        const em = String((s && s.email) || '')
            .trim()
            .toLowerCase();
        if (!em || em.indexOf('@') === -1 || seen.has(em)) return;
        seen.add(em);
        out.push(em);
    });
    return out;
}

function deriveClassStableNick(cls) {
    if (!cls) return '';
    if (typeof globalThis !== 'undefined' && typeof globalThis.ms365DeriveClassStableMailNickname === 'function') {
        const d = String(globalThis.ms365DeriveClassStableMailNickname(cls.year || '', cls.code || '') || '')
            .trim()
            .replace(/[^a-zA-Z0-9]/g, '')
            .toLowerCase()
            .slice(0, 60);
        if (d) return d;
    }
    const y = normStr(cls.year);
    const yy = /^\d{4}$/.test(y) ? y : '';
    const tail = normCode(cls.code)
        .replace(/[^0-9A-Za-z]/g, '')
        .toLowerCase()
        .slice(0, 24);
    if (yy && tail) return ('jg' + yy + tail).toLowerCase().slice(0, 60);
    if (tail) return ('jg' + tail).toLowerCase().slice(0, 60);
    return '';
}

function sanitizeStableNick(raw) {
    return String(raw || '')
        .trim()
        .replace(/[^a-zA-Z0-9]/g, '')
        .toLowerCase()
        .slice(0, 60);
}

/**
 * Gleiche Zuordnung wie im Werkzeug Jahrgangsgruppen (Code + Abschlussjahr, sonst Alias).
 * @param {object|null} cls
 * @param {object[]} classTeams
 * @returns {object|null}
 */
export function findClassTeamForClass(cls, classTeams) {
    if (!cls) return null;
    const teams = Array.isArray(classTeams) ? classTeams : [];
    const code = normCode(cls.code);
    const year = normStr(cls.year);
    if (code) {
        for (let i = 0; i < teams.length; i++) {
            const team = teams[i];
            if (normCode(team && team.classCode) !== code) continue;
            if (year && team.abschlussJahr && String(team.abschlussJahr) !== year) continue;
            return team;
        }
    }
    const nick = deriveClassStableNick(cls);
    if (nick) {
        for (let k = 0; k < teams.length; k++) {
            if (sanitizeStableNick(teams[k] && teams[k].stableMailNickname) === nick) return teams[k];
        }
    }
    return null;
}

function classMatchKeyFromRow(cls) {
    const code = normCode(cls && cls.code);
    const name = normCode(cls && cls.name);
    return code || name || '';
}

/**
 * Graph-Gruppen-ID für eine Klasse: classTeams (Klassengruppen-Werkzeug), sonst Register-Abgleich.
 * @param {object|null} cls
 * @param {object[]} classTeams
 * @param {Record<string, { groupId?: string, notFound?: boolean }>} [classGroupMatchByKey]
 * @returns {string}
 */
export function resolveClassGraphGroupId(cls, classTeams, classGroupMatchByKey) {
    const team = findClassTeamForClass(cls, classTeams);
    const fromTeam = team && String(team.graphGroupId || '').trim();
    if (fromTeam) return fromTeam;
    const key = classMatchKeyFromRow(cls);
    const map =
        classGroupMatchByKey && typeof classGroupMatchByKey === 'object' ? classGroupMatchByKey : {};
    const m = key ? map[key] : null;
    if (m && normStr(m.groupId) && !m.notFound) return normStr(m.groupId);
    return '';
}

function normalizeClassTeamsFromContainer(container) {
    const raw =
        container && container.core && Array.isArray(container.core.classTeams) ? container.core.classTeams : [];
    if (
        typeof globalThis !== 'undefined' &&
        globalThis.ms365AppDataV2 &&
        typeof globalThis.ms365AppDataV2.normalizeCoreClassTeams === 'function'
    ) {
        return globalThis.ms365AppDataV2.normalizeCoreClassTeams(raw);
    }
    return raw;
}

/**
 * Verknüpfte Klassengruppen zählen – nur Einträge aus der aktuellen Klassenliste (keine verwaisten classTeams).
 * @param {object[]} classes
 * @param {object[]} classTeams
 * @param {Record<string, { groupId?: string, notFound?: boolean }>} [classGroupMatchByKey]
 * @returns {{ linked: number, total: number }}
 */
export function countLinkedClassTeamsForClasses(classes, classTeams, classGroupMatchByKey) {
    const list = Array.isArray(classes) ? classes : [];
    const teams = Array.isArray(classTeams) ? classTeams : [];
    const map =
        classGroupMatchByKey && typeof classGroupMatchByKey === 'object' ? classGroupMatchByKey : {};
    let linked = 0;
    list.forEach(function (cls) {
        if (resolveClassGraphGroupId(cls, teams, map)) linked += 1;
    });
    return { linked: linked, total: list.length };
}

/**
 * @param {object|null} container app-data-v2 container
 * @param {object|null} settings tenant settings snapshot
 * @returns {object[]}
 */
export function buildHygieneTargets(container, settings) {
    const s = settings && typeof settings === 'object' ? settings : {};
    const setup = container && container.setup ? container.setup : {};
    const matched = setup.matched && typeof setup.matched === 'object' ? setup.matched : {};
    const classGroupMatchByKey =
        setup.classGroupMatchByKey && typeof setup.classGroupMatchByKey === 'object'
            ? setup.classGroupMatchByKey
            : {};
    const classTeams = normalizeClassTeamsFromContainer(container);
    const classes = Array.isArray(s.classes) ? s.classes : [];
    const students = Array.isArray(s.students) ? s.students : [];
    const targets = [];

    function pushTarget(row) {
        if (!row || !row.id) return;
        targets.push(row);
    }

    const schuelerGid = matched.schuelerGroupId ? String(matched.schuelerGroupId).trim() : '';
    pushTarget({
        id: 'slg-schueler',
        category: 'sammelgruppe',
        label: 'Schüler:innen (Sammelgruppe)',
        groupId: schuelerGid || null,
        listCount: collectStudentEmails(s.students).length,
        toolHref: 'schueler-lehrer-gruppen.html?kind=schueler',
        reviewHint: 'Mitglieder vergleichen'
    });

    const lehrerGid = matched.lehrerGroupId ? String(matched.lehrerGroupId).trim() : '';
    pushTarget({
        id: 'slg-lehrer',
        category: 'sammelgruppe',
        label: 'Lehrer:innen (Sammelgruppe)',
        groupId: lehrerGid || null,
        listCount: collectTeacherEmails(s.teachers).length,
        toolHref: 'schueler-lehrer-gruppen.html?kind=lehrer',
        reviewHint: 'Mitglieder vergleichen'
    });

    const adminSplit = splitAdminEmailsByAudienceTier(
        s.admin || [],
        s.adminRoles || [],
        s.adminAudienceMemberships || []
    );
    const slGid = matched.schulleitungGroupId ? String(matched.schulleitungGroupId).trim() : '';
    pushTarget({
        id: 'verwaltung-schulleitung',
        category: 'sammelgruppe',
        label: 'Schulleitung (Sammelgruppe)',
        groupId: slGid || null,
        listCount: adminSplit.schulleitung.length,
        toolHref: 'verwaltung.html',
        reviewHint: 'Schulleitung → Mitglieder vergleichen'
    });

    const vwGid = matched.verwaltungGroupId ? String(matched.verwaltungGroupId).trim() : '';
    pushTarget({
        id: 'verwaltung',
        category: 'sammelgruppe',
        label: 'Verwaltung Personal (Sammelgruppe)',
        groupId: vwGid || null,
        listCount: adminSplit.verwaltung.length,
        toolHref: 'verwaltung.html',
        reviewHint: 'Verwaltung (Personal) → Mitglieder vergleichen'
    });

    const kvGid = matched.kvGroupId ? String(matched.kvGroupId).trim() : '';
    const kvEmails = [];
    const kvSeen = new Set();
    classes.forEach(function (cls) {
        if (!cls) return;
        const em = String(cls.headEmail || '')
            .trim()
            .toLowerCase();
        if (!em || em.indexOf('@') === -1 || kvSeen.has(em)) return;
        kvSeen.add(em);
        kvEmails.push(em);
    });
    pushTarget({
        id: 'klassenvorstaende',
        category: 'sammelgruppe',
        label: 'Klassenvorstände (Sammelgruppe)',
        groupId: kvGid || null,
        listCount: kvEmails.length,
        toolHref: 'klassenvorstaende.html',
        reviewHint: 'Mitglieder vergleichen / synchronisieren (Stammdaten › Klassen)'
    });

    classes.forEach(function (cls) {
        if (!cls) return;
        const code = normCode(cls.code);
        if (!code) return;
        const team = findClassTeamForClass(cls, classTeams);
        const gid = resolveClassGraphGroupId(cls, classTeams, classGroupMatchByKey);
        const labelParts = [cls.name || cls.code || code];
        if (cls.year) labelParts.push('Abschluss ' + cls.year);
        pushTarget({
            id: 'klasse-' + code,
            category: 'klasse',
            label: 'Klasse ' + labelParts.join(' · '),
            groupId: gid || null,
            listCount: emailsForClassCode(students, code, cls.name, team).length,
            toolHref: 'jahrgangsgruppen.html',
            reviewHint: 'Klasse wählen → Mitglieder vergleichen',
            classCode: code
        });
    });

    return targets;
}

/**
 * @param {object} target
 * @param {number|null} groupCount
 * @returns {'unmatched'|'unknown'|'ok'|'mismatch'|'empty-list'}
 */
export function hygieneStatusForTarget(target, groupCount) {
    const listN = typeof target.listCount === 'number' ? target.listCount : 0;
    const gid = target.groupId ? String(target.groupId).trim() : '';
    if (!gid) return 'unmatched';
    if (!listN) return 'empty-list';
    if (groupCount === null || groupCount === undefined || groupCount < 0) return 'unknown';
    return listN === groupCount ? 'ok' : 'mismatch';
}

/**
 * Status pro Hygiene-Ziel für Dashboard-Zeilen.
 * Wenn der Scan-Cache eine Gruppenzahl hat, wird der Status aus der **aktuellen**
 * Listenlänge und dieser Gruppenzahl neu berechnet (verhindert falsche „Abweichung“,
 * wenn sich Stammdaten seit dem Scan geändert haben oder der Status-String veraltet ist).
 * @returns {Record<string, ReturnType<typeof hygieneStatusForTarget>>}
 */
export function hygieneStatusByTargetId(container, settings) {
    const targets = buildHygieneTargets(container, settings);
    const cache = loadHygieneScanCache();
    /** @type {Record<string, ReturnType<typeof hygieneStatusForTarget>>} */
    const cachedStatusById = {};
    /** @type {Record<string, number>} */
    const cachedGroupCountById = {};
    if (cache && Array.isArray(cache.rows)) {
        cache.rows.forEach(function (r) {
            if (!r || !r.id) return;
            const id = String(r.id);
            if (r.status) cachedStatusById[id] = r.status;
            if (typeof r.groupCount === 'number' && r.groupCount >= 0) {
                cachedGroupCountById[id] = r.groupCount;
            }
        });
    }
    /** @type {Record<string, ReturnType<typeof hygieneStatusForTarget>>} */
    const out = {};
    targets.forEach(function (t) {
        const id = String(t.id || '').trim();
        if (!id) return;
        if (Object.prototype.hasOwnProperty.call(cachedGroupCountById, id)) {
            out[id] = hygieneStatusForTarget(t, cachedGroupCountById[id]);
            return;
        }
        if (cachedStatusById[id]) out[id] = cachedStatusById[id];
        else out[id] = hygieneStatusForTarget(t, null);
    });
    return out;
}

/**
 * @param {Array<ReturnType<typeof hygieneStatusForTarget>|null|undefined>} statuses
 * @returns {ReturnType<typeof hygieneStatusForTarget>|null}
 */
export function aggregateHygieneStatuses(statuses) {
    const list = (Array.isArray(statuses) ? statuses : []).filter(Boolean);
    if (!list.length) return null;
    if (list.some(function (s) {
        return s === 'mismatch';
    })) {
        return 'mismatch';
    }
    if (list.some(function (s) {
        return s === 'empty-list';
    })) {
        return 'empty-list';
    }
    if (list.every(function (s) {
        return s === 'ok';
    })) {
        return 'ok';
    }
    if (list.every(function (s) {
        return s === 'unmatched';
    })) {
        return 'unmatched';
    }
    if (list.some(function (s) {
        return s === 'unmatched';
    })) {
        return 'mismatch';
    }
    if (list.some(function (s) {
        return s === 'unknown';
    })) {
        return 'unknown';
    }
    return 'unknown';
}

/** @param {ReturnType<typeof hygieneStatusForTarget>|null} status */
export function hygieneStatusDashboardTone(status) {
    if (status === 'ok') return 'ok';
    if (status === 'mismatch' || status === 'empty-list') return 'warn';
    if (status === 'unmatched') return 'unmatched';
    return 'pending';
}

/** @param {ReturnType<typeof hygieneStatusForTarget>|null} status */
export function hygieneStatusDashboardHint(status) {
    if (status === 'ok') return 'Konsistent';
    if (status === 'mismatch') return 'Abweichung';
    if (status === 'unmatched') return 'Nicht verknüpft';
    if (status === 'empty-list') return 'Leere Liste';
    if (status === 'unknown') return 'Abgleich offen';
    return '';
}

/**
 * @param {object[]} targets
 * @param {Record<string, number>} groupCountsById groupId → count
 * @returns {object}
 */
export function summarizeHygieneScan(targets, groupCountsById) {
    const counts = { ok: 0, mismatch: 0, unmatched: 0, unknown: 0, emptyList: 0, matched: 0 };
    const rows = (Array.isArray(targets) ? targets : []).map(function (t) {
        const gid = t.groupId ? String(t.groupId).trim() : '';
        const groupN =
            gid && groupCountsById && Object.prototype.hasOwnProperty.call(groupCountsById, gid)
                ? groupCountsById[gid]
                : null;
        const status = hygieneStatusForTarget(t, groupN);
        if (gid) counts.matched += 1;
        if (status === 'ok') counts.ok += 1;
        else if (status === 'mismatch') counts.mismatch += 1;
        else if (status === 'unmatched') counts.unmatched += 1;
        else if (status === 'unknown') counts.unknown += 1;
        else if (status === 'empty-list') counts.emptyList += 1;
        return Object.assign({}, t, {
            groupCount: groupN,
            status: status
        });
    });
    return { rows: rows, counts: counts };
}

export function loadHygieneScanCache() {
    try {
        const raw = localStorage.getItem(SCAN_STORAGE_KEY);
        if (!raw) return null;
        const o = JSON.parse(raw);
        if (!o || typeof o !== 'object') return null;
        return o;
    } catch {
        return null;
    }
}

/**
 * @param {object} payload
 */
export function saveHygieneScanCache(payload) {
    try {
        localStorage.setItem(
            SCAN_STORAGE_KEY,
            JSON.stringify(
                Object.assign({}, payload, {
                    savedAt: new Date().toISOString()
                })
            )
        );
    } catch {
        /* ignore */
    }
    notifyAppLocalDataChanged('membership-hygiene-scan');
}

/**
 * Einzelne Gruppenzahl im Scan-Cache aktualisieren (z. B. nach Abgleich im Werkzeug),
 * damit das Dashboard nicht bei einer veralteten M365-Zahl hängen bleibt.
 * @param {string} targetIdOrGroupId – Hygiene-Ziel-ID (z. B. klassenvorstaende) oder Graph-Gruppen-ID
 * @param {number} groupCount
 * @param {{ listCount?: number }} [opts]
 * @returns {object|null} aktualisierter Cache oder null
 */
export function patchHygieneScanGroupCount(targetIdOrGroupId, groupCount, opts) {
    const key = String(targetIdOrGroupId || '').trim();
    const n = typeof groupCount === 'number' ? groupCount : -1;
    if (!key || n < 0) return null;
    const cache = loadHygieneScanCache();
    if (!cache || !Array.isArray(cache.rows) || !cache.rows.length) return null;
    const o = opts && typeof opts === 'object' ? opts : {};
    let changed = false;
    const rows = cache.rows.map(function (r) {
        if (!r) return r;
        const id = String(r.id || '').trim();
        const gid = String(r.groupId || '').trim();
        if (id !== key && gid !== key) return r;
        const listN =
            typeof o.listCount === 'number'
                ? o.listCount
                : typeof r.listCount === 'number'
                  ? r.listCount
                  : 0;
        const next = Object.assign({}, r, {
            listCount: listN,
            groupCount: n,
            status: hygieneStatusForTarget(
                Object.assign({}, r, { listCount: listN, groupId: gid || r.groupId }),
                n
            )
        });
        changed = true;
        return next;
    });
    if (!changed) return null;
    const counts = { ok: 0, mismatch: 0, unmatched: 0, unknown: 0, emptyList: 0, matched: 0 };
    rows.forEach(function (r) {
        if (!r) return;
        if (r.groupId) counts.matched += 1;
        if (r.status === 'ok') counts.ok += 1;
        else if (r.status === 'mismatch') counts.mismatch += 1;
        else if (r.status === 'unmatched') counts.unmatched += 1;
        else if (r.status === 'unknown') counts.unknown += 1;
        else if (r.status === 'empty-list') counts.emptyList += 1;
    });
    const payload = Object.assign({}, cache, {
        rows: rows,
        counts: counts,
        scannedAt: cache.scannedAt || new Date().toISOString()
    });
    saveHygieneScanCache(payload);
    return payload;
}

/**
 * @param {object} cfg
 * @param {() => object|null} cfg.loadContainer
 * @param {() => object|null} cfg.loadSettings
 * @param {() => Promise<string>} cfg.getGraphToken
 * @param {(token: string, groupId: string) => Promise<number>} cfg.fetchGroupMemberCount
 */
export async function runHygieneScan(cfg) {
    const loadContainer =
        cfg && typeof cfg.loadContainer === 'function' ? cfg.loadContainer : function () {
            return null;
        };
    const loadSettings =
        cfg && typeof cfg.loadSettings === 'function' ? cfg.loadSettings : function () {
            return null;
        };
    const container = loadContainer();
    const settings = loadSettings();
    const targets = buildHygieneTargets(container, settings);
    const matched = targets.filter(function (t) {
        return t.groupId;
    });
    const groupCountsById = {};
    if (matched.length && cfg && typeof cfg.getGraphToken === 'function' && typeof cfg.fetchGroupMemberCount === 'function') {
        const token = await cfg.getGraphToken();
        await Promise.all(
            matched.map(async function (t) {
                const gid = String(t.groupId || '').trim();
                if (!gid) return;
                try {
                    const n = await cfg.fetchGroupMemberCount(token, gid);
                    groupCountsById[gid] = typeof n === 'number' ? n : -1;
                } catch {
                    groupCountsById[gid] = -1;
                }
            })
        );
    }
    const summary = summarizeHygieneScan(targets, groupCountsById);
    const payload = {
        scannedAt: new Date().toISOString(),
        rows: summary.rows,
        counts: summary.counts
    };
    saveHygieneScanCache(payload);
    return payload;
}

const api = {
    buildHygieneTargets: buildHygieneTargets,
    findClassTeamForClass: findClassTeamForClass,
    countLinkedClassTeamsForClasses: countLinkedClassTeamsForClasses,
    hygieneStatusForTarget: hygieneStatusForTarget,
    hygieneStatusByTargetId: hygieneStatusByTargetId,
    aggregateHygieneStatuses: aggregateHygieneStatuses,
    hygieneStatusDashboardTone: hygieneStatusDashboardTone,
    hygieneStatusDashboardHint: hygieneStatusDashboardHint,
    summarizeHygieneScan: summarizeHygieneScan,
    loadHygieneScanCache: loadHygieneScanCache,
    saveHygieneScanCache: saveHygieneScanCache,
    patchHygieneScanGroupCount: patchHygieneScanGroupCount,
    runHygieneScan: runHygieneScan,
    SCAN_STORAGE_KEY: SCAN_STORAGE_KEY
};

if (typeof window !== 'undefined') {
    window.ms365MembershipHygiene = api;
}

export default api;

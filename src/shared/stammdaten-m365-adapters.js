/**
 * Adapter-Factories für den Stammdaten-M365-Drawer.
 * Persistenz bleibt in app-data-v2 / bestehender Tenant-Logik.
 */
import {
    getAudienceGroupGraphId,
    patchAudienceGroupGraphId,
    audienceGroupNamingDefaults
} from './tenant-admin-audience-m365.js';
import { collectEmailsForAudienceGroup } from './administration-audience-groups.js';
import { inferClassGroupKind, normalizeClassGroupKind } from './class-group-kind.js';
import { pickHeadFromGraphGroupOwners } from './class-list-enrich.js';

function drawerApi() {
    return typeof window !== 'undefined' ? window.ms365StammdatenM365Drawer : null;
}

function appData() {
    return typeof window !== 'undefined' ? window.ms365AppDataV2 : null;
}

function normStr(v) {
    return String(v ?? '').trim();
}

function normCode(v) {
    return normStr(v).toLowerCase();
}

function openDrawer(adapter) {
    const api = drawerApi();
    if (!api || typeof api.open !== 'function') {
        console.warn('[sd-m365-adapters] Drawer nicht geladen');
        return Promise.resolve();
    }
    return api.open(adapter);
}

function toastVia(ctx, msg) {
    if (ctx && typeof ctx.setSummary === 'function') {
        ctx.setSummary(String(msg || ''), 'ok');
        return;
    }
    console.info('[sd-m365]', msg);
}

function direktionEmails(ctx) {
    if (ctx && typeof ctx.getDirektionEmails === 'function') {
        return ctx.getDirektionEmails() || [];
    }
    if (ctx && typeof ctx.getAdminRoleEmails === 'function') {
        return ctx.getAdminRoleEmails() || [];
    }
    return [];
}

function teacherEmails(ctx) {
    if (!ctx || typeof ctx.getTeachersFromTextarea !== 'function') return [];
    return (ctx.getTeachersFromTextarea() || [])
        .map((r) => normStr(r && r.email).toLowerCase())
        .filter(Boolean);
}

function studentEmails(ctx) {
    if (!ctx || typeof ctx.getStudentsFromTextarea !== 'function') return [];
    return (ctx.getStudentsFromTextarea() || [])
        .map((r) => normStr(r && (r.email || r.mail)).toLowerCase())
        .filter(Boolean);
}

function schoolWideMemberEmails(ctx, kind) {
    if (kind === 'sga' && typeof ctx.getSgaEmails === 'function') return ctx.getSgaEmails() || [];
    if (kind === 'studentCouncil' && typeof ctx.getStudentCouncilEmails === 'function') {
        return ctx.getStudentCouncilEmails() || [];
    }
    if (kind === 'sga' && ctx.taSga) {
        return String(ctx.taSga.value || '')
            .split(/\r?\n/)
            .map((l) => normStr(l).toLowerCase())
            .filter((l) => l.includes('@'));
    }
    return [];
}

function sanitizeNick(ctx, raw) {
    if (ctx && ctx.graphApi && typeof ctx.graphApi().sanitizeUnifiedGroupMailNickname === 'function') {
        return ctx.graphApi().sanitizeUnifiedGroupMailNickname(raw);
    }
    const G = window.ms365GraphUnifiedGroups;
    if (G && typeof G.sanitizeUnifiedGroupMailNickname === 'function') {
        return G.sanitizeUnifiedGroupMailNickname(raw);
    }
    return String(raw || '')
        .toLowerCase()
        .replace(/[^a-z0-9]/g, '')
        .slice(0, 64);
}

function upsertCatalog(kind, code, group, mode) {
    const api = appData();
    if (!api || typeof api.upsertCatalogLink !== 'function') return;
    const gid = normStr(group && group.id);
    const groupKind = gid
        ? inferClassGroupKind(group) || normalizeClassGroupKind(group && group.groupKind) || 'unified'
        : '';
    api.upsertCatalogLink({
        kind,
        code: normCode(code),
        graphGroupId: gid,
        displayName: normStr(group && group.displayName),
        mailNickname: normStr(group && group.mailNickname),
        mode: gid ? mode || 'matched' : '',
        syncStatus: '',
        groupKind
    });
}

function removeCatalog(kind, code) {
    const api = appData();
    if (api && typeof api.removeCatalogLink === 'function') api.removeCatalogLink(kind, code);
}

function patchMatchedField(field, group) {
    const api = appData();
    if (!api || typeof api.patchSetup !== 'function') return;
    const gid = normStr(group && group.id) || null;
    api.patchSetup({ matched: { [field]: gid } });
}

/**
 * ARGE-Zeile → Drawer
 * @param {Record<string, any>} ctx
 * @param {{ code?: string, name?: string, headEmail?: string }} row
 */
export function openArgeM365Drawer(ctx, row) {
    const code = normCode(row && row.code);
    const name = normStr(row && row.name) || code || 'ARGE';
    const getLink = () =>
        typeof ctx.getArgeCatalogLink === 'function' ? ctx.getArgeCatalogLink(code) : null;
    const nick =
        typeof ctx.argeRowMailNickname === 'function'
            ? ctx.argeRowMailNickname(row)
            : sanitizeNick(ctx, 'arge-' + code);

    function liveArgeRow() {
        if (typeof ctx.getArgesFromTextarea === 'function') {
            const all = ctx.getArgesFromTextarea() || [];
            const hit = all.find((r) => normCode(r && r.code) === code);
            if (hit) return hit;
        }
        return row;
    }

    async function writeHeadFromOwnersIfEmpty(groupId) {
        const gid = normStr(groupId);
        if (!gid) return;
        const live = liveArgeRow();
        if (normStr(live && live.headEmail).indexOf('@') !== -1) return;
        const G = window.ms365GraphUnifiedGroups;
        if (!G || typeof G.fetchGroupOwners !== 'function' || typeof G.getGraphToken !== 'function') {
            return;
        }
        try {
            const token = await G.getGraphToken();
            const owners = await G.fetchGroupOwners(token, gid);
            const teachers =
                typeof ctx.getTeachersFromTextarea === 'function' ? ctx.getTeachersFromTextarea() : [];
            const pick =
                typeof ctx.pickHeadFromGraphGroupOwners === 'function'
                    ? ctx.pickHeadFromGraphGroupOwners
                    : pickHeadFromGraphGroupOwners;
            const head = pick(owners, teachers);
            if (!head || !head.headEmail) return;
            if (typeof ctx.getArgesFromTextarea !== 'function' || typeof ctx.setArgesTextareaFromRows !== 'function') {
                return;
            }
            const all = ctx.getArgesFromTextarea();
            const idx = all.findIndex((r) => normCode(r && r.code) === code);
            if (idx < 0) return;
            if (normStr(all[idx].headEmail).indexOf('@') !== -1) return;
            all[idx].headName = head.headName;
            all[idx].headEmail = head.headEmail;
            ctx.setArgesTextareaFromRows(all);
            if (typeof ctx.scheduleAutoSave === 'function') ctx.scheduleAutoSave();
            if (typeof ctx.renderArgesTableFromTextarea === 'function') ctx.renderArgesTableFromTextarea();
        } catch {
            /* optional */
        }
    }

    return openDrawer({
        title: name,
        sourceLabel: 'Stammdaten › ARGE › ' + (code || name),
        features: { syncMembers: false, importMembers: true, matchUi: true, linkNonUnified: true },
        importKind: 'lehrer',
        getGroupId: () => normStr(getLink() && getLink().graphGroupId),
        persistMatch: (g, mode) => {
            if (typeof ctx.upsertArgeCatalogLink === 'function') ctx.upsertArgeCatalogLink(code, g, '');
            else upsertCatalog('arge', code, g, mode);
            void writeHeadFromOwnersIfEmpty(g && g.id);
        },
        persistUnmatch: () => {
            if (typeof ctx.upsertArgeCatalogLink === 'function') ctx.upsertArgeCatalogLink(code, null, '');
            else removeCatalog('arge', code);
        },
        suggestMailNickname: () => nick,
        suggestDisplayName: () => name,
        canSearch: () => (code ? { ok: true } : { ok: false, message: 'Kürzel fehlt' }),
        canCreate: () => (code ? { ok: true } : { ok: false, message: 'Kürzel fehlt' }),
        ensureOwners: async (token, gid) => {
            const G = window.ms365GraphUnifiedGroups;
            const live = liveArgeRow();
            const owners = [normStr(live && live.headEmail).toLowerCase()].filter(Boolean);
            const dir = direktionEmails(ctx);
            const list = owners.length ? owners : dir;
            if (!list.length || !G) return;
            return G.ensureOwners(token, gid, list);
        },
        getExpectedMemberEmails: async () => {
            const live = liveArgeRow();
            const e = normStr(live && live.headEmail).toLowerCase();
            return e ? [e] : [];
        },
        toast: (msg) => toastVia(ctx, msg),
        onAfterLoad: (group) => {
            void writeHeadFromOwnersIfEmpty(group && group.id);
        },
        onChanged: () => {
            if (typeof ctx.renderArgesTableFromTextarea === 'function') ctx.renderArgesTableFromTextarea();
            if (typeof ctx.renderStatusOverview === 'function') ctx.renderStatusOverview();
        }
    });
}

/**
 * Fach-Zeile → Drawer
 */
export function openSubjectM365Drawer(ctx, row) {
    const code = normCode(row && row.code);
    const name = normStr(row && row.name) || code || 'Fach';
    const getLink = () =>
        typeof ctx.getSubjectCatalogLink === 'function' ? ctx.getSubjectCatalogLink(code) : null;
    let nick = code;
    if (typeof ctx.subjectGroupMailPrefixForDerive === 'function') {
        const pref = ctx.subjectGroupMailPrefixForDerive();
        nick = sanitizeNick(ctx, (pref ? pref + '-' : '') + code);
    } else {
        nick = sanitizeNick(ctx, 'fach-' + code);
    }

    return openDrawer({
        title: name,
        sourceLabel: 'Stammdaten › Fächer › ' + (code || name),
        features: { syncMembers: false, importMembers: true, matchUi: true, linkNonUnified: true },
        importKind: 'lehrer',
        getGroupId: () => normStr(getLink() && getLink().graphGroupId),
        persistMatch: (g, mode) => {
            if (typeof ctx.upsertSubjectCatalogLink === 'function') ctx.upsertSubjectCatalogLink(code, g);
            else upsertCatalog('subject', code, g, mode);
        },
        persistUnmatch: () => {
            if (typeof ctx.upsertSubjectCatalogLink === 'function') ctx.upsertSubjectCatalogLink(code, null);
            else removeCatalog('subject', code);
        },
        suggestMailNickname: () => nick,
        suggestDisplayName: () => name,
        canSearch: () => (code ? { ok: true } : { ok: false, message: 'Kürzel fehlt' }),
        canCreate: () => (code ? { ok: true } : { ok: false, message: 'Kürzel fehlt' }),
        toast: (msg) => toastVia(ctx, msg),
        onChanged: () => {
            if (typeof ctx.renderSubjectsTableFromTextarea === 'function') ctx.renderSubjectsTableFromTextarea();
            if (typeof ctx.renderStatusOverview === 'function') ctx.renderStatusOverview();
        }
    });
}

/**
 * Klassen-Zeile → Drawer
 */
export function openClassM365Drawer(ctx, row) {
    const key =
        typeof ctx.classMatchKey === 'function' ? ctx.classMatchKey(row) : normCode(row && row.code);
    const name = normStr(row && row.name) || key || 'Klasse';
    const getMatch = () =>
        typeof ctx.getClassGroupMatchByKey === 'function' ? ctx.getClassGroupMatchByKey(key) : null;
    const nick =
        typeof ctx.classRowMailNickname === 'function'
            ? ctx.classRowMailNickname(row)
            : sanitizeNick(ctx, key);

    return openDrawer({
        title: name,
        sourceLabel: 'Stammdaten › Klassen › ' + (key || name),
        features: { syncMembers: true, importMembers: true, matchUi: true, membershipReview: true },
        importKind: 'schueler',
        getGroupId: () => {
            const m = getMatch();
            return normStr((m && (m.groupId || m.graphGroupId)) || '');
        },
        persistMatch: (g, mode) => {
            if (typeof ctx.linkClassGroupMatch === 'function') {
                ctx.linkClassGroupMatch(row, g, { mode: mode || 'matched' });
            }
        },
        persistUnmatch: () => {
            if (typeof ctx.patchClassGroupMatchByKey === 'function') {
                ctx.patchClassGroupMatchByKey(key, {
                    groupId: '',
                    notFound: false,
                    checkedAt: new Date().toISOString()
                });
            }
        },
        suggestMailNickname: () => nick,
        suggestDisplayName: () => name,
        canSearch: () => (key ? { ok: true } : { ok: false, message: 'Klassenkürzel fehlt' }),
        canCreate: () => (key ? { ok: true } : { ok: false, message: 'Klassenkürzel fehlt' }),
        getExpectedMemberEmails: async () => {
            if (typeof ctx.getStudentEmailsForClassRow === 'function') {
                return ctx.getStudentEmailsForClassRow(row) || [];
            }
            if (!ctx.getStudentsFromTextarea) return [];
            const code = normCode(row && row.code);
            return (ctx.getStudentsFromTextarea() || [])
                .filter((s) => normCode(s && (s.classCode || s.klasse || s.class)) === code)
                .map((s) => normStr(s.email || s.mail).toLowerCase())
                .filter(Boolean);
        },
        toast: (msg) => toastVia(ctx, msg),
        onChanged: () => {
            if (typeof ctx.renderClassesTableFromTextarea === 'function') ctx.renderClassesTableFromTextarea();
            if (typeof ctx.renderStatusOverview === 'function') ctx.renderStatusOverview();
        }
    });
}

/**
 * Sammelgruppe Lehrer / Schüler / Klassenvorstände
 * @param {'lehrer'|'schueler'|'kv'|'klassenvorstaende'} kind
 */
export function openSammelgruppeM365Drawer(ctx, kind) {
    const raw = String(kind || '').toLowerCase();
    const k =
        raw === 'schueler' || raw === 'students'
            ? 'schueler'
            : raw === 'kv' || raw === 'klassenvorstaende' || raw === 'klassenvorstand'
              ? 'kv'
              : 'lehrer';
    const catalogCode = k === 'kv' ? 'klassenvorstaende' : k;
    const label = k === 'lehrer' ? 'Lehrer:innen' : k === 'schueler' ? 'Schüler:innen' : 'Klassenvorstände';
    const field = k === 'lehrer' ? 'lehrerGroupId' : k === 'schueler' ? 'schuelerGroupId' : 'kvGroupId';
    const tabLabel = k === 'lehrer' ? 'Lehrer' : k === 'schueler' ? 'Schüler' : 'Klassen';
    const matchCell =
        k === 'lehrer' ? ctx.lehrerGroupMatchCell : k === 'schueler' ? ctx.schuelerGroupMatchCell : ctx.kvGroupMatchCell;

    const getId = () => {
        if (k === 'lehrer' && typeof ctx.getLehrerSammelGroupId === 'function') {
            return ctx.getLehrerSammelGroupId();
        }
        if (k === 'schueler' && typeof ctx.getSchuelerSammelGroupId === 'function') {
            return ctx.getSchuelerSammelGroupId();
        }
        if (k === 'kv' && typeof ctx.getKvSammelGroupId === 'function') {
            return ctx.getKvSammelGroupId();
        }
        const setup = appData() && appData().getSetup ? appData().getSetup() : null;
        return normStr(setup && setup.matched && setup.matched[field]);
    };

    const nick =
        k === 'lehrer' && typeof ctx.expectedLehrerGroupMailNickname === 'function'
            ? ctx.expectedLehrerGroupMailNickname()
            : k === 'schueler' && typeof ctx.expectedSchuelerGroupMailNickname === 'function'
              ? ctx.expectedSchuelerGroupMailNickname()
              : k === 'kv' && typeof ctx.expectedKvGroupMailNickname === 'function'
                ? ctx.expectedKvGroupMailNickname()
                : sanitizeNick(ctx, catalogCode);
    const dn =
        k === 'lehrer' && typeof ctx.expectedLehrerGroupDisplayName === 'function'
            ? ctx.expectedLehrerGroupDisplayName()
            : k === 'schueler' && typeof ctx.expectedSchuelerGroupDisplayName === 'function'
              ? ctx.expectedSchuelerGroupDisplayName()
              : k === 'kv' && typeof ctx.expectedKvGroupDisplayName === 'function'
                ? ctx.expectedKvGroupDisplayName()
                : label;

    const memberEmails = () => {
        if (k === 'lehrer') return teacherEmails(ctx);
        if (k === 'schueler') return studentEmails(ctx);
        if (typeof ctx.collectKvEmailsFromClasses === 'function') return ctx.collectKvEmailsFromClasses() || [];
        return [];
    };

    return openDrawer({
        title: label + '-Sammelgruppe',
        sourceLabel: 'Stammdaten › ' + tabLabel + ' › Sammelgruppe',
        features: { syncMembers: true, membershipReview: true, importMembers: true, matchUi: true },
        importKind: k === 'schueler' ? 'schueler' : 'lehrer',
        getGroupId: getId,
        persistMatch: (g, mode) => {
            if (k === 'lehrer' && typeof ctx.patchLehrerSammelGroupId === 'function') {
                ctx.patchLehrerSammelGroupId(Object.assign({}, g, { mode: mode || 'matched' }));
            } else if (k === 'schueler' && typeof ctx.patchSchuelerSammelGroupId === 'function') {
                ctx.patchSchuelerSammelGroupId(Object.assign({}, g, { mode: mode || 'matched' }));
            } else if (k === 'kv' && typeof ctx.patchKvSammelGroupId === 'function') {
                ctx.patchKvSammelGroupId(Object.assign({}, g, { mode: mode || 'matched' }));
            } else {
                patchMatchedField(field, g);
                upsertCatalog('sammelgruppe', catalogCode, g, mode);
            }
        },
        persistUnmatch: () => {
            if (k === 'lehrer' && typeof ctx.patchLehrerSammelGroupId === 'function') {
                ctx.patchLehrerSammelGroupId(null);
            } else if (k === 'schueler' && typeof ctx.patchSchuelerSammelGroupId === 'function') {
                ctx.patchSchuelerSammelGroupId(null);
            } else if (k === 'kv' && typeof ctx.patchKvSammelGroupId === 'function') {
                ctx.patchKvSammelGroupId(null);
            } else {
                patchMatchedField(field, null);
                removeCatalog('sammelgruppe', catalogCode);
            }
            removeCatalog('sammelgruppe', catalogCode);
            if (matchCell && typeof ctx.setSingleGroupMatchStatus === 'function') {
                ctx.setSingleGroupMatchStatus(matchCell, null);
            }
        },
        suggestMailNickname: () => nick,
        suggestDisplayName: () => dn,
        getExpectedMemberEmails: async () => memberEmails(),
        ensureDirektionOwners: async (token, gid) => {
            const G = window.ms365GraphUnifiedGroups;
            const list = direktionEmails(ctx);
            if (!G || !list.length) return;
            return G.ensureOwners(token, gid, list);
        },
        toast: (msg) => toastVia(ctx, msg),
        onChanged: () => {
            if (k === 'lehrer' && typeof ctx.updateLehrerSammelGroupMatchActions === 'function') {
                ctx.updateLehrerSammelGroupMatchActions();
            }
            if (k === 'schueler' && typeof ctx.updateSchuelerSammelGroupMatchActions === 'function') {
                ctx.updateSchuelerSammelGroupMatchActions();
            }
            if (k === 'kv' && typeof ctx.updateKvSammelGroupMatchActions === 'function') {
                ctx.updateKvSammelGroupMatchActions();
            }
            if (typeof ctx.renderStatusOverview === 'function') ctx.renderStatusOverview();
        }
    });
}

/**
 * SV / SGA
 * @param {'sga'|'studentCouncil'} kind
 */
export function openSchoolWideM365Drawer(ctx, kind) {
    const isSga = kind === 'sga';
    const label = isSga ? 'SGA' : 'Schülervertretung';
    const source = isSga ? 'Stammdaten › SGA' : 'Stammdaten › Schülervertretung';
    const field = isSga ? 'sgaGroupId' : 'studentCouncilGroupId';

    const getId = () => {
        if (typeof ctx.getMatchedGroupId === 'function') return ctx.getMatchedGroupId(kind);
        const setup = appData() && appData().getSetup ? appData().getSetup() : null;
        return normStr(setup && setup.matched && setup.matched[field]);
    };

    const nick = isSga
        ? typeof ctx.expectedSgaGroupMailNickname === 'function'
            ? ctx.expectedSgaGroupMailNickname()
            : 'sga'
        : typeof ctx.expectedStudentCouncilGroupMailNickname === 'function'
          ? ctx.expectedStudentCouncilGroupMailNickname()
          : 'sv';
    const dn = isSga
        ? typeof ctx.expectedSgaGroupDisplayName === 'function'
            ? ctx.expectedSgaGroupDisplayName()
            : 'SGA'
        : typeof ctx.expectedStudentCouncilGroupDisplayName === 'function'
          ? ctx.expectedStudentCouncilGroupDisplayName()
          : 'Schülervertretung';

    return openDrawer({
        title: label,
        sourceLabel: source,
        features: { syncMembers: true, membershipReview: true, importMembers: true, matchUi: true },
        importKind: 'schueler',
        getGroupId: getId,
        persistMatch: (g, mode) => {
            if (typeof ctx.patchMatchedGroupId === 'function') ctx.patchMatchedGroupId(kind, g);
            else patchMatchedField(field, g);
        },
        persistUnmatch: () => {
            if (typeof ctx.patchMatchedGroupId === 'function') ctx.patchMatchedGroupId(kind, null);
            else patchMatchedField(field, null);
        },
        suggestMailNickname: () => nick,
        suggestDisplayName: () => dn,
        getExpectedMemberEmails: async () => schoolWideMemberEmails(ctx, kind),
        toast: (msg) => toastVia(ctx, msg),
        onChanged: () => {
            if (typeof ctx.updateSchoolWideGroupMatchActions === 'function') {
                ctx.updateSchoolWideGroupMatchActions();
            }
            if (typeof ctx.renderStatusOverview === 'function') ctx.renderStatusOverview();
        }
    });
}

/**
 * Verwaltung / Schulleitung (Audience)
 * @param {{ id: string, label?: string }} group
 * @param {{ memberships?: object[], schoolName?: string }} [opts]
 */
export function openAudienceM365Drawer(ctx, group, opts) {
    const g = group || {};
    const label = normStr(g.label) || g.id || 'Verwaltung';
    const schoolName = (opts && opts.schoolName) || '';
    const naming = audienceGroupNamingDefaults(g, schoolName);

    return openDrawer({
        title: label,
        sourceLabel: 'Stammdaten › Verwaltung › ' + label,
        features: { syncMembers: true, membershipReview: true, importMembers: true, matchUi: true },
        importKind: 'verwaltung',
        getGroupId: () => getAudienceGroupGraphId(g.id),
        persistMatch: (graphGroup, mode) => {
            patchAudienceGroupGraphId(g.id, Object.assign({}, graphGroup, { mode: mode || 'matched' }));
        },
        persistUnmatch: () => {
            patchAudienceGroupGraphId(g.id, null);
        },
        suggestMailNickname: () => naming.mailNick,
        suggestDisplayName: () => naming.displayName,
        getExpectedMemberEmails: async () => {
            const memberships = (opts && opts.memberships) || [];
            return collectEmailsForAudienceGroup(memberships, g.id) || [];
        },
        toast: (msg) => toastVia(ctx, msg),
        onChanged: () => {
            if (opts && typeof opts.onMatchChanged === 'function') opts.onMatchChanged();
            if (typeof ctx.renderStatusOverview === 'function') ctx.renderStatusOverview();
        }
    });
}

/**
 * Unterrichtsteam-Zeile (Unterrichtsbelegung) → Drawer
 * @param {Record<string, any>} ctx
 * @param {object} row
 */
export function openUnterrichtsteamM365Drawer(ctx, row) {
    const r0 = row || {};
    const katalog = typeof window !== 'undefined' ? window.ms365UnterrichtsteamsKatalog : null;
    const key =
        katalog && typeof katalog.rowStableKey === 'function'
            ? katalog.rowStableKey(r0)
            : normStr(r0.graphGroupId) ||
              normStr(r0.gruppenmail) ||
              [r0.klasse, r0.lehrerCode, r0.fach, r0.gruppe].filter(Boolean).join('|');

    const liveRow = () => {
        if (katalog && typeof katalog.findRowByKeyOrQuery === 'function') {
            return katalog.findRowByKeyOrQuery(key) || r0;
        }
        return r0;
    };

    const title =
        normStr(r0.teamName) ||
        [normStr(r0.klasse), normStr(r0.fach), normStr(r0.lehrerCode)].filter(Boolean).join(' · ') ||
        'Unterrichtsteam';

    return openDrawer({
        title: title,
        sourceLabel: 'Stammdaten › Unterrichtsteams',
        features: { syncMembers: true, membershipReview: true, importMembers: true, matchUi: true },
        importKind: 'lehrer',
        getGroupId: () => normStr(liveRow().graphGroupId),
        persistMatch: (g) => {
            if (katalog && typeof katalog.applyDrawerMatch === 'function') {
                katalog.applyDrawerMatch(key, g || {});
            }
        },
        persistUnmatch: () => {
            if (katalog && typeof katalog.applyDrawerUnmatch === 'function') {
                katalog.applyDrawerUnmatch(key);
            }
        },
        suggestMailNickname: () => sanitizeNick(ctx, liveRow().gruppenmail || 'unterrichtsteam'),
        suggestDisplayName: () => normStr(liveRow().teamName) || title,
        getExpectedMemberEmails: async () => {
            const em = normStr(liveRow().lehrerEmail).toLowerCase();
            return em && em.includes('@') ? [em] : [];
        },
        toast: (msg) => toastVia(ctx, msg),
        onChanged: () => {
            if (katalog && typeof katalog.reload === 'function') katalog.reload();
            if (typeof ctx.renderStatusOverview === 'function') ctx.renderStatusOverview();
        }
    });
}

/**
 * Deep-Link: ?m365=arge:CODE | subject:CODE | class:KEY | unterrichtsteam:KEY | lehrer | schueler | kv | sga | sv | schulleitung | verwaltung | audience:ID
 */
export function parseM365DeepLinkParam(raw) {
    const v = normStr(raw);
    if (!v) return null;
    const lower = v.toLowerCase();
    if (lower === 'lehrer' || lower === 'teachers') return { type: 'sammel', kind: 'lehrer' };
    if (lower === 'schueler' || lower === 'students') return { type: 'sammel', kind: 'schueler' };
    if (lower === 'kv' || lower === 'klassenvorstaende' || lower === 'klassenvorstand') {
        return { type: 'sammel', kind: 'kv' };
    }
    if (lower === 'sga') return { type: 'schoolWide', kind: 'sga' };
    if (lower === 'sv' || lower === 'studentcouncil' || lower === 'schuelervertretung') {
        return { type: 'schoolWide', kind: 'studentCouncil' };
    }
    if (lower === 'schulleitung') return { type: 'audience', id: 'schulleitung' };
    if (lower === 'verwaltung') return { type: 'audience', id: 'verwaltung' };
    const m = v.match(/^(arge|subject|fach|class|klasse|audience|unterrichtsteam|kursteam)\s*[:=]\s*(.+)$/i);
    if (m) {
        const t = m[1].toLowerCase();
        const code = normStr(m[2]);
        if (t === 'arge') return { type: 'arge', code };
        if (t === 'subject' || t === 'fach') return { type: 'subject', code };
        if (t === 'class' || t === 'klasse') return { type: 'class', code };
        if (t === 'audience') return { type: 'audience', id: code };
        if (t === 'unterrichtsteam' || t === 'kursteam') return { type: 'unterrichtsteam', code };
    }
    return { type: 'open', code: v };
}

/**
 * @param {Record<string, any>} ctx
 * @param {string} [param]
 */
export async function consumeM365DeepLink(ctx, param) {
    const parsed = parseM365DeepLinkParam(param != null ? param : new URLSearchParams(location.search).get('m365'));
    if (!parsed) return false;

    if (parsed.type === 'sammel') {
        await openSammelgruppeM365Drawer(ctx, parsed.kind);
        return true;
    }
    if (parsed.type === 'schoolWide') {
        await openSchoolWideM365Drawer(ctx, parsed.kind);
        return true;
    }
    if (parsed.type === 'arge') {
        const rows = typeof ctx.getArgesFromTextarea === 'function' ? ctx.getArgesFromTextarea() : [];
        const row = rows.find((r) => normCode(r && r.code) === normCode(parsed.code)) || {
            code: parsed.code,
            name: parsed.code
        };
        await openArgeM365Drawer(ctx, row);
        return true;
    }
    if (parsed.type === 'subject') {
        const rows = typeof ctx.getSubjectsFromTextarea === 'function' ? ctx.getSubjectsFromTextarea() : [];
        const row = rows.find((r) => normCode(r && r.code) === normCode(parsed.code)) || {
            code: parsed.code,
            name: parsed.code
        };
        await openSubjectM365Drawer(ctx, row);
        return true;
    }
    if (parsed.type === 'class') {
        const rows = typeof ctx.getClassesFromTextarea === 'function' ? ctx.getClassesFromTextarea() : [];
        const row =
            rows.find((r) => {
                const key = typeof ctx.classMatchKey === 'function' ? ctx.classMatchKey(r) : normCode(r && r.code);
                return normCode(key) === normCode(parsed.code);
            }) || { code: parsed.code, name: parsed.code };
        await openClassM365Drawer(ctx, row);
        return true;
    }
    if (parsed.type === 'unterrichtsteam') {
        if (typeof ctx.refreshUnterrichtsteamsPanel === 'function') {
            await ctx.refreshUnterrichtsteamsPanel();
        }
        const katalog = typeof window !== 'undefined' ? window.ms365UnterrichtsteamsKatalog : null;
        const row =
            katalog && typeof katalog.findRowByKeyOrQuery === 'function'
                ? katalog.findRowByKeyOrQuery(parsed.code)
                : null;
        await openUnterrichtsteamM365Drawer(ctx, row || { teamName: parsed.code, gruppenmail: parsed.code });
        return true;
    }
    if (parsed.type === 'audience') {
        await openAudienceM365Drawer(
            ctx,
            { id: parsed.id, label: parsed.id === 'schulleitung' ? 'Schulleitung' : 'Verwaltung' },
            {
                schoolName: typeof ctx.getSchoolName === 'function' ? ctx.getSchoolName() : '',
                memberships: []
            }
        );
        return true;
    }
    return false;
}

export function createManageButton(opts) {
    const api = drawerApi();
    if (api && typeof api.createManageButton === 'function') return api.createManageButton(opts);
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'mini-btn sd-m365-manage-btn';
    btn.textContent = (opts && opts.label) || 'Verwalten';
    return btn;
}

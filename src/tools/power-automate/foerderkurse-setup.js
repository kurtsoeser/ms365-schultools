/**
 * Förderkurse IT-Setup: 3-Schritt-Assistent (Konten → Liste → Flow) + Legacy-ZIP.
 */
import {
    LIST_TITLE_DEFAULT,
    DEFAULT_DAUER_MINUTEN
} from '../foerderkurse-planer/foerderkurse-planer-schema.js';
import {
    resolveFkSite,
    resolveFkContext,
    createListIfMissing
} from '../foerderkurse-planer/foerderkurse-planer-graph.js';
import {
    mountFkEntraPermHost,
    persistFkPickersToStorage,
    loadFkPermissionsConfig,
    formatFkAudienceSummary,
    fkAudienceHasGrant
} from '../foerderkurse-planer/foerderkurse-permissions-ui.js';
import {
    applyFoerderkurseListPermissions,
    reapplyFoerderkurseListPermissions,
    grantFoerderkurseStammdatenCatalogRead
} from '../foerderkurse-planer/foerderkurse-list-permissions.js';
import {
    ensureSchoolStammdatenShellLists,
    healthSchoolStammdatenShellLists,
    resolveStammdatenSpoListTitlesFromWindow,
    seedSchoolStammdatenListsFromLocal,
    fetchSchoolStammdatenFromSite,
    loadLocalSchoolStammdatenFromWindow,
    defaultStammdatenSpoListTitles
} from '../../shared/school-stammdaten-spo-lists.js';
import { createItSetupWizardController } from '../../shared/it-setup-shell.js';
import { wireFlowSetupEmailPickers } from '../../shared/flow-setup-email-pickers.js';
import { bindPortalApplicationLinks } from '../../shared/portal-app-link.js';

const GRAPH_SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Sites.ReadWrite.All'
];

function spoGraph() {
    const api = typeof window !== 'undefined' ? window.ms365SpoGraph : null;
    if (!api) throw new Error('SharePoint-Graph-Hilfen nicht geladen (spo-graph-shared).');
    return api;
}

async function graphToken() {
    return await spoGraph().getGraphToken(GRAPH_SCOPES);
}

function previewLines(rows, mapFn, emptyLabel) {
    const list = Array.isArray(rows) ? rows : [];
    if (!list.length) {
        return '<p class="fk-listen-preview__empty">' + escapeHtml(emptyLabel) + '</p>';
    }
    const shown = list.slice(0, 8).map(mapFn).filter(Boolean);
    const more = list.length > shown.length ? list.length - shown.length : 0;
    return (
        '<ul class="fk-listen-preview__list">' +
        shown.map((t) => '<li>' + escapeHtml(t) + '</li>').join('') +
        (more ? '<li class="muted">… +' + more + ' weitere</li>' : '') +
        '</ul>'
    );
}

/**
 * @param {{
 *   report?: { title: string, ok: boolean, detail: string, key: string, itemCount?: number, state?: string }[],
 *   foerder?: { id?: string, title?: string, ok?: boolean, detail?: string, itemCount?: number }|null,
 *   local?: { teachers?: unknown[], classes?: unknown[], subjects?: unknown[] },
 *   live?: { teachers?: unknown[], classes?: unknown[], subjects?: unknown[], missing?: string[] }|null
 * }} payload
 */
function renderListenDashboard(payload) {
    const p = payload || {};
    const host = document.getElementById('fkStammdatenHealth');
    const preview = document.getElementById('fkListenPreview');
    const titles = defaultStammdatenSpoListTitles();
    const report = Array.isArray(p.report) ? p.report.slice() : [];
    if (p.foerder) {
        report.push({
            key: 'foerderkurse',
            title: p.foerder.title || 'Foerderkurse',
            ok: p.foerder.ok !== false && !!p.foerder.id,
            detail: p.foerder.detail || (p.foerder.id ? 'Arbeitsliste bereit' : 'fehlt'),
            itemCount: p.foerder.itemCount,
            state: p.foerder.id ? (p.foerder.ok === false ? 'warn' : 'ok') : 'missing'
        });
    }

    if (host) {
        if (!report.length) {
            host.innerHTML =
                '<p class="muted" style="margin:0;font-size:0.92em;">Noch keine Prüfung – „Status prüfen“ oder „Listen anlegen“.</p>';
        } else {
            host.innerHTML = report
                .map((r) => {
                    const missing = /fehlt/i.test(String(r.detail || '')) || r.state === 'missing';
                    const empty = r.ok === false && !missing;
                    const cls = missing ? 'is-missing' : r.ok ? 'is-ok' : 'is-warn';
                    const badge = missing ? 'fehlt' : r.ok ? 'bereit' : 'leer / prüfen';
                    const count =
                        r.itemCount != null && Number.isFinite(Number(r.itemCount))
                            ? Number(r.itemCount) + ' Zeilen'
                            : '';
                    return (
                        '<article class="fk-listen-card ' +
                        cls +
                        '">' +
                        '<div class="fk-listen-card__top">' +
                        '<strong>' +
                        escapeHtml(r.title || r.key) +
                        '</strong>' +
                        '<span class="fk-listen-card__badge">' +
                        escapeHtml(badge) +
                        '</span>' +
                        '</div>' +
                        '<p class="fk-listen-card__detail">' +
                        escapeHtml(r.detail || '') +
                        (count ? ' · ' + escapeHtml(count) : '') +
                        '</p>' +
                        '</article>'
                    );
                })
                .join('');
        }
    }

    if (preview) {
        const local = p.local || {};
        const live = p.live || {};
        const localTeachers = Array.isArray(local.teachers) ? local.teachers : [];
        const localClasses = Array.isArray(local.classes) ? local.classes : [];
        const localSubjects = Array.isArray(local.subjects) ? local.subjects : [];
        const liveTeachers = Array.isArray(live.teachers) ? live.teachers : [];
        const liveClasses = Array.isArray(live.classes) ? live.classes : [];
        const liveSubjects = Array.isArray(live.subjects) ? live.subjects : [];
        preview.innerHTML =
            '<div class="fk-listen-preview__col">' +
            '<h5>Lokal (wird bei leeren Listen geschrieben)</h5>' +
            '<p class="muted fk-listen-preview__counts">' +
            localTeachers.length +
            ' Lehrkräfte · ' +
            localClasses.length +
            ' Klassen · ' +
            localSubjects.length +
            ' Fächer</p>' +
            '<div class="fk-listen-preview__block"><span class="fk-listen-preview__label">' +
            escapeHtml(titles.lehrer) +
            '</span>' +
            previewLines(
                localTeachers,
                (t) =>
                    String((t && (t.name || t.code)) || '') +
                    (t && t.email ? ' · ' + t.email : ''),
                'Keine lokalen Lehrkräfte'
            ) +
            '</div>' +
            '<div class="fk-listen-preview__block"><span class="fk-listen-preview__label">' +
            escapeHtml(titles.klassen) +
            '</span>' +
            previewLines(
                localClasses,
                (c) => String((c && (c.code || c.name)) || ''),
                'Keine lokalen Klassen'
            ) +
            '</div>' +
            '<div class="fk-listen-preview__block"><span class="fk-listen-preview__label">' +
            escapeHtml(titles.faecher) +
            '</span>' +
            previewLines(
                localSubjects,
                (s) =>
                    String((s && (s.code || s.name)) || '') +
                    (s && s.name && s.code ? ' · ' + s.name : ''),
                'Keine lokalen Fächer'
            ) +
            '</div>' +
            '</div>' +
            '<div class="fk-listen-preview__col">' +
            '<h5>SharePoint (aktuell auf der Site)</h5>' +
            '<p class="muted fk-listen-preview__counts">' +
            liveTeachers.length +
            ' Lehrkräfte · ' +
            liveClasses.length +
            ' Klassen · ' +
            liveSubjects.length +
            ' Fächer</p>' +
            '<div class="fk-listen-preview__block"><span class="fk-listen-preview__label">' +
            escapeHtml(titles.lehrer) +
            '</span>' +
            previewLines(
                liveTeachers,
                (t) =>
                    String((t && (t.name || t.code)) || '') +
                    (t && t.email ? ' · ' + t.email : ''),
                'Liste leer oder nicht lesbar'
            ) +
            '</div>' +
            '<div class="fk-listen-preview__block"><span class="fk-listen-preview__label">' +
            escapeHtml(titles.klassen) +
            '</span>' +
            previewLines(
                liveClasses,
                (c) => String((c && (c.code || c.name)) || ''),
                'Liste leer oder nicht lesbar'
            ) +
            '</div>' +
            '<div class="fk-listen-preview__block"><span class="fk-listen-preview__label">' +
            escapeHtml(titles.faecher) +
            '</span>' +
            previewLines(
                liveSubjects,
                (s) =>
                    String((s && (s.code || s.name)) || '') +
                    (s && s.name && s.code ? ' · ' + s.name : ''),
                'Liste leer oder nicht lesbar'
            ) +
            '</div>' +
            '</div>';
    }
}

/** @deprecated Alias – Setup nutzt renderListenDashboard */
function renderStammdatenHealth(report, foerderList) {
    renderListenDashboard({ report, foerder: foerderList });
}

async function probeListenStatus(opts) {
    const silent = !!(opts && opts.silent);
    const cfg = readForm();
    if (!cfg.siteUrl) throw new Error('Site-URL fehlt.');
    if (!silent) log('Listenstatus prüfen…');
    const base = await resolveFkSite(cfg.siteUrl);
    const G = spoGraph();
    const tok = await graphToken();
    const titles = resolveStammdatenSpoListTitlesFromWindow();
    const localRaw = loadLocalSchoolStammdatenFromWindow();
    let localSubjects = [];
    try {
        const ts =
            typeof window.ms365TenantSettingsLoad === 'function'
                ? window.ms365TenantSettingsLoad() || {}
                : {};
        localSubjects = Array.isArray(ts.subjects) ? ts.subjects : [];
    } catch {
        localSubjects = [];
    }
    const local = {
        teachers: localRaw.teachers || [],
        classes: localRaw.classes || [],
        subjects: localSubjects
    };

    const report = await healthSchoolStammdatenShellLists({
        token: tok,
        siteId: base.siteId,
        graph: G,
        titles
    });

    let live = { teachers: [], classes: [], subjects: [], missing: [] };
    try {
        live = await fetchSchoolStammdatenFromSite({
            token: tok,
            siteId: base.siteId,
            siteWebUrl: base.webUrl,
            graph: G,
            titles
        });
    } catch (e) {
        if (!silent) {
            log('Hinweis Live-Lesen: ' + (e && e.message ? e.message : e));
        }
    }

    let foerder = {
        id: cfg.listId || '',
        title: cfg.listName || LIST_TITLE_DEFAULT,
        ok: false,
        detail: 'noch nicht angelegt',
        itemCount: undefined
    };
    try {
        if (cfg.listId || cfg.listName) {
            const ctx = await resolveFkContext(cfg.siteUrl, {
                listName: cfg.listName,
                listId: cfg.listId
            });
            foerder = {
                id: ctx.list && ctx.list.id ? String(ctx.list.id) : '',
                title: (ctx.list && ctx.list.title) || cfg.listName || LIST_TITLE_DEFAULT,
                ok: !!(ctx.list && ctx.list.id),
                detail: ctx.list && ctx.list.id ? 'Arbeitsliste vorhanden' : 'fehlt',
                itemCount: undefined
            };
            if (foerder.id && !cfg.listId) {
                cfg.listId = foerder.id;
                saveCfg(cfg);
                writeForm(cfg);
            }
        }
    } catch {
        foerder.detail = 'fehlt oder nicht lesbar';
        foerder.ok = false;
    }

    renderListenDashboard({ report, foerder, local, live });
    if (!silent) {
        const bad = report.filter((r) => !r.ok);
        log(
            'Status: ' +
                report.map((r) => r.title + '=' + (r.ok ? 'ok' : r.detail)).join('; ') +
                (foerder.id ? '; Foerderkurse=ok' : '; Foerderkurse=offen')
        );
        if (bad.length) {
            log('Hinweis: ' + bad.map((r) => r.title + ' (' + r.detail + ')').join('; '));
        }
        toast('Listenstatus aktualisiert.');
    }
    return { report, foerder, local, live };
}

const STORAGE_KEY = 'ms365-fk-setup-v1';
const SITE_KEY = 'ms365-fk-planer-site-v1';
const STEP_KEY = 'ms365-fk-setup-step-v2';
const TEMPLATE_BASE = '../assets/power-automate/foerderkurse';
const FLOW_ASSET_ID = 'e2a91c84-7b3f-4d2e-9a15-6c8d0f4e2b71';

const SOURCE = {
    siteUrl: 'https://placeholder.sharepoint.com/sites/MS365-Foerderkurse',
    listId: 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee',
    emailKoordinator: 'koordinator@ms365.schule',
    emailMailbox: 'foerderkurse@ms365.schule',
    connectionOwner: 'kurt@kurtsoeser.at'
};

function $(id) {
    return document.getElementById(id);
}

function log(msg) {
    const el = $('fkLog');
    if (!el) return;
    el.textContent += (el.textContent ? '\n' : '') + msg;
    el.scrollTop = el.scrollHeight;
    const details = el.closest('details');
    if (details) details.open = true;
}

function toast(m) {
    if (typeof window.ms365ToastOrAlert === 'function') window.ms365ToastOrAlert(m);
    else window.alert(m);
}

function replaceAll(haystack, needle, replacement) {
    if (!needle) return haystack;
    return String(haystack).split(needle).join(replacement);
}

function loadCfg() {
    let cfg = {};
    try {
        cfg = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}') || {};
    } catch {
        cfg = {};
    }
    if (!cfg.siteUrl) {
        try {
            const site = String(localStorage.getItem(SITE_KEY) || '')
                .trim()
                .replace(/\/$/, '');
            if (site) cfg.siteUrl = site;
        } catch {
            /* ignore */
        }
    }
    return cfg;
}

function saveCfg(cfg) {
    try {
        const next = cfg || {};
        localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
        if (next.siteUrl) {
            localStorage.setItem(SITE_KEY, String(next.siteUrl).replace(/\/$/, ''));
        }
        if (
            typeof window !== 'undefined' &&
            window.ms365BrowserBackup &&
            typeof window.ms365BrowserBackup.notifyLocalDataChanged === 'function'
        ) {
            window.ms365BrowserBackup.notifyLocalDataChanged('foerderkurse');
        }
    } catch {
        /* ignore */
    }
}

function persistFromForm() {
    const cfg = readForm();
    saveCfg(cfg);
    updateGlanceValues(cfg);
    refreshSummary();
    return cfg;
}

function readForm() {
    return {
        siteUrl: String(($('fkSiteUrl') && $('fkSiteUrl').value) || '')
            .trim()
            .replace(/\/$/, ''),
        listName: String(($('fkListName') && $('fkListName').value) || '').trim() || LIST_TITLE_DEFAULT,
        listId: String(($('fkListId') && $('fkListId').value) || '').trim(),
        emailKoordinator: String(($('fkEmailKoordinator') && $('fkEmailKoordinator').value) || '')
            .trim()
            .toLowerCase(),
        emailMailbox: String(($('fkEmailMailbox') && $('fkEmailMailbox').value) || '')
            .trim()
            .toLowerCase(),
        flowServiceAccount: String(($('fkFlowAccount') && $('fkFlowAccount').value) || '')
            .trim()
            .toLowerCase(),
        defaultDauerMinuten:
            Number(($('fkDauer') && $('fkDauer').value) || DEFAULT_DAUER_MINUTEN) || DEFAULT_DAUER_MINUTEN,
        flowDisplayName:
            String(($('fkFlowName') && $('fkFlowName').value) || '').trim() ||
            'Foerderkurse - Genehmigungsprozess (Hybrid v2)',
        mailAsTechnikUser: !($('fkMailAsTechnikUser') && !$('fkMailAsTechnikUser').checked)
    };
}

function writeForm(cfg) {
    if (!cfg) return;
    if ($('fkSiteUrl') && cfg.siteUrl) $('fkSiteUrl').value = cfg.siteUrl;
    if ($('fkListName') && cfg.listName) $('fkListName').value = cfg.listName;
    if ($('fkListId') && cfg.listId) $('fkListId').value = cfg.listId;
    if ($('fkEmailKoordinator') && cfg.emailKoordinator) {
        $('fkEmailKoordinator').value = cfg.emailKoordinator;
    }
    if ($('fkEmailMailbox') && cfg.emailMailbox) $('fkEmailMailbox').value = cfg.emailMailbox;
    if ($('fkFlowAccount') && cfg.flowServiceAccount) {
        $('fkFlowAccount').value = cfg.flowServiceAccount;
    }
    if ($('fkDauer') && cfg.defaultDauerMinuten) $('fkDauer').value = cfg.defaultDauerMinuten;
    if ($('fkFlowName') && cfg.flowDisplayName) $('fkFlowName').value = cfg.flowDisplayName;
    if ($('fkMailAsTechnikUser')) {
        $('fkMailAsTechnikUser').checked = cfg.mailAsTechnikUser !== false;
    }
}

function effectiveFlowAccount(cfg) {
    const explicit = String((cfg && cfg.flowServiceAccount) || '')
        .trim()
        .toLowerCase();
    if (explicit) return explicit;
    return String((cfg && cfg.emailMailbox) || '')
        .trim()
        .toLowerCase();
}

function refreshSummary() {
    const el = $('fkFlowSummary');
    if (!el) return;
    const cfg = readForm();
    const flowAccount = effectiveFlowAccount(cfg);
    const perms = loadFkPermissionsConfig();
    el.innerHTML = [
        ['Site', cfg.siteUrl || '—'],
        ['Liste', cfg.listName + (cfg.listId ? ' (' + cfg.listId + ')' : '')],
        ['Koordinator', cfg.emailKoordinator || '—'],
        [
            'Absender',
            cfg.mailAsTechnikUser !== false
                ? flowAccount || '— (Technik-Konto)'
                : cfg.emailMailbox || '—'
        ],
        ['Technik-Konto', flowAccount || '—'],
        ['Dauer', String(cfg.defaultDauerMinuten) + ' Min.'],
        [
            'Vollzugriff',
            perms.skipPerms
                ? 'übersprungen'
                : formatFkAudienceSummary({
                      groups: perms.adminGroups,
                      users: perms.adminUsers
                  })
        ],
        [
            'Gesamtliste',
            perms.skipPerms
                ? 'übersprungen'
                : formatFkAudienceSummary({
                      groups: perms.leserGroups,
                      users: perms.leserUsers
                  })
        ],
        [
            'Antrag stellen',
            perms.skipPerms
                ? 'übersprungen'
                : formatFkAudienceSummary({
                      groups: perms.einreicherGroups,
                      users: perms.einreicherUsers
                  })
        ]
    ]
        .map(([label, value]) => '<li><strong>' + label + ':</strong> ' + escapeHtml(value) + '</li>')
        .join('');
}

function escapeHtml(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function updateGlanceValues(cfg) {
    const root = document.getElementById('fkSetupGlance');
    if (!root) return;
    const cards = root.querySelectorAll('[data-fk-setup-step]');
    const perms = loadFkPermissionsConfig();
    const step1Ok = !!(cfg.emailKoordinator && effectiveFlowAccount(cfg));
    const step2Ok =
        !!perms.skipPerms ||
        (fkAudienceHasGrant(perms, 'admin') &&
            fkAudienceHasGrant(perms, 'leser') &&
            fkAudienceHasGrant(perms, 'einreicher'));
    const step3Ok = !!(cfg.siteUrl && cfg.listId);
    const step4Ok = !!localStorage.getItem('ms365-pa-done-foerderkurse');
    [step1Ok, step2Ok, step3Ok, step4Ok].forEach((ok, i) => {
        const card = cards[i];
        if (!card) return;
        const val = card.querySelector('[data-it-setup-glance-value]');
        if (val) val.textContent = ok ? 'OK' : 'Offen';
        card.classList.toggle('is-warn', !ok);
        card.classList.toggle('is-ok', ok);
    });
}

function permsOptsFromForm(cfg) {
    const perms = persistFkPickersToStorage();
    return {
        ...perms,
        emailKoordinator: cfg.emailKoordinator,
        flowAccount: effectiveFlowAccount(cfg)
    };
}

async function ensureList() {
    const cfg = readForm();
    if (!cfg.siteUrl) throw new Error('Site-URL fehlt.');
    const perms = persistFkPickersToStorage();
    if (
        !perms.skipPerms &&
        (!fkAudienceHasGrant(perms, 'admin') ||
            !fkAudienceHasGrant(perms, 'leser') ||
            !fkAudienceHasGrant(perms, 'einreicher'))
    ) {
        throw new Error(
            'Für Rechte: je Stufe Gruppe oder Person(en) wählen (Vollzugriff, Gesamtliste, Antrag stellen) – oder „Rechte überspringen“.'
        );
    }
    log('Site auflösen…');
    const base = await resolveFkSite(cfg.siteUrl);
    const G = spoGraph();
    const tok = await graphToken();
    const titles = resolveStammdatenSpoListTitlesFromWindow();

    log('Stammdaten-Listen (Lehrer / Klassen / Fächer) anlegen oder prüfen…');
    try {
        await seedSchoolStammdatenListsFromLocal({
            token: tok,
            siteId: base.siteId,
            siteWebUrl: base.webUrl,
            graph: G,
            write: (m) => log(m),
            titles,
            personFields: true,
            removeOrphans: false
        });
    } catch (e) {
        log(
            'Hinweis Stammdaten-Befüllung: ' +
                (e && e.message ? e.message : String(e)) +
                ' – stelle Schema sicher…'
        );
        await ensureSchoolStammdatenShellLists({
            token: tok,
            siteId: base.siteId,
            siteWebUrl: base.webUrl,
            graph: G,
            write: (m) => log(m),
            titles
        });
    }

    log('Förderkurse-Liste anlegen/prüfen…');
    const ctx = await createListIfMissing(base, cfg.listName, (m) => log(m));
    cfg.listId = ctx.list.id;
    cfg.siteUrl = ctx.webUrl;
    saveCfg(cfg);
    writeForm(cfg);
    log('Rechte setzen…');
    const permOpts = permsOptsFromForm(cfg);
    await applyFoerderkurseListPermissions(
        cfg.siteUrl,
        cfg.listName || ctx.list.title,
        permOpts,
        (m) => log(m)
    );
    try {
        await grantFoerderkurseStammdatenCatalogRead(cfg.siteUrl, permOpts, (m) => log(m));
    } catch (e) {
        log(
            'Hinweis Stammdaten-Lesen (Fach/Klasse für Schüler:innen): ' +
                (e && e.message ? e.message : e)
        );
    }
    try {
        const { publishFkRoleConfigToSite } = await import(
            '../foerderkurse-planer/foerderkurse-remote-config.js'
        );
        const pub = await publishFkRoleConfigToSite(cfg.siteUrl, {
            emailKoordinator: cfg.emailKoordinator,
            listId: cfg.listId,
            listName: cfg.listName,
            perms: permOpts
        });
        if (pub && pub.ok) {
            log('Rollen-Config für alle Geräte veröffentlicht (' + (pub.driveLabel || 'Site') + ').');
        }
    } catch (e) {
        log(
            'Hinweis Rollen-Config (SharePoint): ' +
                (e && e.message ? e.message : e) +
                ' – Koordinator/Vollzugriff ggf. nur lokal in diesem Browser.'
        );
    }

    await probeListenStatus({ silent: true });
    log('Liste bereit: ' + cfg.listId);

    updateGlanceValues(cfg);
    refreshSummary();
    toast(
        perms.skipPerms
            ? 'Listen bereit (Rechte übersprungen).'
            : 'Stammdaten + Förderkurse-Liste und Rechte bereit.'
    );
    return cfg;
}

async function reapplyPerms() {
    const cfg = readForm();
    if (!cfg.siteUrl) throw new Error('Site-URL fehlt.');
    if (!cfg.listId && !cfg.listName) throw new Error('Liste zuerst anlegen.');
    persistFkPickersToStorage();
    log('Rechte nachziehen…');
    const permOpts = permsOptsFromForm(cfg);
    await reapplyFoerderkurseListPermissions(
        cfg.siteUrl,
        cfg.listName || 'Foerderkurse',
        permOpts,
        (m) => log(m)
    );
    try {
        const { publishFkRoleConfigToSite } = await import(
            '../foerderkurse-planer/foerderkurse-remote-config.js'
        );
        await publishFkRoleConfigToSite(cfg.siteUrl, {
            emailKoordinator: cfg.emailKoordinator,
            listId: cfg.listId,
            listName: cfg.listName,
            perms: permOpts
        });
        log('Rollen-Config aktualisiert.');
    } catch (e) {
        log('Hinweis Rollen-Config: ' + (e && e.message ? e.message : e));
    }
    updateGlanceValues(cfg);
    toast('Rechte nachgezogen (inkl. Lesen auf Klassen/Fächer für Antragsteller:innen).');
}

function convertSharedMailboxToUserSend(definitionRoot, useUserMailboxSend) {
    if (!useUserMailboxSend || !definitionRoot) return;

    function patchAction(action) {
        if (
            !action ||
            !action.inputs ||
            !action.inputs.host ||
            action.inputs.host.operationId !== 'SharedMailboxSendEmailV2'
        ) {
            return;
        }
        const params = action.inputs.parameters || {};
        delete params['emailMessage/MailboxAddress'];
        action.inputs.parameters = params;
        action.inputs.host.operationId = 'SendEmailV2';
    }

    function walkActions(actions) {
        if (!actions || typeof actions !== 'object') return;
        Object.keys(actions).forEach(function (key) {
            const action = actions[key];
            patchAction(action);
            if (action && action.actions) walkActions(action.actions);
            if (action && action.else && action.else.actions) walkActions(action.else.actions);
        });
    }

    walkActions(definitionRoot.actions);
}

function cryptoRandomGuid() {
    if (window.crypto && typeof window.crypto.randomUUID === 'function') {
        return window.crypto.randomUUID();
    }
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) {
        const r = (Math.random() * 16) | 0;
        const v = c === 'x' ? r : (r & 0x3) | 0x8;
        return v.toString(16);
    });
}

function applyParamsToDefinition(rawDef, cfg) {
    let s = typeof rawDef === 'string' ? rawDef : JSON.stringify(rawDef);
    const site = String(cfg.siteUrl || '').replace(/\/$/, '');
    s = replaceAll(s, SOURCE.siteUrl, site);
    s = replaceAll(s, SOURCE.siteUrl + '/', site + '/');
    s = replaceAll(s, SOURCE.listId, cfg.listId);
    s = replaceAll(s, SOURCE.emailKoordinator, cfg.emailKoordinator);
    s = replaceAll(s, SOURCE.emailMailbox, cfg.emailMailbox || effectiveFlowAccount(cfg));
    const flowAccount = effectiveFlowAccount(cfg);
    if (flowAccount) s = replaceAll(s, SOURCE.connectionOwner, flowAccount);

    const obj = JSON.parse(s);
    if (obj.properties) {
        obj.properties.displayName = cfg.flowDisplayName;
        // Neue Flow-ID im definition.json – Asset-Ordner bleibt FLOW_ASSET_ID (wie LFR)
        const newId = cryptoRandomGuid();
        obj.name = newId;
        obj.id = '/providers/Microsoft.Flow/flows/' + newId;
        if (obj.properties.definition && obj.properties.definition.metadata) {
            obj.properties.definition.metadata.creator = null;
            obj.properties.definition.metadata.lastModifiedBy = null;
        }
        if (obj.properties.definition) {
            convertSharedMailboxToUserSend(obj.properties.definition, cfg.mailAsTechnikUser !== false);
        }
    }
    return obj;
}

async function fetchText(path) {
    const res = await fetch(path, { cache: 'no-store' });
    if (!res.ok) throw new Error('Vorlage nicht geladen: ' + path + ' (' + res.status + ')');
    return await res.text();
}

function downloadBlob(blob, filename) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

async function buildPackageZip(cfg) {
    if (typeof JSZip === 'undefined') throw new Error('JSZip fehlt – Seite neu laden.');
    if (!cfg.listId) throw new Error('Listen-ID fehlt – zuerst Liste anlegen.');
    if (!cfg.siteUrl) throw new Error('SharePoint-Website fehlt.');
    if (!cfg.emailKoordinator) throw new Error('Koordinator-E-Mail fehlt.');
    const flowAccount = effectiveFlowAccount(cfg);
    if (!flowAccount) {
        throw new Error('Technik-Konto fehlt – in Schritt 1 eintragen (oder Absender nutzen).');
    }

    const defPath = TEMPLATE_BASE + '/Microsoft.Flow/flows/' + FLOW_ASSET_ID + '/definition.json';
    const rootManifestPath = TEMPLATE_BASE + '/manifest.json';
    const flowsManifestPath = TEMPLATE_BASE + '/Microsoft.Flow/flows/manifest.json';
    const apisMapPath = TEMPLATE_BASE + '/Microsoft.Flow/flows/' + FLOW_ASSET_ID + '/apisMap.json';
    const connectionsMapPath =
        TEMPLATE_BASE + '/Microsoft.Flow/flows/' + FLOW_ASSET_ID + '/connectionsMap.json';

    log('Lade Flow-Vorlage …');
    const [defRaw, rootManifestRaw, flowsManifestRaw, apisMapRaw, connectionsMapRaw] =
        await Promise.all([
            fetchText(defPath),
            fetchText(rootManifestPath),
            fetchText(flowsManifestPath),
            fetchText(apisMapPath),
            fetchText(connectionsMapPath)
        ]);

    const definition = applyParamsToDefinition(defRaw, cfg);

    let rootManifest = JSON.parse(rootManifestRaw);
    rootManifest.details = rootManifest.details || {};
    rootManifest.details.displayName = cfg.flowDisplayName;
    rootManifest.details.description =
        'Foerderkurse: Trigger Liste, Koordinator + TL Approvals, Status/Mails – parametriert für Ziel-Tenant.';
    rootManifest.details.createdTime = new Date().toISOString();
    rootManifest.details.sourceEnvironment = '';
    rootManifest.details.creator = 'n/v';

    Object.keys(rootManifest.resources || {}).forEach(function (key) {
        const r = rootManifest.resources[key];
        if (!r || !r.details) return;
        if (r.type === 'Microsoft.PowerApps/apis/connections') {
            // Anzeigename für Import-UI: Technik-Konto
            r.details.displayName = flowAccount;
            r.suggestedCreationType = 'Existing';
            r.creationType = 'Existing';
        }
        if (r.type === 'Microsoft.Flow/flows') {
            r.details.displayName = cfg.flowDisplayName;
            r.suggestedCreationType = 'New';
            r.creationType = 'Existing, New, Update';
            // dependsOn muss die Connection-/API-IDs enthalten (sonst KeyNotFoundException)
            if (!Array.isArray(r.dependsOn) || !r.dependsOn.length) {
                r.dependsOn = [
                    'c04304d8-8809-418f-962b-db94c03db5dc',
                    '33431c00-56f9-4901-8914-f9ac63d3525c',
                    'a78c7b1c-b62c-42a7-9519-c47c021ff177',
                    '455a544e-4d8b-412a-8521-953e66c97aa4',
                    '78e2cb2d-0683-49c9-9c71-62ddcbf3930d',
                    '0d335309-e936-4762-90f4-6a5ce122fbab'
                ];
            }
        }
    });

    let rootStr = JSON.stringify(rootManifest);
    rootStr = replaceAll(rootStr, SOURCE.connectionOwner, flowAccount);
    rootManifest = JSON.parse(rootStr);

    // Sanity: Flow muss Connections referenzieren
    const flowRes = rootManifest.resources && rootManifest.resources[FLOW_ASSET_ID];
    if (!flowRes || !flowRes.dependsOn || flowRes.dependsOn.length < 3) {
        throw new Error('Paket-Manifest unvollständig (keine Connection-Abhängigkeiten).');
    }
    const missing = flowRes.dependsOn.filter((id) => !rootManifest.resources[id]);
    if (missing.length) {
        throw new Error('Paket-Manifest: fehlende Ressourcen ' + missing.join(', '));
    }

    const zip = new JSZip();
    zip.file('manifest.json', JSON.stringify(rootManifest, null, 2));
    zip.file('Microsoft.Flow/flows/manifest.json', flowsManifestRaw);
    const folder = zip.folder('Microsoft.Flow/flows/' + FLOW_ASSET_ID);
    folder.file('definition.json', JSON.stringify(definition, null, 2));
    folder.file('apisMap.json', apisMapRaw);
    folder.file('connectionsMap.json', connectionsMapRaw);

    log('Erzeuge ZIP …');
    const blob = await zip.generateAsync({ type: 'blob' });
    const stamp = new Date().toISOString().replace(/[:.]/g, '').slice(0, 15);
    const filename = 'Foerderkurse_' + stamp + '.zip';
    downloadBlob(blob, filename);
    log('Paket heruntergeladen: ' + filename);
    log('Import: make.powerautomate.com → Importieren → Package (Legacy).');
    log(
        'Wichtig: In Power Automate als ' +
            flowAccount +
            ' anmelden und SharePoint / Approvals / Outlook mit diesem Konto verbinden.'
    );
    if (cfg.mailAsTechnikUser !== false) {
        log('E-Mail: Senden als Technik-Konto (' + flowAccount + '), keine Shared Mailbox nötig.');
    } else {
        log('E-Mail: Shared Mailbox „' + cfg.emailMailbox + '“.');
    }
    try {
        localStorage.setItem('ms365-pa-done-foerderkurse', '1');
    } catch {
        /* ignore */
    }
    updateGlanceValues(cfg);
    toast('Flow-Paket heruntergeladen.');
}

function boot() {
    bindPortalApplicationLinks(document);
    writeForm(loadCfg());
    refreshSummary();
    updateGlanceValues(readForm());

    wireFlowSetupEmailPickers([
        { inputId: 'fkEmailKoordinator', title: 'Koordinator:in suchen' },
        { inputId: 'fkEmailMailbox', title: 'Absender / Mailbox suchen' },
        { inputId: 'fkFlowAccount', title: 'Technik-Konto suchen' }
    ]);

    const useMailbox = $('fkFlowAccountUseMailbox');
    if (useMailbox) {
        useMailbox.addEventListener('click', () => {
            const mb = String(($('fkEmailMailbox') && $('fkEmailMailbox').value) || '').trim();
            if ($('fkFlowAccount') && mb) {
                $('fkFlowAccount').value = mb;
                persistFromForm();
                toast('Technik-Konto = Absender übernommen.');
            }
        });
    }

    const wizard = createItSetupWizardController({
        stepCount: 4,
        labels: ['Konten', 'Rechte', 'Liste', 'Flow'],
        storageKey: STEP_KEY,
        glanceSelector: '#fkSetupGlance',
        stepAttr: 'data-fk-setup-step',
        panelIdPrefix: 'fkSetupStep',
        phaseHintId: 'fkPhaseHint',
        backId: 'fkSetupBack',
        nextId: 'fkSetupNext',
        nextLabelForStep: (step) => {
            if (step === 2) return 'Zu den Listen';
            if (step === 3) return 'Zum Flow';
            return null;
        },
        validateStep: (step) => {
            const cfg = persistFromForm();
            if (step === 1) {
                if (!cfg.emailKoordinator.includes('@')) return 'Bitte Koordinator-E-Mail angeben.';
                if (!effectiveFlowAccount(cfg)) {
                    return 'Bitte Technik-Konto oder Absender angeben.';
                }
                return null;
            }
            if (step === 2) {
                const perms = persistFkPickersToStorage();
                if (perms.skipPerms) return null;
                if (
                    !fkAudienceHasGrant(perms, 'admin') ||
                    !fkAudienceHasGrant(perms, 'leser') ||
                    !fkAudienceHasGrant(perms, 'einreicher')
                ) {
                    return 'Je Stufe Gruppe oder Person wählen (Vollzugriff, Gesamtliste, Antrag stellen) – oder Rechte überspringen.';
                }
                return null;
            }
            if (step === 3) {
                if (!cfg.siteUrl) return 'Bitte SharePoint-Site-URL angeben.';
                if (!cfg.listId) return 'Bitte zuerst „Listen anlegen / prüfen + Rechte“.';
                return null;
            }
            return null;
        },
        onShowStep: (step) => {
            persistFromForm();
            if (step === 2) {
                mountFkEntraPermHost(document.getElementById('fkEntraPermHost'), () => {
                    persistFkPickersToStorage();
                    updateGlanceValues(readForm());
                });
            }
            if (step === 3) {
                const cfg = readForm();
                if (cfg.siteUrl) {
                    probeListenStatus({ silent: true }).catch(() => {
                        /* Status optional beim Öffnen */
                    });
                }
            }
            if (step === 4) refreshSummary();
            updateGlanceValues(readForm());
        }
    });
    wizard.wire();
    mountFkEntraPermHost(document.getElementById('fkEntraPermHost'), () => {
        persistFkPickersToStorage();
        updateGlanceValues(readForm());
    });

    [
        'fkEmailKoordinator',
        'fkEmailMailbox',
        'fkFlowAccount',
        'fkDauer',
        'fkFlowName',
        'fkMailAsTechnikUser',
        'fkSiteUrl',
        'fkListName'
    ].forEach((id) => {
        const el = $(id);
        if (!el) return;
        const evt = el.type === 'checkbox' ? 'change' : 'change';
        el.addEventListener(evt, () => persistFromForm());
        if (el.type !== 'checkbox') el.addEventListener('blur', () => persistFromForm());
    });

    const save = $('fkSaveCfg');
    if (save) {
        save.addEventListener('click', () => {
            persistFromForm();
            toast('Konten gespeichert.');
            log('Config gespeichert.');
        });
    }
    const probe = $('fkProbeLists');
    if (probe) {
        probe.addEventListener('click', async () => {
            try {
                persistFromForm();
                await probeListenStatus();
            } catch (e) {
                log('Fehler: ' + (e && e.message ? e.message : e));
                toast(e && e.message ? e.message : String(e));
            }
        });
    }
    const ensure = $('fkEnsureList');
    if (ensure) {
        ensure.addEventListener('click', async () => {
            try {
                persistFromForm();
                await ensureList();
            } catch (e) {
                log('Fehler: ' + (e && e.message ? e.message : e));
                toast(e && e.message ? e.message : String(e));
            }
        });
    }
    const reapply = $('fkReapplyPerms');
    if (reapply) {
        reapply.addEventListener('click', async () => {
            try {
                persistFromForm();
                await reapplyPerms();
            } catch (e) {
                log('Fehler: ' + (e && e.message ? e.message : e));
                toast(e && e.message ? e.message : String(e));
            }
        });
    }
    const dl = $('fkDownloadZip');
    if (dl) {
        dl.addEventListener('click', async () => {
            try {
                const cfg = persistFromForm();
                await buildPackageZip(cfg);
            } catch (e) {
                log('Fehler: ' + (e && e.message ? e.message : e));
                toast(e && e.message ? e.message : String(e));
            }
        });
    }
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
else boot();

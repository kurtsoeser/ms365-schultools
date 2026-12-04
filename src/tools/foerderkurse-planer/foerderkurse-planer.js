/**
 * Förderkurse – Antrag, Koordination, TL-Bestätigung, Kalender/ICS.
 */
import {
    createInitialState,
    loadStammdaten,
    persistRole,
    persistSiteUrl,
    persistSetupCfg,
    loadSetupCfg,
    emptyForm,
    loadDemoItems,
    saveDemoItems,
    clearDemoItems,
    loadKoordinatorEmails,
    normalizeRole,
    viewsForRole,
    syncTeilnehmendeFields,
    teilnehmendeFromForm,
    stammdatenHealth
} from './foerderkurse-planer-state.js';
import {
    validateAntrag,
    validateKoordinatorOk,
    countTeilnehmende,
    normalizeStatus,
    buildTitle,
    toIsoDateOnly,
    canTransition,
    evaluateDualPathAction,
    resolveKalenderStatusForTransition,
    normalizeKalenderStatus,
    statusLabel,
    syncTermineFields,
    normalizeTermine,
    toggleTerminAt,
    removeTermin,
    occupiedTermineFromItems,
    itemOwnedByAccount,
    itemHasParticipant,
    filledTermine
} from './foerderkurse-planer-logic.js';
import { newAntragId } from './foerderkurse-planer-schema.js';
import {
    resolveFkContext,
    resolveFkSite,
    loadAllItems,
    loadItemById,
    createItem,
    updateItem,
    createListIfMissing
} from './foerderkurse-planer-graph.js';
import { buildDemoItems, buildDemoStammdaten } from './foerderkurse-planer-demo-data.js';
import {
    renderApp,
    readWizardFromDom,
    readDetailFieldsFromDom,
    readFiltersFromDom,
    readSetupFromDom
} from './foerderkurse-planer-ui.js';
import { buildIcsForItem, downloadIcs } from './foerderkurse-planer-calendar.js';
import { syncFkItemToMyCalendar } from './foerderkurse-planer-calendar-sync.js';
import {
    applyFkRoleFromEntra,
    isFkDemoRoleUiEnabled,
    readDemoRoleOverrideFromUrl
} from './foerderkurse-planer-entra-role.js';
import {
    syncFkRoleConfigFromSite,
    refineFkRoleFromVisibleItems
} from './foerderkurse-remote-config.js';
import { announcePlannerState, waitForAuthAccountRead } from '../../shared/app-role-chrome.js';
import { toolRemoteSoftError } from '../../shared/tool-remote-status.js';
import { normalizeSystemTab } from '../../shared/system-admin-shell.js';
import { bindPortalApplicationLinks } from '../../shared/portal-app-link.js';
import { hydrateStammdatenFromLiveSite } from '../../shared/school-stammdaten-spo-lists.js';
import { resolveToolSiteUrlForLiveStammdaten } from '../../shared/ensure-live-school-stammdaten.js';
import { saveLiveSchoolStammdatenCache } from '../../shared/live-school-stammdaten-cache.js';
import { mountInlineEntraUserPicker } from '../../shared/entra-user-picker.js';

function richerRows(a, b) {
    const left = Array.isArray(a) ? a : [];
    const right = Array.isArray(b) ? b : [];
    return right.length > left.length ? right : left;
}

async function hydrateFromSiteWebUrl(siteWebUrl, local, api, tok) {
    const url = String(siteWebUrl || '')
        .trim()
        .replace(/\/+$/, '');
    if (!url || !api || typeof api.resolveSiteFromWebUrl !== 'function') {
        return null;
    }
    const site = await api.resolveSiteFromWebUrl(tok, url);
    const siteId = site && site.id ? String(site.id) : '';
    if (!siteId) return null;
    return await hydrateStammdatenFromLiveSite({
        token: tok,
        siteId,
        siteWebUrl: url,
        graph: api,
        local: {
            teachers: local.teachers || [],
            classes: local.classes || [],
            subjects: local.subjects || [],
            students: local.students || []
        }
    });
}

const state = createInitialState();
let root = null;
/** @type {{ destroy: (reason?: string) => void, focus?: () => void }|null} */
let tnPickerApi = null;

function toast(msg) {
    if (typeof window.ms365ToastOrAlert === 'function') window.ms365ToastOrAlert(msg);
    else window.alert(msg);
}

function destroyTnPicker() {
    if (tnPickerApi && typeof tnPickerApi.destroy === 'function') {
        try {
            tnPickerApi.destroy('cancel');
        } catch {
            /* ignore */
        }
    }
    tnPickerApi = null;
}

function ensureViewAllowed() {
    const allowed = new Set(viewsForRole(state.role).map((v) => v.id));
    if (!allowed.has(state.view)) {
        state.view = allowed.has('dashboard') ? 'dashboard' : [...allowed][0] || 'dashboard';
    }
    if (state.view === 'einrichtung' && normalizeRole(state.role) !== 'admin') {
        state.view = 'dashboard';
    }
}

function paint() {
    ensureViewAllowed();
    if (!root) return;
    destroyTnPicker();
    try {
        announcePlannerState('foerderkurse', state);
    } catch {
        /* ignore */
    }
    syncTeilnehmendeFields(state.form);
    renderApp(state, root);
    bind();
    bindPortalApplicationLinks(root);
}

function applyDemoStammdatenIfNeeded() {
    const health = stammdatenHealth(state.stammdaten);
    if (health.ok) return;
    state.stammdaten = loadStammdaten(buildDemoStammdaten());
    state.stammdatenLive = {
        ok: true,
        error: '',
        classCount: (state.stammdaten.classes || []).length,
        teacherCount: (state.stammdaten.teachers || []).length,
        subjectCount: (state.stammdaten.subjects || []).length,
        missing: [],
        source: 'demo'
    };
}

async function hydrateLiveStammdaten(siteId) {
    const local = loadStammdaten();
    if (!siteId) {
        state.stammdaten = local;
        const h = stammdatenHealth(local);
        state.stammdatenLive = {
            ok: h.ok,
            error: h.ok ? '' : 'Keine Site für Live-Stammdaten',
            classCount: h.classCount,
            teacherCount: h.teacherCount,
            subjectCount: h.subjectCount,
            missing: h.missing,
            source: 'local'
        };
        if (!h.ok && state.localDemoOnly) applyDemoStammdatenIfNeeded();
        return;
    }
    const api = typeof window !== 'undefined' ? window.ms365SpoGraph : null;
    if (!api || typeof api.getGraphToken !== 'function') {
        state.stammdaten = local;
        const h = stammdatenHealth(local);
        state.stammdatenLive = {
            ok: h.ok,
            error: 'SharePoint-Graph nicht geladen',
            classCount: h.classCount,
            teacherCount: h.teacherCount,
            subjectCount: h.subjectCount,
            missing: h.missing,
            source: 'local'
        };
        if (!h.ok && state.localDemoOnly) applyDemoStammdatenIfNeeded();
        return;
    }
    try {
        let tok;
        try {
            tok = await api.getGraphToken(['Sites.Read.All']);
        } catch {
            tok = await api.getGraphToken(['Sites.ReadWrite.All']);
        }
        const result = await hydrateStammdatenFromLiveSite({
            token: tok,
            siteId: String(siteId),
            siteWebUrl: String(state.siteUrl || '').trim(),
            graph: api,
            local: {
                teachers: local.teachers || [],
                classes: local.classes || [],
                subjects: local.subjects || [],
                students: local.students || []
            }
        });

        let subjects = (result.stammdaten && result.stammdaten.subjects) || local.subjects || [];
        let classes = (result.stammdaten && result.stammdaten.classes) || local.classes || [];
        let teachers = (result.stammdaten && result.stammdaten.teachers) || local.teachers || [];
        let students = (result.stammdaten && result.stammdaten.students) || local.students || [];
        let liveMissing = (result.live && result.live.missing) || [];
        let liveError = String(result.error || '');
        let sourceSite = String(state.siteUrl || '').trim();
        let source = 'sharepoint';

        const needFallback =
            !(subjects && subjects.length) ||
            !(classes && classes.length) ||
            (Array.isArray(liveMissing) && liveMissing.length > 0);
        if (needFallback) {
            const altUrl = resolveToolSiteUrlForLiveStammdaten();
            const fkUrl = String(state.siteUrl || '')
                .trim()
                .replace(/\/+$/, '')
                .toLowerCase();
            const altNorm = String(altUrl || '')
                .trim()
                .replace(/\/+$/, '');
            if (altNorm && altNorm.toLowerCase() !== fkUrl) {
                try {
                    const alt = await hydrateFromSiteWebUrl(altNorm, local, api, tok);
                    if (alt && alt.stammdaten) {
                        subjects = richerRows(subjects, alt.stammdaten.subjects);
                        classes = richerRows(classes, alt.stammdaten.classes);
                        teachers = richerRows(teachers, alt.stammdaten.teachers);
                        students = richerRows(students, alt.stammdaten.students);
                        if (
                            (alt.stammdaten.subjects || []).length ||
                            (alt.stammdaten.classes || []).length
                        ) {
                            sourceSite = altNorm;
                            source = 'sharepoint-fallback';
                            liveMissing = [];
                            liveError = '';
                        }
                    }
                } catch {
                    /* FK-Site-Ergebnis behalten */
                }
            }
        }

        const merged = loadStammdaten({
            subjects,
            classes,
            teachers,
            students
        });
        state.stammdaten = merged;
        const h = stammdatenHealth(merged);
        if (h.ok || (merged.teachers || []).length || (merged.classes || []).length) {
            try {
                saveLiveSchoolStammdatenCache({
                    teachers: merged.teachers,
                    classes: merged.classes,
                    subjects: merged.subjects,
                    siteUrl: sourceSite,
                    source
                });
            } catch {
                /* ignore */
            }
        }
        state.stammdatenLive = {
            ok: h.ok,
            error:
                liveError ||
                (h.ok
                    ? ''
                    : 'Unvollständig: ' +
                      h.missing.join(', ') +
                      (sourceSite
                          ? ' · Site: ' + sourceSite
                          : '')),
            classCount: h.classCount,
            teacherCount: h.teacherCount,
            subjectCount: h.subjectCount,
            missing: liveMissing.length ? liveMissing : h.missing,
            siteUrl: sourceSite,
            source:
                (merged.subjects || []).length ||
                (merged.classes || []).length ||
                (merged.teachers || []).length
                    ? source
                    : 'local-fallback'
        };
        if (!h.ok && state.localDemoOnly) applyDemoStammdatenIfNeeded();
    } catch (e) {
        const msg = e && e.message ? e.message : String(e);
        state.stammdaten = local;
        const h = stammdatenHealth(local);
        state.stammdatenLive = {
            ok: h.ok,
            error: msg,
            classCount: h.classCount,
            teacherCount: h.teacherCount,
            subjectCount: h.subjectCount,
            missing: h.missing,
            source: 'error'
        };
        if (!h.ok && state.localDemoOnly) applyDemoStammdatenIfNeeded();
    }
}

function currentAccount() {
    try {
        if (typeof window.ms365AuthGetAccountInfo === 'function') {
            const a = window.ms365AuthGetAccountInfo();
            if (a) {
                return {
                    email: String(a.username || a.upn || a.mail || a.email || '').trim(),
                    name: String(a.name || '').trim()
                };
            }
        }
    } catch {
        /* ignore */
    }
    return { email: '', name: '' };
}

async function syncAccount() {
    const a = currentAccount();
    state.accountEmail = String(a.email || '')
        .trim()
        .toLowerCase();
    state.accountName = String(a.name || '').trim();
    state.stammdaten = loadStammdaten();
    try {
        const { ensureSignedInMs365DemoPortalAccountInLocalStammdaten } = await import(
            '../../shared/demo-portal-teacher.js'
        );
        ensureSignedInMs365DemoPortalAccountInLocalStammdaten();
    } catch {
        /* ignore */
    }
    // Rollen-Config von SharePoint (Koordinator/Vollzugriff) – nicht nur localStorage dieses Browsers
    try {
        if (state.siteUrl) await syncFkRoleConfigFromSite(state.siteUrl);
    } catch {
        /* offline / noch keine Datei */
    }
    state.koordinatorEmails = loadKoordinatorEmails();
    await applyFkRoleFromEntra(state, state.accountEmail);
    refineFkRoleFromVisibleItems(state, {
        itemOwnedByAccount,
        itemParticipating: itemHasParticipant
    });
    if (state.role && state.role !== 'einreicher') {
        try {
            persistRole(state.role);
        } catch {
            /* ignore */
        }
    }
    state.authSettled = true;
    if (!state.form.antragstellerEmail && state.accountEmail) {
        state.form.antragstellerEmail = state.accountEmail;
        state.form.antragstellerName = state.accountName;
    }
    if (!stammdatenHealth(state.stammdaten).ok && state.localDemoOnly) {
        applyDemoStammdatenIfNeeded();
    }
}

async function waitForAuthAccount() {
    try {
        const snap = await waitForAuthAccountRead({ timeoutMs: 3500 });
        if (snap && snap.email) {
            return { email: snap.email, name: snap.name || '' };
        }
    } catch {
        /* ignore */
    }
    try {
        if (typeof window.ms365AuthEnsureInitialized === 'function') {
            await window.ms365AuthEnsureInitialized();
        }
    } catch {
        /* ignore */
    }
    for (let i = 0; i < 20; i++) {
        const a = currentAccount();
        if (a.email) return a;
        await new Promise((r) => setTimeout(r, 150));
    }
    return currentAccount();
}

function mergeWizardIntoForm() {
    const patch = readWizardFromDom(root);
    const keepTn = state.form.teilnehmende;
    const keepTermine = state.form.termine;
    const keepTermineJson = state.form.termineJson;
    state.form = { ...state.form, ...patch };
    if (!Object.prototype.hasOwnProperty.call(patch, 'teilnehmendeEmails')) {
        state.form.teilnehmende = keepTn;
    } else {
        state.form.teilnehmende = teilnehmendeFromForm(state.form);
    }
    state.form.termine = keepTermine;
    state.form.termineJson = keepTermineJson;
    syncTeilnehmendeFields(state.form);
    syncTermineFields(state.form, { dauerMinuten: state.defaultDauerMinuten });
    state.form.anzahlTeilnehmende = countTeilnehmende(state.form);
    state.form.titel = buildTitle(state.form);
    state.form.antragstellerEmail = state.accountEmail || state.form.antragstellerEmail;
    state.form.antragstellerName = state.accountName || state.form.antragstellerName;
}

function shiftCalAnchor(delta) {
    const base = state.calAnchorIso
        ? new Date(state.calAnchorIso + 'T12:00:00')
        : new Date();
    if (state.calMode === 'month') {
        base.setMonth(base.getMonth() + delta);
    } else {
        base.setDate(base.getDate() + delta * 7);
    }
    state.calAnchorIso = toIsoDateOnly(base);
}

function bindTerminPicker(prefix, getHost) {
    root.querySelectorAll('[data-' + prefix + '-mode]').forEach((btn) => {
        btn.addEventListener('click', () => {
            state.calMode = String(btn.getAttribute('data-' + prefix + '-mode') || 'week');
            paint();
        });
    });
    root.querySelectorAll('[data-' + prefix + '-nav]').forEach((btn) => {
        btn.addEventListener('click', () => {
            const raw = String(btn.getAttribute('data-' + prefix + '-nav') || '0');
            if (raw === '0') {
                state.calAnchorIso = toIsoDateOnly(new Date());
            } else {
                shiftCalAnchor(Number(raw) || 0);
            }
            paint();
        });
    });
    root.querySelectorAll('[data-' + prefix + '-day]').forEach((btn) => {
        btn.addEventListener('click', () => {
            state.calAnchorIso = String(btn.getAttribute('data-' + prefix + '-day') || '');
            state.calMode = 'week';
            paint();
        });
    });
    root.querySelectorAll('[data-' + prefix + '-slot]').forEach((btn) => {
        btn.addEventListener('click', () => {
            const host = getHost();
            if (!host) return;
            const start = String(btn.getAttribute('data-' + prefix + '-slot') || '');
            const occupied = occupiedTermineFromItems(state.items, {
                excludeItemId: host.itemId || ''
            });
            const res = toggleTerminAt(host, start, {
                dauerMinuten: state.defaultDauerMinuten,
                occupied
            });
            if (!res.ok) {
                toast(res.message || 'Slot nicht buchbar.');
                return;
            }
            paint();
        });
    });
    root.querySelectorAll('[data-' + prefix + '-remove]').forEach((btn) => {
        btn.addEventListener('click', () => {
            const host = getHost();
            if (!host) return;
            removeTermin(host, btn.getAttribute('data-' + prefix + '-remove'), {
                dauerMinuten: state.defaultDauerMinuten
            });
            paint();
        });
    });
}

function validateCurrentWizardStep() {
    const step = Number(state.wizardStep) || 0;
    return validateAntrag(state.form, {
        forSubmit: false,
        requireMinTeilnehmende: step >= 1,
        step,
        stammdaten: state.stammdaten,
        requireCatalog: true
    });
}

function findItem(id) {
    return (state.items || []).find((x) => String(x.itemId) === String(id));
}

async function persistItem(row, itemId) {
    syncTermineFields(row, { dauerMinuten: state.defaultDauerMinuten });
    if (state.localDemoOnly || String(itemId || '').startsWith('fk-demo')) {
        const idx = state.items.findIndex((x) => String(x.itemId) === String(itemId));
        if (idx >= 0) state.items[idx] = { ...state.items[idx], ...row, itemId };
        else state.items.unshift({ ...row, itemId: itemId || 'fk-demo-' + Date.now() });
        saveDemoItems(state.items);
        return;
    }
    if (!state.ctx) {
        state.ctx = await resolveFkContext(state.siteUrl, {
            listName: state.listName,
            listId: state.listId
        });
    }
    if (itemId) await updateItem(state.ctx, itemId, row);
    else {
        const created = await createItem(state.ctx, row);
        state.items.unshift(created);
    }
}

async function reloadFromSpo() {
    state.loading = true;
    state.error = '';
    state.softError = '';
    paint();
    try {
        if (!state.siteUrl) throw new Error('Site-URL fehlt (Einrichtung).');
        state.ctx = await resolveFkContext(state.siteUrl, {
            listName: state.listName,
            listId: state.listId
        });
        state.listId = state.ctx.list.id;
        state.listName = state.ctx.list.title;
        persistSetupCfg({
            ...loadSetupCfg(),
            siteUrl: state.siteUrl,
            listId: state.listId,
            listName: state.listName
        });
        state.items = await loadAllItems(state.ctx);
        state.localDemoOnly = false;
        clearDemoItems();
        await hydrateLiveStammdaten(state.ctx.siteId);
        try {
            await syncFkRoleConfigFromSite(state.siteUrl);
        } catch {
            /* ignore */
        }
        state.koordinatorEmails = loadKoordinatorEmails();
        await applyFkRoleFromEntra(state, state.accountEmail);
        refineFkRoleFromVisibleItems(state, {
            itemOwnedByAccount,
            itemParticipating: itemHasParticipant
        });
        if (state.role && state.role !== 'einreicher') {
            try {
                persistRole(state.role);
            } catch {
                /* ignore */
            }
        }
    } catch (e) {
        const msg = e && e.message ? e.message : String(e);
        state.softError = toolRemoteSoftError(e);
        state.error = msg;
        const demo = loadDemoItems();
        if (demo && demo.length) {
            state.items = demo;
            state.localDemoOnly = true;
        }
    } finally {
        state.loading = false;
        paint();
    }
}

async function saveDraftOrSubmit(asSubmit) {
    mergeWizardIntoForm();
    syncTeilnehmendeFields(state.form);
    const v = validateAntrag(state.form, {
        forSubmit: asSubmit,
        requireMinTeilnehmende: asSubmit,
        stammdaten: state.stammdaten,
        requireCatalog: true
    });
    if (!v.ok) {
        toast(v.errors.join('\n'));
        return;
    }
    const row = {
        ...state.form,
        antragId: state.form.antragId || newAntragId(),
        status: asSubmit ? 'beantragt' : 'entwurf',
        anzahlTeilnehmende: v.anzahl,
        titel: buildTitle(state.form),
        antragstellerTyp: state.form.antragstellerTyp || 'lehrer',
        teilnehmendeEmails: state.form.teilnehmendeEmails,
        teilnehmendeText: state.form.teilnehmendeText
    };
    state.loading = true;
    paint();
    try {
        if (state.editingItemId) await persistItem(row, state.editingItemId);
        else if (state.localDemoOnly || !state.siteUrl) {
            state.localDemoOnly = true;
            const item = { ...row, itemId: 'fk-demo-' + Date.now() };
            state.items.unshift(item);
            saveDemoItems(state.items);
        } else {
            await persistItem(row, null);
            await reloadFromSpo();
        }
        toast(asSubmit ? 'Antrag abgesendet.' : 'Entwurf gespeichert.');
        state.view = 'meine';
        state.form = emptyForm();
        state.wizardStep = 0;
        state.editingItemId = null;
    } catch (e) {
        toast(e && e.message ? e.message : String(e));
    } finally {
        state.loading = false;
        paint();
    }
}

async function refreshLiveItem(itemId) {
    if (state.localDemoOnly || String(itemId || '').startsWith('fk-demo')) {
        return findItem(itemId);
    }
    if (!state.ctx) {
        state.ctx = await resolveFkContext(state.siteUrl, {
            listName: state.listName,
            listId: state.listId
        });
    }
    return await loadItemById(state.ctx, itemId);
}

async function runDetailAction(action) {
    const cached = findItem(state.detailId);
    if (!cached) return;
    const patch = readDetailFieldsFromDom(root);
    const role = normalizeRole(state.role);

    if (action === 'ics') {
        const ics = buildIcsForItem({ ...cached, ...patch }, {
            koordinatorEmail: (state.koordinatorEmails || [])[0]
        });
        if (!ics) return toast('Keine Termine für ICS.');
        downloadIcs(ics, 'foerderkurs-' + (cached.antragId || 'kurs') + '.ics');
        if (normalizeKalenderStatus(cached.kalenderStatus) === 'gesendet') {
            toast('ICS heruntergeladen. Kalender wurde bereits gesendet (kein erneutes Einladen).');
        }
        return;
    }

    if (action === 'outlook-cal') {
        const item = { ...cached, ...patch };
        if (!filledTermine(item).length) return toast('Keine Termine zum Eintragen.');
        if (!state.accountEmail) return toast('Bitte anmelden – Kalender braucht Ihr Microsoft-Konto.');
        state.loading = true;
        paint();
        try {
            const res = await syncFkItemToMyCalendar(item, {
                accountEmail: state.accountEmail
            });
            if (res.ok && !res.fail) {
                toast(
                    res.created
                        ? res.ok +
                              ' Termin' +
                              (res.ok === 1 ? '' : 'e') +
                              ' in Ihren Outlook-Kalender eingetragen.'
                        : res.ok +
                              ' Termin' +
                              (res.ok === 1 ? '' : 'e') +
                              ' in Outlook aktualisiert.'
                );
            } else if (res.ok) {
                toast(
                    res.ok +
                        ' von ' +
                        res.total +
                        ' Terminen eingetragen. ' +
                        (res.errors[0] || '')
                );
            } else {
                toast(res.errors[0] || 'Kalender-Eintrag fehlgeschlagen.');
            }
        } catch (e) {
            toast(e && e.message ? e.message : String(e));
        } finally {
            state.loading = false;
            paint();
        }
        return;
    }

    state.loading = true;
    paint();
    try {
        let live = cached;
        try {
            const fresh = await refreshLiveItem(cached.itemId);
            if (fresh) live = fresh;
        } catch (e) {
            const msg = e && e.message ? e.message : String(e);
            toast('Aktuellen Status konnte nicht gelesen werden: ' + msg);
            return;
        }

        const dual = evaluateDualPathAction(live, action, role);
        if (!dual.ok) {
            toast(dual.message || 'Aktion nicht möglich.');
            // lokale Ansicht an Live-Stand anpassen
            const idx = state.items.findIndex((x) => String(x.itemId) === String(live.itemId));
            if (idx >= 0) state.items[idx] = { ...state.items[idx], ...live };
            return;
        }
        if (dual.noop) {
            toast(dual.message || 'Bereits erledigt.');
            const idx = state.items.findIndex((x) => String(x.itemId) === String(live.itemId));
            if (idx >= 0) state.items[idx] = { ...state.items[idx], ...live };
            state.detailId = null;
            return;
        }

        const today = toIsoDateOnly(new Date()) || '';
        const localTermine = normalizeTermine(cached, {
            dauerMinuten: state.defaultDauerMinuten
        });
        const next = { ...live, ...patch, termine: localTermine };
        syncTermineFields(next, { dauerMinuten: state.defaultDauerMinuten });
        const target = dual.targetStatus;

        if (action === 'koord-ok') {
            const v = validateKoordinatorOk(next);
            if (!v.ok) return toast(v.errors.join('\n'));
            if (!canTransition(live.status, 'koordinator_ok', role)) {
                return toast('Übergang nach Koordination OK nicht erlaubt.');
            }
            next.status = 'koordinator_ok';
            next.genehmigtVonKoordinator = state.accountName || state.accountEmail;
            next.genehmigtAmKoordinator = today;
            next.nachforderungsText = '';
        } else if (action === 'nachforderung') {
            next.status = 'nachforderung';
            next.nachforderungsText = patch.ablehnungsgrund || patch.nachforderungsText || '';
            if (!next.nachforderungsText) return toast('Bitte Nachforderungstext angeben.');
        } else if (action === 'ablehnen') {
            if (!String(patch.ablehnungsgrund || '').trim()) return toast('Ablehnungsgrund angeben.');
            next.status = 'abgelehnt';
            next.abgelehntVon = state.accountName || state.accountEmail;
            next.abgelehntAm = today;
            next.ablehnungsgrund = patch.ablehnungsgrund;
        } else if (action === 'tl-ok') {
            const v = validateKoordinatorOk(next, { as: 'tl' });
            if (!v.ok) return toast(v.errors.join('\n'));
            next.status = 'genehmigt';
            next.genehmigtVonTL = state.accountName || state.accountEmail;
            next.genehmigtAmTL = today;
        } else if (action === 'absagen') {
            next.status = 'abgesagt';
        } else if (action === 'resubmit') {
            const v = validateAntrag(next, {
                forSubmit: true,
                stammdaten: state.stammdaten,
                requireCatalog: !!stammdatenHealth(state.stammdaten).ok
            });
            if (!v.ok) return toast(v.errors.join('\n'));
            next.status = 'beantragt';
        } else return;

        next.status = target || next.status;
        next.kalenderStatus = resolveKalenderStatusForTransition(live, next.status);

        await persistItem(next, next.itemId);
        if (!state.localDemoOnly && state.siteUrl) {
            try {
                state.items = await loadAllItems(state.ctx || (await resolveFkContext(state.siteUrl)));
            } catch {
                const idx = state.items.findIndex((x) => String(x.itemId) === String(next.itemId));
                if (idx >= 0) state.items[idx] = next;
            }
        } else {
            const idx = state.items.findIndex((x) => String(x.itemId) === String(next.itemId));
            if (idx >= 0) state.items[idx] = next;
        }
        const kalNote =
            normalizeKalenderStatus(next.kalenderStatus) === 'gesendet'
                ? ' Kalender war bereits gesendet – nicht erneut eingeladen.'
                : '';
        toast('Gespeichert als „' + statusLabel(next.status) + '“.' + kalNote);
        state.detailId = null;
    } catch (e) {
        toast(e && e.message ? e.message : String(e));
    } finally {
        state.loading = false;
        paint();
    }
}

function bind() {
    if (!root) return;
    root.querySelectorAll('[data-fk-nav]').forEach((btn) => {
        btn.addEventListener('click', () => {
            state.view = btn.getAttribute('data-fk-nav') || 'dashboard';
            if (state.view === 'einrichtung' && !state.systemTab) state.systemTab = 'site';
            paint();
        });
    });
    root.querySelectorAll('[data-fk-view-jump]').forEach((btn) => {
        btn.addEventListener('click', () => {
            state.view = btn.getAttribute('data-fk-view-jump') || 'dashboard';
            paint();
        });
    });
    root.querySelectorAll('[data-fk-status-preset]').forEach((btn) => {
        btn.addEventListener('click', () => {
            state.filters = {
                ...state.filters,
                status: String(btn.getAttribute('data-fk-status-preset') || '')
            };
            paint();
        });
    });
    root.querySelectorAll('[data-fk-sys-tab]').forEach((btn) => {
        btn.addEventListener('click', () => {
            state.systemTab = normalizeSystemTab(btn.getAttribute('data-fk-sys-tab'), [
                'site',
                'wartung',
                'danger'
            ]);
            paint();
        });
    });
    root.querySelectorAll('[data-fk-role]').forEach((btn) => {
        btn.addEventListener('click', () => {
            state.role = normalizeRole(btn.getAttribute('data-fk-role'));
            state.demoRoleOverride = true;
            persistRole(state.role);
            paint();
        });
    });
    root.querySelectorAll('[data-fk-filter]').forEach((el) => {
        el.addEventListener('change', () => {
            state.filters = readFiltersFromDom(root);
            paint();
        });
        if (el.tagName === 'INPUT') {
            el.addEventListener('input', () => {
                state.filters = readFiltersFromDom(root);
                paint();
            });
        }
    });
    root.querySelectorAll('[data-fk-open]').forEach((el) => {
        el.addEventListener('click', () => {
            state.detailId = el.getAttribute('data-fk-open');
            paint();
        });
    });
    root.querySelectorAll('[data-fk-close-detail]').forEach((el) => {
        el.addEventListener('click', () => {
            state.detailId = null;
            paint();
        });
    });
    const wizNext = root.querySelector('[data-fk-wiz-next]');
    if (wizNext) {
        wizNext.addEventListener('click', () => {
            mergeWizardIntoForm();
            const v = validateCurrentWizardStep();
            if (!v.ok) {
                toast(v.errors.join('\n'));
                return;
            }
            state.wizardStep = Math.min(3, (Number(state.wizardStep) || 0) + 1);
            paint();
        });
    }
    const wizPrev = root.querySelector('[data-fk-wiz-prev]');
    if (wizPrev) {
        wizPrev.addEventListener('click', () => {
            mergeWizardIntoForm();
            state.wizardStep = Math.max(0, (Number(state.wizardStep) || 0) - 1);
            paint();
        });
    }
    root.querySelectorAll('[data-fk-teacher-select]').forEach((sel) => {
        sel.addEventListener('change', () => {
            mergeWizardIntoForm();
            paint();
        });
    });
    root.querySelectorAll('[data-fk-tn-remove]').forEach((btn) => {
        btn.addEventListener('click', () => {
            const email = String(btn.getAttribute('data-fk-tn-remove') || '')
                .trim()
                .toLowerCase();
            state.form.teilnehmende = teilnehmendeFromForm(state.form).filter(
                (p) => p.email !== email
            );
            syncTeilnehmendeFields(state.form);
            paint();
        });
    });
    const tnSearch = root.querySelector('[data-fk-tn-search]');
    if (tnSearch) {
        tnSearch.addEventListener('click', () => {
            const host = root.querySelector('#fkTnPickerHost');
            if (!host) return;
            destroyTnPicker();
            const exclude = teilnehmendeFromForm(state.form).map((p) => p.email);
            tnPickerApi = mountInlineEntraUserPicker(host, {
                multi: true,
                includeGroups: true,
                hint: 'Personen oder Klassen/Gruppen suchen, anhaken und übernehmen. Gruppen werden in einzelne Teilnehmende aufgelöst.',
                excludeEmails: exclude,
                onApply: (users) => {
                    const cur = teilnehmendeFromForm(state.form);
                    const seen = new Set(cur.map((p) => p.email));
                    (users || []).forEach((u) => {
                        const email = String((u && u.mail) || '')
                            .trim()
                            .toLowerCase();
                        if (!email.includes('@') || seen.has(email)) return;
                        seen.add(email);
                        cur.push({
                            name: String((u && (u.displayName || u.label)) || email).trim(),
                            email
                        });
                    });
                    state.form.teilnehmende = cur;
                    syncTeilnehmendeFields(state.form);
                    destroyTnPicker();
                    paint();
                },
                onCancel: () => {
                    tnPickerApi = null;
                }
            });
            if (tnPickerApi && typeof tnPickerApi.focus === 'function') tnPickerApi.focus();
        });
    }
    bindTerminPicker('fk-cal', () => {
        if (state.detailId) {
            const it = findItem(state.detailId);
            return it || null;
        }
        return state.form;
    });
    const saveDraft = root.querySelector('[data-fk-save-draft]');
    if (saveDraft) saveDraft.addEventListener('click', () => saveDraftOrSubmit(false));
    const submit = root.querySelector('[data-fk-submit]');
    if (submit) submit.addEventListener('click', () => saveDraftOrSubmit(true));

    root.querySelectorAll('[data-fk-action]').forEach((btn) => {
        btn.addEventListener('click', async () => {
            const action = btn.getAttribute('data-fk-action');
            if (action === 'reload') {
                if (state.siteUrl && !state.localDemoOnly) {
                    await reloadFromSpo();
                } else {
                    try {
                        state.loading = true;
                        paint();
                        let siteId = state.ctx && state.ctx.siteId;
                        if (!siteId && state.siteUrl) {
                            const base = await resolveFkSite(state.siteUrl);
                            siteId = base && base.siteId;
                        }
                        await hydrateLiveStammdaten(siteId || '');
                    } finally {
                        state.loading = false;
                        paint();
                    }
                }
                return;
            }
            if (action === 'hydrate-stammdaten') {
                try {
                    state.loading = true;
                    paint();
                    let siteId = state.ctx && state.ctx.siteId;
                    if (!siteId && state.siteUrl) {
                        const base = await resolveFkSite(state.siteUrl);
                        siteId = base && base.siteId;
                    }
                    await hydrateLiveStammdaten(siteId || '');
                    toast(
                        stammdatenHealth(state.stammdaten).ok
                            ? 'Stammdaten aktualisiert.'
                            : 'Stammdaten weiterhin unvollständig – Listen prüfen.'
                    );
                } catch (e) {
                    toast(e && e.message ? e.message : String(e));
                } finally {
                    state.loading = false;
                    paint();
                }
                return;
            }
            if (action === 'save-setup') {
                const s = readSetupFromDom(root);
                state.siteUrl = String(s.siteUrl || '').replace(/\/$/, '');
                state.listName = s.listName || state.listName;
                state.listId = s.listId || '';
                persistSiteUrl(state.siteUrl);
                persistSetupCfg({ ...loadSetupCfg(), ...s, siteUrl: state.siteUrl });
                toast('Einrichtung gespeichert.');
                return;
            }
            if (action === 'ensure-list') {
                try {
                    state.loading = true;
                    paint();
                    const s = readSetupFromDom(root);
                    const siteUrl = String(s.siteUrl || state.siteUrl || '')
                        .trim()
                        .replace(/\/$/, '');
                    if (s.listName) state.listName = s.listName;
                    const base = await resolveFkSite(siteUrl);
                    state.ctx = await createListIfMissing(base, state.listName, (m) => toast(m));
                    state.listId = state.ctx.list.id;
                    state.siteUrl = state.ctx.webUrl;
                    persistSiteUrl(state.siteUrl);
                    persistSetupCfg({
                        ...loadSetupCfg(),
                        siteUrl: state.siteUrl,
                        listId: state.listId,
                        listName: state.listName
                    });
                    toast('Liste bereit.');
                    await reloadFromSpo();
                } catch (e) {
                    toast(e && e.message ? e.message : String(e));
                    state.loading = false;
                    paint();
                }
                return;
            }
            if (action === 'reload') {
                await reloadFromSpo();
                return;
            }
            if (action === 'demo') {
                state.items = buildDemoItems(state.accountEmail, state.accountName);
                state.localDemoOnly = true;
                applyDemoStammdatenIfNeeded();
                saveDemoItems(state.items);
                toast('Demo geladen (nur lokal).');
                paint();
                return;
            }
            if (action === 'demo-reset') {
                clearDemoItems();
                state.items = [];
                state.localDemoOnly = false;
                toast('Lokale Demo-Daten entfernt.');
                paint();
                return;
            }
            await runDetailAction(action);
        });
    });
}

async function boot() {
    root = document.getElementById('fkApp');
    if (!root) return;
    state.authRolePending = true;
    state.authSettled = false;
    await waitForAuthAccount();
    await syncAccount();
    if (isFkDemoRoleUiEnabled() && readDemoRoleOverrideFromUrl()) {
        state.role = normalizeRole(readDemoRoleOverrideFromUrl());
        state.demoRoleOverride = true;
        state.planerRoles = [state.role];
        state.planerRoleSources = { [state.role]: 'demo' };
        state.roleSource = 'demo';
    }
    const deep = (() => {
        try {
            return new URL(window.location.href).searchParams.get('id');
        } catch {
            return '';
        }
    })();
    paint();
    const demo = loadDemoItems();
    if (demo && demo.length && !state.siteUrl) {
        state.items = demo;
        state.localDemoOnly = true;
        applyDemoStammdatenIfNeeded();
        paint();
    } else if (state.siteUrl) {
        await reloadFromSpo();
    } else {
        state.items = buildDemoItems(state.accountEmail, state.accountName);
        state.localDemoOnly = true;
        applyDemoStammdatenIfNeeded();
        saveDemoItems(state.items);
        paint();
    }
    if (deep) {
        state.detailId = deep;
        paint();
    }
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', boot);
} else {
    boot();
}

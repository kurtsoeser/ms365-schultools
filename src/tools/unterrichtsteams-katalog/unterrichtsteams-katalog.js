/**
 * Unterrichtsteams-Katalog – Übersicht & Bearbeitung (Unterrichtsbelegung).
 */
import {
    filterUnterrichtsteamRows,
    groupUnterrichtsteamRowsByKlasse,
    uniqueFieldValues,
    sortUnterrichtsteamRows,
    rowStableKey,
    updateRowByKey,
    removeRowByKey,
    snapshotFromRows,
    loadWizardMergeFromBrowser,
    hydrateUnterrichtsbelegungFromKursteamState,
    findUnterrichtsbelegungInOtherYears,
    countLinked
} from './unterrichtsteams-katalog-logic.js';
import {
    autoLinkRows,
    buildAbgleichForRows,
    entraGroupUrl,
    fetchM365KursteamRows,
    getCachedM365Rows,
    linkPatchForSingleRow
} from './unterrichtsteams-katalog-m365.js';
import {
    buildTeacherLookupFromList,
    enrichBelegungRow,
    enrichBelegungRowsInPlace
} from '../../shared/unterrichtsbelegung-teacher-enrich-logic.js';
import { applyTeamNamesToBelegungRows } from '../../shared/unterrichtsbelegung-team-names.js';
import {
    renderKursteamM365ImportStatusHtml,
    summarizeKursteamM365ImportHint
} from '../../shared/kursteam-m365-import-status-ui.js';
import { mergeBelegungWithGraphImport } from '../../shared/kursteam-graph-import-logic.js';
import { collapseActionCell, paintStatusCell } from '../../shared/tenant-workbench-chrome.js';
import { ensureTableColumnResize } from '../../shared/table-column-resize.js';
import '../../shared/schul-organigramm-stammdaten-sync.js';

/** @type {object[]} */
let allRows = [];
let dirty = false;
let metaYearPrefix = '';
/** @type {ReturnType<typeof buildAbgleichForRows>|null} */
let lastAbgleichReport = null;
/** @type {null|((row: object) => void|Promise<void>)} */
let openM365DrawerFn = null;
/** @type {null|((msg: string, kind?: string) => void)} */
let toastFn = null;
let saveSource = 'unterrichtsteams-katalog';
let mounted = false;
/** @type {{ key: string, field: string }|null} */
let tableEditFocus = null;

const EDIT_FIELDS = ['klasse', 'fach', 'lehrerCode', 'lehrerEmail', 'teamName', 'gruppenmail'];
const VIEW_KEY = 'ms365-tenant-unterrichtsteams-view-v1';

const filters = {
    q: '',
    klasse: '',
    fach: '',
    lehrerCode: '',
    linkedOnly: false
};

/** @type {'klassen'|'liste'} */
let viewMode = 'klassen';

function readViewMode() {
    try {
        const v = localStorage.getItem(VIEW_KEY);
        if (v === 'liste' || v === 'klassen') return v;
    } catch {
        /* ignore */
    }
    return 'klassen';
}

function writeViewMode(mode) {
    const next = mode === 'liste' ? 'liste' : 'klassen';
    viewMode = next;
    try {
        localStorage.setItem(VIEW_KEY, next);
    } catch {
        /* ignore */
    }
}

function syncViewToggleUi() {
    const btnKlassen = $('utkViewKlassen');
    const btnListe = $('utkViewListe');
    if (btnKlassen) {
        btnKlassen.classList.toggle('is-active', viewMode === 'klassen');
        btnKlassen.setAttribute('aria-pressed', viewMode === 'klassen' ? 'true' : 'false');
    }
    if (btnListe) {
        btnListe.classList.toggle('is-active', viewMode === 'liste');
        btnListe.setAttribute('aria-pressed', viewMode === 'liste' ? 'true' : 'false');
    }
    const klasseLabel = $('utkFilterKlasseLabel') || $('utkFilterKlasse')?.closest('label');
    if (klasseLabel) {
        klasseLabel.hidden = viewMode === 'klassen';
    }
}

function $(id) {
    return document.getElementById(id);
}

function toolsHref(file) {
    const f = String(file || '').replace(/^\.\.\//, '').replace(/^tools\//, '');
    try {
        const p = String(window.location.pathname || '');
        if (/\/tools\//i.test(p)) return f;
    } catch {
        /* ignore */
    }
    return 'tools/' + f;
}

function toast(msg, kind) {
    if (typeof toastFn === 'function') {
        toastFn(String(msg || ''), kind);
        return;
    }
    if (typeof window.ms365ToastOrAlert === 'function') window.ms365ToastOrAlert(msg);
    else window.alert(msg);
}

function escapeHtml(text) {
    const d = document.createElement('div');
    d.textContent = text;
    return d.innerHTML;
}

function loadFromApp() {
    const api = window.ms365AppDataV2;
    if (!api || typeof api.getUnterrichtsbelegung !== 'function') {
        allRows = [];
        metaYearPrefix = '';
        return;
    }
    const snap = api.getUnterrichtsbelegung();
    metaYearPrefix = snap && snap.yearPrefix ? String(snap.yearPrefix) : '';
    allRows = sortUnterrichtsteamRows(snap && Array.isArray(snap.rows) ? snap.rows : []);
    dirty = false;
}

function waitForAppDataV2(maxMs) {
    const limit = Number.isFinite(maxMs) ? maxMs : 8000;
    return new Promise((resolve) => {
        if (window.ms365AppDataV2) {
            resolve(window.ms365AppDataV2);
            return;
        }
        const t0 = Date.now();
        const tick = () => {
            if (window.ms365AppDataV2) {
                resolve(window.ms365AppDataV2);
                return;
            }
            if (Date.now() - t0 >= limit) {
                resolve(null);
                return;
            }
            requestAnimationFrame(tick);
        };
        tick();
    });
}

/**
 * App-Belegung leer, aber Kursteam-Zwischenstand im Browser → in App-Daten schreiben.
 * @returns {{ ok: boolean, count?: number, source?: string }}
 */
function tryHydrateFromKursteamBrowserState() {
    if (allRows.length > 0) return { ok: false };
    const api = window.ms365AppDataV2;
    if (!api || typeof api.getUnterrichtsbelegung !== 'function' || typeof api.setUnterrichtsbelegung !== 'function') {
        return { ok: false };
    }
    const state = loadWizardMergeFromBrowser();
    if (!state) return { ok: false };
    const existing = api.getUnterrichtsbelegung();
    const { ok, snapshot, imported, source } = hydrateUnterrichtsbelegungFromKursteamState(existing, state);
    if (!ok || !snapshot) return { ok: false };
    api.setUnterrichtsbelegung(snapshot);
    metaYearPrefix = snapshot.yearPrefix || metaYearPrefix;
    allRows = sortUnterrichtsteamRows(snapshot.rows);
    dirty = false;
    return { ok: true, count: imported, source };
}

function saveToApp(pushM365Names) {
    const api = window.ms365AppDataV2;
    if (!api || typeof api.setUnterrichtsbelegung !== 'function') {
        toast('App-Daten nicht verfügbar.');
        return;
    }
    const snap = snapshotFromRows(allRows, {
        yearPrefix: metaYearPrefix || $('utkYearPrefix')?.value || '',
        source: saveSource || 'unterrichtsteams-katalog'
    });
    if (!snap) {
        toast('Nichts zu speichern.');
        return;
    }
    api.setUnterrichtsbelegung(snap);
    metaYearPrefix = snap.yearPrefix || metaYearPrefix;
    dirty = false;
    toast('Unterrichtsbelegung gespeichert (' + snap.rows.length + ' Teams).');
    if (pushM365Names) {
        pushDisplayNamesToM365().catch((e) => toast('M365: ' + (e.message || e)));
    }
    render();
}

async function pushDisplayNamesToM365() {
    const linked = allRows.filter((r) => r.graphGroupId && r.teamName);
    if (!linked.length) {
        toast('Keine verknüpften Teams mit Anzeigenamen.');
        return;
    }
    const { getGraphToken } = await import('../kursteams/kursteam-graph.js');
    const token = await getGraphToken();
    let ok = 0;
    let fail = 0;
    for (let i = 0; i < linked.length; i++) {
        const r = linked[i];
        try {
            const res = await fetch('https://graph.microsoft.com/v1.0/groups/' + encodeURIComponent(r.graphGroupId), {
                method: 'PATCH',
                headers: {
                    Authorization: 'Bearer ' + token,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({ displayName: r.teamName })
            });
            if (!res.ok) throw new Error(await res.text());
            ok++;
        } catch {
            fail++;
        }
    }
    toast('M365 Anzeigename: ' + ok + ' aktualisiert' + (fail ? ', ' + fail + ' fehlgeschlagen' : '') + '.');
}

function readFiltersFromUi() {
    filters.q = $('utkSearch')?.value || '';
    filters.klasse = $('utkFilterKlasse')?.value || '';
    filters.fach = $('utkFilterFach')?.value || '';
    filters.lehrerCode = $('utkFilterLehrer')?.value || '';
    filters.linkedOnly = !!$('utkFilterLinked')?.checked;
}

function fillFilterSelects() {
    const kEl = $('utkFilterKlasse');
    const fEl = $('utkFilterFach');
    const lEl = $('utkFilterLehrer');
    if (!kEl || !fEl || !lEl) return;

    const klasse = uniqueFieldValues(allRows, 'klasse');
    const fach = uniqueFieldValues(allRows, 'fach');
    const lehrer = uniqueFieldValues(allRows, 'lehrerCode');

    function fill(sel, values, current) {
        const opts = ['<option value="">Alle</option>']
            .concat(values.map((v) => '<option value="' + escapeHtml(v) + '">' + escapeHtml(v) + '</option>'))
            .join('');
        sel.innerHTML = opts;
        sel.value = current && values.indexOf(current) !== -1 ? current : '';
    }
    fill(kEl, klasse, filters.klasse);
    fill(fEl, fach, filters.fach);
    fill(lEl, lehrer, filters.lehrerCode);
}

function getTeacherLookup() {
    try {
        const load =
            typeof window.ms365TenantSettingsLoad === 'function' ? window.ms365TenantSettingsLoad : null;
        const data = load ? load() : null;
        return buildTeacherLookupFromList(data && Array.isArray(data.teachers) ? data.teachers : []);
    } catch {
        return buildTeacherLookupFromList([]);
    }
}

function enrichAllRowsFromTenant(options) {
    const quiet = !!(options && options.quiet);
    const persist = !!(options && options.persist);
    const lookup = getTeacherLookup();
    const { rows, changed } = enrichBelegungRowsInPlace(allRows, lookup);
    if (!changed) {
        if (!quiet) toast('Keine fehlenden Namen/E-Mails – Stammdaten (Lehrerliste) prüfen oder Kürzel eintragen.');
        return 0;
    }
    allRows = sortUnterrichtsteamRows(rows);
    if (persist) {
        const api = window.ms365AppDataV2;
        if (api && typeof api.setUnterrichtsbelegung === 'function') {
            const snap = snapshotFromRows(allRows, {
                yearPrefix: metaYearPrefix || $('utkYearPrefix')?.value || '',
                source: 'unterrichtsteams-katalog'
            });
            if (snap) {
                api.setUnterrichtsbelegung(snap);
                dirty = false;
            }
        } else {
            dirty = true;
        }
    } else {
        dirty = true;
    }
    if (!quiet) toast(changed + ' Zeile(n): Lehrkraft-Name und/oder E-Mail ergänzt.');
    return changed;
}

function yearPrefixForM365() {
    const fromUi = $('utkYearPrefix') && $('utkYearPrefix').value ? String($('utkYearPrefix').value).trim() : '';
    return fromUi || metaYearPrefix || 'SJ26-27';
}

function updateM365ButtonHint() {
    const hint = $('utkM365BtnHint');
    if (!hint) return;
    const summary = summarizeKursteamM365ImportHint(lastAbgleichReport);
    if (!summary.text || summary.tone === 'none') {
        hint.hidden = true;
        hint.textContent = '';
        hint.classList.remove('utk-m365-btn-hint--ok');
        return;
    }
    hint.hidden = false;
    hint.textContent = summary.text;
    hint.classList.toggle('utk-m365-btn-hint--ok', summary.tone === 'ok');
}

function isM365ModalOpen() {
    return !!$('utkM365Modal')?.classList.contains('open');
}

function openM365Modal() {
    const modal = $('utkM365Modal');
    if (!modal) return;
    modal.classList.add('open');
    modal.setAttribute('aria-hidden', 'false');
    const box = modal.querySelector('.utk-m365-modal__box');
    if (box && typeof box.focus === 'function') box.focus();
}

function closeM365Modal() {
    const modal = $('utkM365Modal');
    if (!modal) return;
    modal.classList.remove('open');
    modal.setAttribute('aria-hidden', 'true');
}

function renderImportStatusPanel() {
    const host = $('utkImportStatusHost') || $('utkAbgleichHost');
    if (!host) return;
    host.innerHTML = renderKursteamM365ImportStatusHtml(lastAbgleichReport, {
        planLabel: 'Unterrichtsteams-Katalog',
        emptyHint:
            'Nach „Teams aus M365 laden“ sehen Sie hier denselben Status wie in Kursteams (passend / fehlen / nur in M365).',
        noPlanHint: 'Der Katalog ist noch leer – laden Sie Teams aus M365 und ergänzen Sie sie hier.'
    });
    updateM365ButtonHint();
}

function refreshAbgleichFromRows() {
    if (!getCachedM365Rows().length) {
        lastAbgleichReport = null;
        renderImportStatusPanel();
        return;
    }
    lastAbgleichReport = buildAbgleichForRows(allRows);
    renderImportStatusPanel();
}

async function loadM365Teams() {
    const btn = $('utkM365Load');
    if (btn) btn.disabled = true;
    const status = $('utkM365Status');
    if (status) status.textContent = 'Lade Teams aus Microsoft 365 …';
    try {
        const yp = yearPrefixForM365();
        const n = (await fetchM365KursteamRows(yp)).length;
        refreshAbgleichFromRows();
        toast(n ? n + ' Kursteam(s) aus M365 geladen (Präfix „' + yp + '“).' : 'Keine Kursteams mit diesem Präfix in M365 gefunden.');
    } catch (e) {
        toast('M365: ' + (e && e.message ? e.message : e));
    } finally {
        if (btn) btn.disabled = false;
        if (status) status.textContent = '';
    }
}

function linkAllFromAbgleich() {
    if (!getCachedM365Rows().length) {
        toast('Zuerst „Teams aus M365 laden“ (Anmeldung nötig).');
        openM365Modal();
        return;
    }
    const { rows, linked, report } = autoLinkRows(allRows);
    allRows = sortUnterrichtsteamRows(rows);
    lastAbgleichReport = report;
    if (linked > 0) {
        dirty = true;
        const hint = $('utkDirtyHint');
        if (hint) hint.hidden = false;
    }
    renderImportStatusPanel();
    toast(linked ? linked + ' Zeile(n) mit M365 verknüpft – bitte speichern.' : 'Keine neuen Verknüpfungen (bereits verknüpft oder kein Treffer).');
    render();
}

function importOnlyInM365Rows() {
    if (!getCachedM365Rows().length) {
        toast('Zuerst „Teams aus M365 laden“ (Anmeldung nötig).');
        openM365Modal();
        return;
    }
    refreshAbgleichFromRows();
    const only = (lastAbgleichReport && lastAbgleichReport.onlyInM365) || [];
    if (!only.length) {
        toast('Keine Teams „nur in M365“ – Katalog und Tenant sind deckungsgleich oder nichts geladen.');
        return;
    }
    const importRows = only.map((r) => ({
        klasse: r.klasse || '',
        fach: r.fach || '',
        lehrerCode: r.lehrerCode || '',
        gruppe: r.gruppe || '',
        teamName: r.teamName || '',
        gruppenmail: r.gruppenmail || '',
        graphGroupId: r.graphGroupId || '',
        lehrerEmail: r.lehrerEmail || ''
    }));
    const existing = snapshotFromRows(allRows, {
        yearPrefix: metaYearPrefix || $('utkYearPrefix')?.value || '',
        source: 'unterrichtsteams-katalog'
    });
    const { snapshot, stats } = mergeBelegungWithGraphImport(existing, importRows, {
        yearPrefix: metaYearPrefix || $('utkYearPrefix')?.value || '',
        source: 'unterrichtsteams-katalog+m365-import'
    });
    allRows = sortUnterrichtsteamRows(snapshot.rows || []);
    metaYearPrefix = snapshot.yearPrefix || metaYearPrefix;
    if (stats.added > 0 || stats.updated > 0) {
        dirty = true;
        const hint = $('utkDirtyHint');
        if (hint) hint.hidden = false;
    }
    refreshAbgleichFromRows();
    toast(
        (stats.added || 0) +
            ' Team(s) aus M365 ergänzt' +
            (stats.updated ? ', ' + stats.updated + ' aktualisiert' : '') +
            ' – bitte speichern.'
    );
    render();
}

function linkOneRowByKey(key) {
    if (!getCachedM365Rows().length) {
        toast('Zuerst „Teams aus M365 laden“.');
        openM365Modal();
        return;
    }
    const row = allRows.find((r) => rowStableKey(r) === key);
    if (!row) return;
    const patch = linkPatchForSingleRow(row);
    if (!patch) {
        toast('Kein passendes Team in M365 (Mail-Nickname oder Klasse/Fach/LK prüfen).');
        return;
    }
    const res = updateRowByKey(allRows, key, patch);
    if (res.ok) {
        allRows = sortUnterrichtsteamRows(res.rows);
        dirty = true;
        refreshAbgleichFromRows();
        render();
        toast('Verknüpft – bitte speichern.');
    }
}

function unlinkRowByKey(key) {
    const res = updateRowByKey(allRows, key, { graphGroupId: '' });
    if (res.ok) {
        allRows = res.rows;
        dirty = true;
        refreshAbgleichFromRows();
        render();
    }
}

function normStr(value) {
    return String(value ?? '').trim();
}

function startCellEdit(td, initialValue, onCommit, editOpts) {
    const prevText = String(initialValue ?? '');
    const input = document.createElement('input');
    input.className = 'cell-editor';
    input.type = 'text';
    input.value = prevText;
    td.replaceChildren(input);
    input.focus();
    input.select();

    let finished = false;
    const finish = (value, meta) => {
        if (finished) return;
        finished = true;
        onCommit(value, meta);
    };
    const commit = () => finish(normStr(input.value));
    const cancel = () => finish(prevText, { cancelled: true });

    input.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
            e.preventDefault();
            commit();
        } else if (e.key === 'Escape') {
            e.preventDefault();
            cancel();
        } else if (e.key === 'Tab' && editOpts && editOpts.tabAdvance) {
            e.preventDefault();
            finish(normStr(input.value), { tab: e.shiftKey ? 'prev' : 'next' });
        }
    });
    input.addEventListener('blur', () => commit());
}

function bindEditableCell(td, getInitial, onCommit, opts) {
    td.classList.add('is-editable-cell');
    td.title = (opts && opts.title) || 'Klicken zum Bearbeiten';
    const open = () => {
        if (td.querySelector('input.cell-editor')) return;
        startCellEdit(td, typeof getInitial === 'function' ? getInitial() : '', onCommit, {
            tabAdvance: true
        });
    };
    td.addEventListener('click', (e) => {
        if (e.target && e.target.closest && e.target.closest('input.cell-editor')) return;
        open();
    });
    td.addEventListener('dblclick', (e) => {
        e.preventDefault();
        open();
    });
}

function fieldDisplay(row, field) {
    if (field === 'lehrerCode') return String((row && row.lehrerCode) || '');
    if (field === 'lehrerEmail') return String((row && row.lehrerEmail) || '');
    if (field === 'teamName') return String((row && row.teamName) || '');
    if (field === 'gruppenmail') return String((row && row.gruppenmail) || '');
    if (field === 'fach') return String((row && row.fach) || '');
    return String((row && row.klasse) || '');
}

function paintFieldCell(td, row, field) {
    const value = fieldDisplay(row, field);
    if (field === 'lehrerCode' && value) {
        const code = document.createElement('code');
        code.textContent = value;
        td.replaceChildren(code);
        return;
    }
    td.textContent = value || '';
}

function commitFieldEdit(key, field, next, meta) {
    if (meta && meta.cancelled) {
        tableEditFocus = null;
        render();
        return;
    }
    const patch = {};
    patch[field] = next;
    const res = updateRowByKey(allRows, key, patch);
    if (res.ok) {
        allRows = res.rows;
        if (field === 'lehrerCode') {
            const idx = allRows.findIndex((r) => rowStableKey(r) === key);
            if (idx >= 0) {
                allRows[idx] = enrichBelegungRow(allRows[idx], getTeacherLookup(), {});
            }
        }
        dirty = true;
        const hint = $('utkDirtyHint');
        if (hint) hint.hidden = false;
    }
    if (meta && meta.tab) {
        const at = EDIT_FIELDS.indexOf(field);
        const step = meta.tab === 'prev' ? -1 : 1;
        const nextField = EDIT_FIELDS[at + step];
        tableEditFocus = nextField ? { key, field: nextField } : null;
    } else {
        tableEditFocus = null;
    }
    render();
}

function paintM365StatusCell(td, row, tr) {
    const gid = String((row && row.graphGroupId) || '').trim();
    if (!gid) {
        paintStatusCell(
            td,
            {
                kind: 'unlinked',
                label: 'Nicht verknüpft',
                title: 'Klick: Microsoft-365-Team verknüpfen oder anlegen'
            },
            tr
        );
    } else {
        const title =
            (row.teamName ? String(row.teamName) : '') +
            (row.gruppenmail ? '\nAlias: ' + String(row.gruppenmail) : '') +
            '\nGroup-ID: ' +
            gid +
            '\nKlick: in Microsoft 365 verwalten';
        paintStatusCell(td, { kind: 'linked', label: 'Verknüpft', title }, tr);
    }
    td.classList.add('is-action');
    const statusBtn = td.querySelector('.ts-status--btn');
    if (statusBtn) statusBtn.classList.add('utk-m365-open');
}

function buildActionCell(linked, graphGroupId) {
    const td = document.createElement('td');
    td.className = 'utk-action-cell action-cell';

    const linkBtn = document.createElement('button');
    linkBtn.type = 'button';
    linkBtn.className = 'mini-btn utk-m365-link';
    linkBtn.setAttribute('data-menu-label', 'In Microsoft 365');
    linkBtn.title = 'Team in Microsoft 365 verwalten oder verknüpfen';
    linkBtn.innerHTML = '<i class="bi bi-microsoft" aria-hidden="true"></i>';
    td.appendChild(linkBtn);

    if (linked && graphGroupId) {
        const entra = document.createElement('button');
        entra.type = 'button';
        entra.className = 'mini-btn utk-m365-entra';
        entra.setAttribute('data-menu-label', 'In Entra öffnen');
        entra.setAttribute('data-entra-url', entraGroupUrl(graphGroupId));
        entra.title = 'In Entra öffnen';
        entra.innerHTML = '<i class="bi bi-box-arrow-up-right" aria-hidden="true"></i>';
        td.appendChild(entra);
    }
    if (linked) {
        const unlink = document.createElement('button');
        unlink.type = 'button';
        unlink.className = 'mini-btn utk-m365-unlink';
        unlink.setAttribute('data-menu-label', 'Verknüpfung lösen');
        unlink.title = 'Verknüpfung lösen';
        unlink.innerHTML = '<i class="bi bi-x-lg" aria-hidden="true"></i>';
        td.appendChild(unlink);
    }

    const del = document.createElement('button');
    del.type = 'button';
    del.className = 'mini-btn utk-del';
    del.setAttribute('data-menu-label', 'Löschen');
    del.title = 'Zeile entfernen';
    del.innerHTML = '<i class="bi bi-trash" aria-hidden="true"></i>';
    td.appendChild(del);
    return td;
}

/**
 * @param {object[]} rows
 * @param {{ hideKlasse?: boolean }} [opts]
 * @returns {HTMLTableSectionElement}
 */
function buildTableBody(rows, opts) {
    const hideKlasse = !!(opts && opts.hideKlasse);
    const tbody = document.createElement('tbody');
    rows.forEach((r) => {
        const key = rowStableKey(r);
        const linked = !!String(r.graphGroupId || '').trim();
        const tr = document.createElement('tr');
        tr.dataset.utkKey = key;

        EDIT_FIELDS.forEach((field) => {
            if (hideKlasse && field === 'klasse') return;
            if (field === 'lehrerEmail') {
                const tdName = document.createElement('td');
                tdName.className = 'utk-cell-readonly';
                tdName.title = 'Aus Stammdaten (Lehrkraft-Kürzel)';
                tdName.textContent = r.lehrerName || '—';
                tr.appendChild(tdName);
            }
            const td = document.createElement('td');
            td.dataset.utkField = field;
            paintFieldCell(td, r, field);
            bindEditableCell(
                td,
                () => fieldDisplay(allRows.find((x) => rowStableKey(x) === key) || r, field),
                (next, meta) => commitFieldEdit(key, field, next, meta),
                { title: 'Klicken zum Bearbeiten · Tab springt zur nächsten Spalte' }
            );
            tr.appendChild(td);
        });

        const tdM365 = document.createElement('td');
        paintM365StatusCell(tdM365, r, tr);
        tdM365.addEventListener('click', (ev) => {
            if (ev && typeof ev.preventDefault === 'function') ev.preventDefault();
            const live = allRows.find((x) => rowStableKey(x) === key) || r;
            if (typeof openM365DrawerFn === 'function') {
                void openM365DrawerFn(live);
                return;
            }
            linkOneRowByKey(key);
        });
        tr.appendChild(tdM365);

        const actionTd = buildActionCell(linked, r.graphGroupId);
        tr.appendChild(actionTd);

        const openRow = () => {
            const live = allRows.find((x) => rowStableKey(x) === key) || null;
            if (live && typeof openM365DrawerFn === 'function') {
                void openM365DrawerFn(live);
                return;
            }
            linkOneRowByKey(key);
        };
        actionTd.querySelector('.utk-m365-link')?.addEventListener('click', openRow);
        actionTd.querySelector('.utk-m365-entra')?.addEventListener('click', () => {
            const url = actionTd.querySelector('.utk-m365-entra')?.getAttribute('data-entra-url');
            if (url) window.open(url, '_blank', 'noopener');
        });
        actionTd.querySelector('.utk-m365-unlink')?.addEventListener('click', () => {
            if (!window.confirm('M365-Verknüpfung für diese Zeile entfernen?')) return;
            unlinkRowByKey(key);
        });
        actionTd.querySelector('.utk-del')?.addEventListener('click', () => {
            if (!window.confirm('Diese Zeile aus der Unterrichtsbelegung entfernen?')) return;
            const res = removeRowByKey(allRows, key);
            allRows = res.rows;
            dirty = true;
            render();
        });
        collapseActionCell(actionTd);
        tbody.appendChild(tr);
    });
    return tbody;
}

/**
 * @param {{ hideKlasse?: boolean }} [opts]
 */
function tableHeadHtml(opts) {
    const hideKlasse = !!(opts && opts.hideKlasse);
    return (
        '<thead><tr>' +
        (hideKlasse ? '' : '<th>Klasse</th>') +
        '<th>Fach</th><th>LK</th><th>Name</th><th>Lehrer E-Mail</th>' +
        '<th>Anzeigename</th><th>Mail-Nickname</th>' +
        '<th class="ts-status-col" title="Microsoft-365-Team – Klick öffnet den Drawer">M365</th>' +
        '<th class="action-cell">Aktion</th>' +
        '</tr></thead>'
    );
}

/**
 * @param {HTMLElement} host
 * @param {HTMLElement} root
 */
function finishTableMount(host, root) {
    host.replaceChildren(root);
    root.querySelectorAll('table.utk-table').forEach(function (table) {
        table.setAttribute('data-ms365-col-resize', '1');
        table.setAttribute(
            'data-col-resize-key',
            viewMode === 'klassen' ? 'stammdaten-unterrichtsteams-klasse' : 'stammdaten-unterrichtsteams'
        );
        ensureTableColumnResize(/** @type {HTMLElement} */ (table));
    });
    if (tableEditFocus) {
        const focus = tableEditFocus;
        tableEditFocus = null;
        const tr = Array.from(host.querySelectorAll('tr')).find(
            (row) => row.dataset && row.dataset.utkKey === focus.key
        );
        const td = tr && tr.querySelector('[data-utk-field="' + focus.field + '"]');
        if (td) {
            startCellEdit(
                td,
                fieldDisplay(allRows.find((x) => rowStableKey(x) === focus.key) || {}, focus.field),
                (next, meta) => commitFieldEdit(focus.key, focus.field, next, meta),
                { tabAdvance: true }
            );
        }
    }
}

function renderTable(filtered) {
    const host = $('utkTableHost');
    if (!host) return;
    if (!filtered.length) {
        host.innerHTML =
            '<p class="muted" style="margin:12px;">Keine Einträge für die aktuelle Filterung.</p>';
        tableEditFocus = null;
        return;
    }

    if (viewMode === 'klassen') {
        const groups = groupUnterrichtsteamRowsByKlasse(filtered);
        const stack = document.createElement('div');
        stack.className = 'utk-klasse-stack';
        stack.setAttribute('aria-label', 'Unterrichtsteams nach Klassen');
        groups.forEach(function (g) {
            const section = document.createElement('section');
            section.className = 'utk-klasse-section';
            section.dataset.klasse = g.klasse || '';
            const head = document.createElement('header');
            head.className = 'utk-klasse-section__head';
            head.innerHTML =
                '<h3 class="utk-klasse-section__title">' +
                escapeHtml(g.label) +
                '</h3>' +
                '<p class="muted utk-klasse-section__meta">' +
                g.rows.length +
                ' Team' +
                (g.rows.length === 1 ? '' : 's') +
                '</p>';
            section.appendChild(head);
            const wrap = document.createElement('div');
            wrap.className = 'teachers-table-wrap utk-table-wrap';
            const table = document.createElement('table');
            table.className = 'teachers-table utk-table';
            table.setAttribute('aria-label', 'Unterrichtsteams Klasse ' + g.label);
            table.innerHTML = tableHeadHtml({ hideKlasse: true });
            table.appendChild(buildTableBody(g.rows, { hideKlasse: true }));
            wrap.appendChild(table);
            section.appendChild(wrap);
            stack.appendChild(section);
        });
        finishTableMount(host, stack);
        return;
    }

    const wrap = document.createElement('div');
    wrap.className = 'teachers-table-wrap utk-table-wrap';
    wrap.setAttribute('aria-label', 'Unterrichtsteams als Gesamtliste');
    const table = document.createElement('table');
    table.className = 'teachers-table utk-table';
    table.setAttribute('aria-label', 'Unterrichtsteams (editierbar per Klick)');
    table.innerHTML = tableHeadHtml({ hideKlasse: false });
    table.appendChild(buildTableBody(filtered, { hideKlasse: false }));
    wrap.appendChild(table);
    finishTableMount(host, wrap);
}

function render() {
    viewMode = readViewMode();
    syncViewToggleUi();
    readFiltersFromUi();
    if (viewMode === 'klassen') {
        filters.klasse = '';
        if ($('utkFilterKlasse')) $('utkFilterKlasse').value = '';
    }
    fillFilterSelects();
    const filtered = filterUnterrichtsteamRows(allRows, filters);
    const api = window.ms365AppDataV2;
    const schoolYear =
        api && typeof api.getContainer === 'function'
            ? String(api.getContainer()?.years?.current || '').trim()
            : '';
    const stats = $('utkStats');
    if (stats) {
        stats.innerHTML =
            '<span><strong>' +
            allRows.length +
            '</strong> Teams gesamt</span>' +
            '<span><strong>' +
            filtered.length +
            '</strong> angezeigt</span>' +
            '<span><strong>' +
            countLinked(allRows) +
            '</strong> mit M365-ID</span>' +
            (schoolYear ? '<span>App-Schuljahr: <strong>' + escapeHtml(schoolYear) + '</strong></span>' : '') +
            (metaYearPrefix ? '<span>Team-Präfix: <strong>' + escapeHtml(metaYearPrefix) + '</strong></span>' : '');
    }
    const empty = $('utkEmpty');
    if (empty) {
        empty.hidden = allRows.length > 0;
        if (!allRows.length) {
            let otherHint = '';
            if (api && typeof api.getContainer === 'function') {
                const other = findUnterrichtsbelegungInOtherYears(api.getContainer(), schoolYear);
                if (other) {
                    otherHint =
                        ' Im Schuljahr <strong>' +
                        escapeHtml(other.year) +
                        '</strong> sind <strong>' +
                        other.count +
                        '</strong> Teams gespeichert – ggf. im Dashboard das aktive Schuljahr wechseln.';
                }
            }
            empty.innerHTML =
                'Noch keine Teams in den App-Daten für das aktuelle Schuljahr.' +
                otherHint +
                ' In <a href="' +
                toolsHref('kursteams.html') +
                '">Kursteams</a> Team-Namen generieren oder ' +
                '<strong>Bestehende Teams importieren</strong> (Button oben bzw. in Kursteams).';
        }
    }
    const hint = $('utkDirtyHint');
    if (hint) hint.hidden = !dirty;
    const yp = $('utkYearPrefix');
    if (yp && metaYearPrefix && !yp.value) yp.value = metaYearPrefix;
    renderTable(filtered);
    renderImportStatusPanel();
}

function pullFromWizard() {
    const state = loadWizardMergeFromBrowser();
    const api = window.ms365AppDataV2;
    const existing = api && typeof api.getUnterrichtsbelegung === 'function' ? api.getUnterrichtsbelegung() : null;
    const { ok, snapshot, imported, source } = hydrateUnterrichtsbelegungFromKursteamState(existing, state);
    if (!ok || !imported) {
        toast('Kein Kursteam-/WebUntis-Stand im Browser – zuerst in Kursteams importieren oder Team-Namen generieren.');
        return;
    }
    if (snapshot && snapshot.rows) {
        allRows = sortUnterrichtsteamRows(snapshot.rows);
        metaYearPrefix = snapshot.yearPrefix || metaYearPrefix;
        if (api && typeof api.setUnterrichtsbelegung === 'function') {
            api.setUnterrichtsbelegung(snapshot);
            dirty = false;
            toast(imported + ' Einträge aus Assistent übernommen und gespeichert (' + source + ').');
        } else {
            dirty = true;
            toast(imported + ' Einträge übernommen (' + source + '). App-Daten fehlen – bitte „Speichern“ nach Neuladen.');
        }
        render();
    }
}

function addEmptyRow() {
    allRows.push({
        klasse: '',
        fach: '',
        lehrerCode: '',
        lehrerEmail: '',
        gruppe: '',
        teamName: '',
        gruppenmail: '',
        graphGroupId: ''
    });
    dirty = true;
    render();
}

function wireUi() {
    $('utkRefresh')?.addEventListener('click', () => {
        if (dirty && !window.confirm('Ungespeicherte Änderungen verwerfen und neu laden?')) return;
        loadFromApp();
        render();
    });
    $('utkSave')?.addEventListener('click', () => {
        const push = !!$('utkPushM365')?.checked;
        metaYearPrefix = $('utkYearPrefix')?.value || metaYearPrefix;
        saveToApp(push);
    });
    $('utkPullWizard')?.addEventListener('click', () => pullFromWizard());
    $('utkEnrichTeachers')?.addEventListener('click', () => {
        enrichAllRowsFromTenant({ persist: false });
        render();
    });
    $('utkAddRow')?.addEventListener('click', () => addEmptyRow());
    $('utkGenerateTeamNames')?.addEventListener('click', () => {
        const named = applyTeamNamesToBelegungRows(allRows, {
            yearPrefix: metaYearPrefix || $('utkYearPrefix')?.value || '',
            onlyMissing: true
        });
        if (!named.filled) {
            toast(
                named.skipped
                    ? 'Keine neuen Teamnamen – Zeilen brauchen Klasse, Fach und Kürzel/E-Mail.'
                    : 'Alle Zeilen haben bereits Teamnamen.',
                'warn'
            );
            return;
        }
        allRows = sortUnterrichtsteamRows(named.rows);
        dirty = true;
        toast(named.filled + ' Teamname' + (named.filled === 1 ? '' : 'n') + ' erzeugt.');
        render();
    });
    $('utkOpenM365Import')?.addEventListener('click', () => openM365Modal());
    $('utkCloseM365Import')?.addEventListener('click', () => closeM365Modal());
    $('utkDoneM365Import')?.addEventListener('click', () => closeM365Modal());
    $('utkM365Modal')?.addEventListener('click', (ev) => {
        if (ev.target === $('utkM365Modal')) closeM365Modal();
    });
    document.addEventListener('keydown', (ev) => {
        if (ev.key === 'Escape' && isM365ModalOpen()) closeM365Modal();
    });
    $('utkM365Load')?.addEventListener('click', () => loadM365Teams());
    $('utkM365LinkAll')?.addEventListener('click', () => linkAllFromAbgleich());
    $('utkM365ImportOnly')?.addEventListener('click', () => importOnlyInM365Rows());
    ['utkSearch', 'utkFilterKlasse', 'utkFilterFach', 'utkFilterLehrer', 'utkFilterLinked'].forEach((id) => {
        $(id)?.addEventListener('input', () => render());
        $(id)?.addEventListener('change', () => render());
    });
    $('utkViewKlassen')?.addEventListener('click', () => {
        writeViewMode('klassen');
        render();
    });
    $('utkViewListe')?.addEventListener('click', () => {
        writeViewMode('liste');
        render();
    });
    $('utkResetFilters')?.addEventListener('click', () => {
        filters.q = '';
        filters.klasse = '';
        filters.fach = '';
        filters.lehrerCode = '';
        filters.linkedOnly = false;
        if ($('utkSearch')) $('utkSearch').value = '';
        if ($('utkFilterLinked')) $('utkFilterLinked').checked = false;
        render();
    });
}

/**
 * @param {{
 *   openM365Drawer?: (row: object) => void|Promise<void>,
 *   toast?: (msg: string, kind?: string) => void,
 *   source?: string
 * }} [opts]
 */
export async function mountUnterrichtsteamsKatalog(opts) {
    if (opts && typeof opts.openM365Drawer === 'function') openM365DrawerFn = opts.openM365Drawer;
    if (opts && typeof opts.toast === 'function') toastFn = opts.toast;
    if (opts && opts.source) saveSource = String(opts.source);

    if (mounted) {
        loadFromApp();
        render();
        return apiExport();
    }
    mounted = true;
    wireUi();
    await waitForAppDataV2();
    loadFromApp();
    const hydrated = tryHydrateFromKursteamBrowserState();
    if (hydrated.ok && hydrated.count) {
        toast(
            hydrated.count +
                ' Teams aus dem Kursteam-Zwischenstand in die App-Daten übernommen (' +
                (hydrated.source || 'kursteams') +
                ').'
        );
    }
    enrichAllRowsFromTenant({ quiet: true, persist: true });
    render();
    return apiExport();
}

function applyDrawerMatch(rowKey, group) {
    const gid = String((group && group.id) || '').trim();
    const patch = {
        graphGroupId: gid,
        linkedAt: gid ? new Date().toISOString() : ''
    };
    if (group && group.displayName) patch.teamName = String(group.displayName);
    if (group && group.mailNickname) patch.gruppenmail = String(group.mailNickname);
    const res = updateRowByKey(allRows, rowKey, patch);
    if (!res.ok) return false;
    allRows = sortUnterrichtsteamRows(res.rows);
    dirty = true;
    saveToApp(false);
    render();
    return true;
}

function applyDrawerUnmatch(rowKey) {
    const res = updateRowByKey(allRows, rowKey, { graphGroupId: '', linkedAt: '' });
    if (!res.ok) return false;
    allRows = res.rows;
    dirty = true;
    saveToApp(false);
    render();
    return true;
}

function findRowByKeyOrQuery(raw) {
    const q = String(raw || '').trim();
    if (!q) return null;
    const byKey = allRows.find((r) => rowStableKey(r) === q);
    if (byKey) return byKey;
    const lower = q.toLowerCase();
    return (
        allRows.find((r) => String(r.graphGroupId || '').toLowerCase() === lower) ||
        allRows.find((r) => String(r.gruppenmail || '').toLowerCase() === lower) ||
        allRows.find((r) => String(r.teamName || '').toLowerCase() === lower) ||
        null
    );
}

function apiExport() {
    const api = {
        filterUnterrichtsteamRows,
        rowStableKey,
        getRows: () => allRows.slice(),
        findRowByKeyOrQuery,
        applyDrawerMatch,
        applyDrawerUnmatch,
        reload: () => {
            loadFromApp();
            render();
        },
        openRow: (row) => {
            if (row && typeof openM365DrawerFn === 'function') return openM365DrawerFn(row);
            return null;
        }
    };
    window.ms365UnterrichtsteamsKatalog = api;
    return api;
}

window.ms365UnterrichtsteamsKatalog = {
    filterUnterrichtsteamRows,
    mount: mountUnterrichtsteamsKatalog,
    reload: () => {
        loadFromApp();
        render();
    }
};

function bootToolPage() {
    if (!document.getElementById('utkTableHost')) return;
    // Tenant-Panel bootet selbst über installTenantUnterrichtsteamsPanel
    if (document.getElementById('panelMainUnterrichtsteams')) return;
    void mountUnterrichtsteamsKatalog();
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', bootToolPage);
} else {
    bootToolPage();
}

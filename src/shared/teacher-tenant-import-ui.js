/**
 * UI: Lehrkräfte und Schüler:innen anhand Education-Lizenz aus dem Tenant einlesen.
 * Einmal binden pro Seite (Einrichtung Schritt 4/5, Schul-Einstellungen).
 */

import {
    applyStudentImportSelection,
    applyTeacherImportSelection,
    buildStudentImportPreview,
    buildTeacherImportPreview,
    facultyUserPlanSkuIds,
    metaLooksLikeTeacherRole,
    normalizeImportMergeOpts,
    studentUserPlanSkuIds
} from './graph-licenses.js';
import { escapeHtml, normStr } from './utils/strings.js';

/** Textfilter: alle Wörter müssen in Name, E-Mail, Kürzel/Klasse, Lizenz oder Metadaten vorkommen. */
export function rowMatchesTextFilter(row, query, colKey) {
    const tokens = String(query || '')
        .trim()
        .toLowerCase()
        .split(/\s+/)
        .filter(Boolean);
    if (!tokens.length) return true;
    const hay = [
        row && row.name,
        row && row.email,
        row && colKey ? row[colKey] : '',
        row && row.licenseLabel,
        row && row.localName,
        row && row.localEmail,
        row && row.localKlasse,
        row && row.matchKind,
        row && row.department,
        row && row.officeLocation,
        row && row.jobTitle
    ]
        .map(function (v) {
            return String(v || '').toLowerCase();
        })
        .join('\n');
    return tokens.every(function (t) {
        return hay.includes(t);
    });
}

/** Exakter Metadaten-Filter (Abteilung / Büro / Position). */
export function rowMatchesMetaFilters(row, filters) {
    const f = filters && typeof filters === 'object' ? filters : {};
    const dept = String(f.department || '').trim().toLowerCase();
    const office = String(f.officeLocation || '').trim().toLowerCase();
    const job = String(f.jobTitle || '').trim().toLowerCase();
    if (dept && String((row && row.department) || '').trim().toLowerCase() !== dept) return false;
    if (office && String((row && row.officeLocation) || '').trim().toLowerCase() !== office) return false;
    if (job && String((row && row.jobTitle) || '').trim().toLowerCase() !== job) return false;
    if (f.teacherHintOnly && !metaLooksLikeTeacherRole(row)) return false;
    return true;
}

export function collectMetaFilterOptions(rows) {
    const departments = new Set();
    const offices = new Set();
    const jobs = new Set();
    let teacherHintCount = 0;
    (Array.isArray(rows) ? rows : []).forEach(function (row) {
        const d = normStr(row && row.department);
        const o = normStr(row && row.officeLocation);
        const j = normStr(row && row.jobTitle);
        if (d) departments.add(d);
        if (o) offices.add(o);
        if (j) jobs.add(j);
        if (metaLooksLikeTeacherRole(row)) teacherHintCount++;
    });
    function sorted(set) {
        return Array.from(set).sort(function (a, b) {
            return a.localeCompare(b, 'de', { sensitivity: 'base' });
        });
    }
    return {
        departments: sorted(departments),
        offices: sorted(offices),
        jobs: sorted(jobs),
        teacherHintCount: teacherHintCount
    };
}

function el(id) {
    return document.getElementById(id);
}

function defaultToast(msg) {
    if (typeof window.ms365ShowToast === 'function') window.ms365ShowToast(msg);
    else if (typeof window.ms365ToastOrAlert === 'function') window.ms365ToastOrAlert(msg);
    else window.alert(msg);
}

function graphApi() {
    const x = window.ms365GraphUnifiedGroups;
    if (!x) throw new Error('graph-unified-groups.js fehlt.');
    return x;
}

function checked(id, fallback) {
    const box = id ? el(id) : null;
    if (!box) return fallback !== false;
    return !!box.checked;
}

function matchStatusHtml(row, isStudent) {
    if (!row.alreadyInList) {
        return '<span class="sw-lic-status sw-lic-status--new">neu</span>';
    }
    const kind = String(row.matchKind || 'email');
    let label = 'in der Liste';
    let cls = 'sw-lic-status--exists';
    if (kind === 'nameClass') {
        label = 'Name+Klasse';
        cls = 'sw-lic-status--match';
    } else if (kind === 'name') {
        label = 'Name? prüfen';
        cls = 'sw-lic-status--review';
    } else if (kind === 'email') {
        label = 'E-Mail-Treffer';
        cls = 'sw-lic-status--exists';
    }
    const tips = [];
    if (row.nameDiffers) tips.push('Name ≠');
    if (row.emailDiffers) tips.push('E-Mail ≠');
    if (isStudent && row.klasseDiffers) tips.push('Klasse ≠');
    if (isStudent && !row.localKlasse && row.guessedKlasse) tips.push('Klasse leer');
    if (row.localEmail && row.emailDiffers) tips.push('lokal: ' + row.localEmail);
    else if (row.localName && row.nameDiffers) tips.push('lokal: ' + row.localName);
    const tipHtml = tips.length
        ? '<span class="sw-lic-diff-hints" title="' +
          escapeHtml(tips.join(' · ')) +
          '">' +
          escapeHtml(tips.slice(0, 3).join(' · ')) +
          '</span>'
        : '';
    return '<span class="sw-lic-status ' + cls + '">' + escapeHtml(label) + '</span>' + tipHtml;
}

/**
 * @param {object} cfg
 * @param {'teachers'|'students'} [cfg.kind]
 */
export function bindTeacherTenantImport(cfg) {
    return bindLicenseTenantImport(Object.assign({ kind: 'teachers' }, cfg));
}

export function bindStudentTenantImport(cfg) {
    return bindLicenseTenantImport(Object.assign({ kind: 'students' }, cfg));
}

function kindSpec(kind) {
    if (kind === 'students') {
        return {
            skuIds: studentUserPlanSkuIds,
            buildPreview: buildStudentImportPreview,
            apply: applyStudentImportSelection,
            getExisting: function (cfg) {
                return typeof cfg.getExistingStudents === 'function'
                    ? cfg.getExistingStudents()
                    : [];
            },
            familyWho: 'Schüler:innen',
            personWord: 'Schüler-Konto/Konten',
            noneMsg: 'Keine Konten mit A1/A3/A5 für Schüler:innen gefunden.',
            colKey: 'klasse',
            colLabel: 'Klasse',
            emptyHint: 'Keine Treffer für die gewählten Lizenzen (oder alle Konten sind inaktiv).',
            isStudent: true
        };
    }
    return {
        skuIds: facultyUserPlanSkuIds,
        buildPreview: buildTeacherImportPreview,
        apply: applyTeacherImportSelection,
        getExisting: function (cfg) {
            return typeof cfg.getExistingTeachers === 'function' ? cfg.getExistingTeachers() : [];
        },
        familyWho: 'Lehrpersonal',
        personWord: 'Lehrkraft-Konto/Konten',
        noneMsg: 'Keine Konten mit A1/A3/A5 für Lehrpersonal gefunden.',
        colKey: 'code',
        colLabel: 'Kürzel',
        emptyHint: 'Keine Treffer für die gewählten Lizenzen (oder alle Konten sind inaktiv).',
        isStudent: false
    };
}

function bindLicenseTenantImport(cfg) {
    const toast = cfg.toast || defaultToast;
    const spec = kindSpec(cfg.kind || 'teachers');
    const state = {
        users: [],
        skuLookup: null,
        preview: [],
        families: { a1: true, a3: true, a5: true },
        viewFilter: 'all'
    };

    function selectedFamilies() {
        const out = [];
        if (state.families.a1) out.push('a1');
        if (state.families.a3) out.push('a3');
        if (state.families.a5) out.push('a5');
        return out;
    }

    function activeOnly() {
        const box = cfg.activeOnlyId ? el(cfg.activeOnlyId) : null;
        return !box || box.checked;
    }

    function filterQuery() {
        const inp = cfg.textFilterId ? el(cfg.textFilterId) : null;
        return inp ? inp.value : '';
    }

    function metaFiltersFromUi() {
        const deptEl = cfg.departmentFilterId ? el(cfg.departmentFilterId) : null;
        const officeEl = cfg.officeFilterId ? el(cfg.officeFilterId) : null;
        const jobEl = cfg.jobTitleFilterId ? el(cfg.jobTitleFilterId) : null;
        return {
            department: deptEl ? deptEl.value : '',
            officeLocation: officeEl ? officeEl.value : '',
            jobTitle: jobEl ? jobEl.value : '',
            teacherHintOnly: checked(cfg.teacherMetaHintId, false)
        };
    }

    function mergeOptsFromUi() {
        const overwrite = checked(cfg.overwriteKlasseId, false);
        return normalizeImportMergeOpts({
            matchByNameClass: checked(cfg.matchNameClassId, true),
            matchByName: checked(cfg.matchNameId, true),
            updateName: checked(cfg.updateNameId, true),
            updateKlasse: overwrite ? 'overwrite' : checked(cfg.updateKlasseId, true) ? 'fill' : 'keep',
            updateEmail: checked(cfg.updateEmailId, true),
            selectDiffs: checked(cfg.selectDiffsId, false),
            updateCode: 'keep'
        });
    }

    function rowMatchesViewFilter(row) {
        const f = state.viewFilter || 'all';
        if (f === 'new') return !row.alreadyInList;
        if (f === 'matched') return !!row.alreadyInList;
        if (f === 'review') return row.matchKind === 'name' || (!!row.alreadyInList && !!row.hasDiffs);
        if (f === 'diffs') return !!row.hasDiffs || row.matchKind === 'nameClass' || row.matchKind === 'name';
        return true;
    }

    function visibleRows() {
        const meta = metaFiltersFromUi();
        return state.preview.filter(function (row) {
            return (
                rowMatchesViewFilter(row) &&
                rowMatchesTextFilter(row, filterQuery(), spec.colKey) &&
                rowMatchesMetaFilters(row, meta)
            );
        });
    }

    function fillMetaSelect(selectEl, values, current) {
        if (!selectEl) return;
        const keep = String(current || selectEl.value || '');
        selectEl.replaceChildren();
        const all = document.createElement('option');
        all.value = '';
        all.textContent = 'Alle';
        selectEl.appendChild(all);
        (values || []).forEach(function (v) {
            const opt = document.createElement('option');
            opt.value = v;
            opt.textContent = v;
            selectEl.appendChild(opt);
        });
        if (keep && values.indexOf(keep) >= 0) selectEl.value = keep;
        else selectEl.value = '';
        selectEl.disabled = !(values && values.length);
    }

    function renderMetaFilters() {
        const opts = collectMetaFilterOptions(state.preview);
        fillMetaSelect(cfg.departmentFilterId ? el(cfg.departmentFilterId) : null, opts.departments);
        fillMetaSelect(cfg.officeFilterId ? el(cfg.officeFilterId) : null, opts.offices);
        fillMetaSelect(cfg.jobTitleFilterId ? el(cfg.jobTitleFilterId) : null, opts.jobs);
        const hint = cfg.teacherMetaHintId ? el(cfg.teacherMetaHintId) : null;
        const hintLab = hint && hint.closest ? hint.closest('label') : null;
        if (hint) {
            hint.disabled = !state.preview.length || opts.teacherHintCount === 0;
            if (!opts.teacherHintCount) hint.checked = false;
        }
        if (hintLab) {
            hintLab.title =
                opts.teacherHintCount > 0
                    ? opts.teacherHintCount + ' Konten mit Lehrkraft-Hinweis in Abteilung/Büro/Position'
                    : 'Keine Treffer für typische Lehrkraft-Metadaten';
            hintLab.hidden = !state.preview.length;
        }
        const bar = cfg.metaFilterBarId ? el(cfg.metaFilterBarId) : null;
        if (bar) {
            const hasAny = opts.departments.length || opts.offices.length || opts.jobs.length;
            bar.hidden = !state.preview.length;
            bar.classList.toggle('is-empty', !hasAny);
        }
    }

    function rebuildPreview() {
        const merge = mergeOptsFromUi();
        state.preview = spec.buildPreview(state.users, spec.getExisting(cfg) || [], state.skuLookup, Object.assign({
            activeOnly: activeOnly(),
            guests: false,
            families: selectedFamilies()
        }, merge));
        renderPanel();
    }

    function setVisibleSelected(predicate) {
        visibleRows().forEach(function (r) {
            r.selected = predicate(r);
        });
        renderPanel();
    }

    function syncHeaderCheckbox(visible) {
        const box = cfg.selectAllRowsId ? el(cfg.selectAllRowsId) : null;
        if (!box) return;
        const selectable = visible.filter(function (r) {
            return !!r.email;
        });
        const selectedVis = selectable.filter(function (r) {
            return r.selected;
        });
        box.disabled = !selectable.length;
        if (!selectable.length) {
            box.checked = false;
            box.indeterminate = false;
            return;
        }
        box.checked = selectedVis.length === selectable.length;
        box.indeterminate = selectedVis.length > 0 && selectedVis.length < selectable.length;
    }

    function renderSkuFilters() {
        const host = el(cfg.skuFiltersId);
        if (!host) return;
        host.replaceChildren();
        const fams = [
            { key: 'a1', short: 'A1', label: 'A1 für ' + spec.familyWho },
            { key: 'a3', short: 'A3', label: 'A3 für ' + spec.familyWho },
            { key: 'a5', short: 'A5', label: 'A5 für ' + spec.familyWho }
        ];
        fams.forEach(function (f) {
            const lab = document.createElement('label');
            lab.className = 'sw-lic-seg-item' + (state.families[f.key] ? ' is-on' : '');
            lab.title = f.label;
            const inp = document.createElement('input');
            inp.type = 'checkbox';
            inp.className = 'sr-only';
            inp.checked = !!state.families[f.key];
            inp.setAttribute('aria-label', f.label);
            inp.addEventListener('change', function () {
                state.families[f.key] = inp.checked;
                lab.classList.toggle('is-on', inp.checked);
                rebuildPreview();
            });
            const span = document.createElement('span');
            span.textContent = f.short;
            lab.appendChild(inp);
            lab.appendChild(span);
            host.appendChild(lab);
        });
    }

    function setViewFilter(value) {
        const next = String(value || 'all');
        state.viewFilter = next;
        const viewFilter = cfg.viewFilterId ? el(cfg.viewFilterId) : null;
        if (viewFilter && viewFilter.value !== next) viewFilter.value = next;
        if (state.users.length) renderPanel();
    }

    function renderSelectedCount(selected) {
        const host = cfg.selectedCountId ? el(cfg.selectedCountId) : null;
        if (!host) return;
        host.textContent = selected + ' ausgewählt';
        host.classList.toggle('is-active', selected > 0);
    }

    function renderStats(status, rows, visible, neu, vorh, review, q) {
        if (!status) return;
        if (!state.users.length) {
            status.replaceChildren();
            return;
        }
        const filtered = String(q).trim() || state.viewFilter !== 'all';
        const active = state.viewFilter || 'all';
        const items = [
            {
                view: 'all',
                n: rows.length,
                label: 'gesamt',
                cls: '',
                title: spec.personWord + ' mit gewählter Lizenz – alle anzeigen'
            },
            {
                view: 'new',
                n: neu,
                label: 'neu',
                cls: 'sw-lic-stat--new',
                title: 'Noch nicht in der lokalen Liste'
            },
            {
                view: 'matched',
                n: vorh,
                label: 'zugeordnet',
                cls: 'sw-lic-stat--matched',
                title: 'Bereits in der lokalen Liste gefunden'
            },
            {
                view: 'review',
                n: review,
                label: 'prüfen',
                cls: 'sw-lic-stat--review',
                title: 'Namens-Treffer oder Abweichungen'
            }
        ];
        status.replaceChildren();
        items.forEach(function (item) {
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.dataset.view = item.view;
            btn.className =
                'sw-lic-stat' +
                (item.cls ? ' ' + item.cls : '') +
                (active === item.view ? ' is-active' : '');
            btn.title = item.title;
            btn.setAttribute('aria-pressed', active === item.view ? 'true' : 'false');
            const n = document.createElement('span');
            n.className = 'sw-lic-stat-n';
            n.textContent = String(item.n);
            const l = document.createElement('span');
            l.className = 'sw-lic-stat-l';
            l.textContent = item.label;
            btn.appendChild(n);
            btn.appendChild(l);
            status.appendChild(btn);
        });
        if (filtered) {
            const hint = document.createElement('p');
            hint.className = 'sw-lic-stats-hint muted';
            hint.textContent = visible.length + ' in der aktuellen Ansicht angezeigt';
            status.appendChild(hint);
        }
    }

    function renderPanel() {
        const status = el(cfg.statusId);
        const tbody = el(cfg.tbodyId);
        const applyBtn = el(cfg.applyBtnId);
        const rows = state.preview;
        const q = filterQuery();
        const visible = visibleRows();
        const neu = rows.filter(function (r) {
            return !r.alreadyInList;
        }).length;
        const vorh = rows.length - neu;
        const review = rows.filter(function (r) {
            return r.matchKind === 'name' || (r.alreadyInList && r.hasDiffs);
        }).length;
        const selected = rows.filter(function (r) {
            return r.selected;
        }).length;
        renderStats(status, rows, visible, neu, vorh, review, q);
        renderSelectedCount(selected);
        renderMetaFilters();
        if (!tbody) return;
        tbody.replaceChildren();
        if (!rows.length || !visible.length) {
            const tr = document.createElement('tr');
            const td = document.createElement('td');
            td.colSpan = 6;
            td.style.color = '#6c757d';
            if (!state.users.length) td.textContent = 'Noch nicht eingelesen.';
            else if (!rows.length) td.textContent = spec.emptyHint;
            else td.textContent = 'Keine Treffer für Filter/Suche.';
            tr.appendChild(td);
            tbody.appendChild(tr);
            if (applyBtn) applyBtn.disabled = selected === 0;
            syncHeaderCheckbox(visible);
            return;
        }
        visible.forEach(function (row) {
            const tr = document.createElement('tr');
            if (row.alreadyInList) tr.classList.add('sw-lic-row-exists');
            if (row.matchKind === 'name' || row.hasDiffs) tr.classList.add('sw-lic-row-review');

            const tdChk = document.createElement('td');
            const chk = document.createElement('input');
            chk.type = 'checkbox';
            chk.checked = !!row.selected;
            chk.title = row.alreadyInList
                ? 'Abweichungen zusammenführen / Stammdaten aktualisieren'
                : 'Neu in die Liste übernehmen';
            chk.addEventListener('change', function () {
                row.selected = chk.checked;
                renderPanel();
            });
            tdChk.appendChild(chk);

            const tdEdit = document.createElement('td');
            const editInp = document.createElement('input');
            editInp.type = 'text';
            editInp.className = 'cell-editor';
            editInp.value = row[spec.colKey] || '';
            editInp.maxLength = spec.colKey === 'klasse' ? 16 : 12;
            editInp.setAttribute('aria-label', spec.colLabel);
            editInp.placeholder = spec.colKey === 'klasse' ? 'Klasse' : '';
            editInp.addEventListener('input', function () {
                row[spec.colKey] = editInp.value;
            });
            tdEdit.appendChild(editInp);

            const tdName = document.createElement('td');
            const nameMain = document.createElement('span');
            nameMain.textContent = row.name || '';
            tdName.appendChild(nameMain);
            const metaBits = [row.department, row.officeLocation, row.jobTitle].filter(Boolean);
            if (metaBits.length) {
                const meta = document.createElement('span');
                meta.className = 'sw-lic-meta-hints';
                meta.textContent = metaBits.join(' · ');
                tdName.appendChild(meta);
            }
            if (row.nameDiffers && row.localName) {
                tdName.title = 'Lokal: ' + row.localName;
                tdName.classList.add('sw-lic-cell-diff');
            } else if (metaBits.length) {
                tdName.title = metaBits.join(' · ');
            }

            const tdEmail = document.createElement('td');
            tdEmail.textContent = row.email || '–';
            if (row.emailDiffers && row.localEmail) {
                tdEmail.title = 'Lokal: ' + row.localEmail;
                tdEmail.classList.add('sw-lic-cell-diff');
            }

            const tdLic = document.createElement('td');
            tdLic.innerHTML = '<span class="sw-lic-pill">' + escapeHtml(row.licenseLabel || '') + '</span>';

            const tdSt = document.createElement('td');
            tdSt.innerHTML = matchStatusHtml(row, spec.isStudent);

            tr.appendChild(tdChk);
            tr.appendChild(tdEdit);
            tr.appendChild(tdName);
            tr.appendChild(tdEmail);
            tr.appendChild(tdLic);
            tr.appendChild(tdSt);
            tbody.appendChild(tr);
        });
        if (applyBtn) applyBtn.disabled = selected === 0;
        syncHeaderCheckbox(visible);
    }

    async function runLoad() {
        const btn = el(cfg.btnId);
        const panel = el(cfg.panelId);
        const status = el(cfg.statusId);
        if (btn) {
            btn.disabled = true;
            btn.setAttribute('aria-busy', 'true');
        }
        if (panel) {
            panel.hidden = false;
            try {
                panel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
            } catch {
                /* ignore */
            }
        }
        if (status) {
            status.replaceChildren();
            const loading = document.createElement('p');
            loading.className = 'sw-lic-stats-loading muted';
            loading.style.margin = '0';
            loading.style.gridColumn = '1 / -1';
            loading.textContent = 'Lese Lizenzen und Benutzer aus Microsoft 365 …';
            status.appendChild(loading);
        }
        try {
            const G = graphApi();
            const token = await G.getGraphToken();
            let skuLookup = null;
            if (typeof G.fetchSubscribedSkus === 'function') {
                const sub = await G.fetchSubscribedSkus(token);
                if (sub && sub.ok && typeof G.skuLookupFromSubscribed === 'function') {
                    skuLookup = G.skuLookupFromSubscribed(sub.skus);
                }
            }
            state.skuLookup = skuLookup;
            const skuIds = spec.skuIds();
            let users = [];
            if (typeof G.fetchUsersByAssignedSkuIds === 'function') {
                users = await G.fetchUsersByAssignedSkuIds(token, skuIds, function (n, i, total) {
                    if (status) {
                        status.textContent =
                            'Lese ' + spec.familyWho + ' nach Lizenz … ' + n + ' Konten (Lizenz ' + i + '/' + total + ')';
                    }
                });
            }
            if (!users.length && typeof G.fetchUsersWithAssignedLicenses === 'function') {
                if (status) status.textContent = 'Lese Verzeichnisbenutzer mit Lizenzen …';
                users = await G.fetchUsersWithAssignedLicenses(token, function (n) {
                    if (status) status.textContent = 'Gelesen: ' + n + ' Person(en) …';
                });
            }
            state.users = users;
            rebuildPreview();
            if (!state.preview.length) {
                toast(spec.noneMsg);
            } else {
                toast('Eingelesen: ' + state.preview.length + ' ' + spec.personWord + '.');
            }
        } catch (e) {
            if (status) status.textContent = '';
            toast('Einlesen: ' + (e && e.message ? e.message : e));
        } finally {
            if (btn) {
                btn.disabled = false;
                btn.removeAttribute('aria-busy');
            }
        }
    }

    function closePanel() {
        const panel = el(cfg.panelId);
        if (panel) panel.hidden = true;
    }

    function applySelected() {
        const selected = state.preview.filter(function (r) {
            return r.selected;
        });
        if (!selected.length) {
            toast('Bitte mindestens eine Person auswählen.');
            return;
        }
        const merge = mergeOptsFromUi();
        const result = spec.apply(spec.getExisting(cfg) || [], state.preview, merge);
        if (typeof cfg.onApply === 'function') cfg.onApply(result);
        try {
            const source =
                cfg.btnId === 'tenantBtnImportTeachersFromTenant'
                    ? 'm365-teachers'
                    : cfg.btnId === 'tenantBtnImportStudentsFromTenant'
                      ? 'm365-students'
                      : 'microsoft365';
            localStorage.setItem('ms365-onboarding-source-v1', source);
            localStorage.setItem('ms365-onboarding-import-verified-v1', '1');
            if (window.ms365ActionLog && typeof window.ms365ActionLog.append === 'function') {
                window.ms365ActionLog.append({
                    tool: 'stammdaten',
                    action: 'm365-import',
                    summary:
                        source === 'm365-teachers'
                            ? 'Lehrkräfte aus Microsoft 365 übernommen'
                            : 'Schüler:innen aus Microsoft 365 übernommen',
                    result: 'ok'
                });
            }
            window.dispatchEvent(
                new CustomEvent('ms365-app-local-data-changed', {
                    detail: { source: 'onboarding-m365-import', sourceType: source }
                })
            );
        } catch {
            /* ignore */
        }
        const bits = [];
        if (result.added.length) bits.push(result.added.length + ' neu');
        if (result.updated.length) bits.push(result.updated.length + ' zusammengeführt/aktualisiert');
        toast(
            bits.length
                ? 'Übernommen: ' + bits.join(', ') + (cfg.saveHint ? ' ' + cfg.saveHint : '')
                : 'Keine Änderungen (Auswahl war bereits aktuell).'
        );
        rebuildPreview();
        closePanel();
    }

    const btn = el(cfg.btnId);
    if (btn) btn.addEventListener('click', function () {
        if (cfg.btnId === 'tenantBtnImportTeachersFromTenant' || cfg.btnId === 'tenantBtnImportStudentsFromTenant') {
            try {
                const inputId =
                    cfg.btnId === 'tenantBtnImportStudentsFromTenant'
                        ? 'tenantStudentsImportFile'
                        : 'tenantTeachersImportFile';
                const input = document.getElementById(inputId);
                const drop = input && input.closest('details.ts-list-import-drop');
                if (drop) drop.open = false;
            } catch {
                /* ignore */
            }
        }
        runLoad();
    });
    const applyBtn = el(cfg.applyBtnId);
    if (applyBtn) {
        applyBtn.disabled = true;
        applyBtn.addEventListener('click', applySelected);
    }
    function bindClose(id) {
        const closeBtn = id ? el(id) : null;
        if (closeBtn) closeBtn.addEventListener('click', closePanel);
    }
    bindClose(cfg.closeBtnId);
    bindClose(cfg.closeFooterBtnId);
    const selNew = el(cfg.selectNewBtnId);
    if (selNew) {
        selNew.addEventListener('click', function () {
            setVisibleSelected(function (r) {
                return !r.alreadyInList && !!r.email;
            });
        });
    }
    const selDiffs = cfg.selectDiffsBtnId ? el(cfg.selectDiffsBtnId) : null;
    if (selDiffs) {
        selDiffs.addEventListener('click', function () {
            setVisibleSelected(function (r) {
                return !!r.email && (!!r.hasDiffs || r.matchKind === 'name' || r.matchKind === 'nameClass');
            });
        });
    }
    const selAll = el(cfg.selectAllBtnId);
    if (selAll) {
        selAll.addEventListener('click', function () {
            setVisibleSelected(function (r) {
                return !!r.email;
            });
        });
    }
    const selNone = el(cfg.selectNoneBtnId);
    if (selNone) {
        selNone.addEventListener('click', function () {
            setVisibleSelected(function () {
                return false;
            });
        });
    }
    const headerChk = cfg.selectAllRowsId ? el(cfg.selectAllRowsId) : null;
    if (headerChk) {
        headerChk.addEventListener('change', function () {
            const on = !!headerChk.checked;
            setVisibleSelected(function (r) {
                return on && !!r.email;
            });
        });
    }
    const textFilter = cfg.textFilterId ? el(cfg.textFilterId) : null;
    if (textFilter) {
        textFilter.addEventListener('input', function () {
            if (state.users.length) renderPanel();
        });
    }
    [cfg.departmentFilterId, cfg.officeFilterId, cfg.jobTitleFilterId].forEach(function (id) {
        const box = id ? el(id) : null;
        if (!box) return;
        box.addEventListener('change', function () {
            if (state.users.length) renderPanel();
        });
    });
    const teacherMetaHint = cfg.teacherMetaHintId ? el(cfg.teacherMetaHintId) : null;
    if (teacherMetaHint) {
        teacherMetaHint.addEventListener('change', function () {
            if (state.users.length) renderPanel();
        });
    }
    const activeBox = cfg.activeOnlyId ? el(cfg.activeOnlyId) : null;
    if (activeBox) {
        activeBox.addEventListener('change', function () {
            if (state.users.length) rebuildPreview();
        });
    }
    const mergeOptIds = [
        cfg.matchNameClassId,
        cfg.matchNameId,
        cfg.updateNameId,
        cfg.updateKlasseId,
        cfg.overwriteKlasseId,
        cfg.updateEmailId,
        cfg.selectDiffsId
    ];
    mergeOptIds.forEach(function (id) {
        const box = id ? el(id) : null;
        if (!box) return;
        box.addEventListener('change', function () {
            if (state.users.length) rebuildPreview();
        });
    });
    const viewFilter = cfg.viewFilterId ? el(cfg.viewFilterId) : null;
    if (viewFilter) {
        viewFilter.addEventListener('change', function () {
            setViewFilter(viewFilter.value || 'all');
        });
    }
    const statusHost = cfg.statusId ? el(cfg.statusId) : null;
    if (statusHost) {
        statusHost.addEventListener('click', function (ev) {
            const btn = ev.target && ev.target.closest ? ev.target.closest('button.sw-lic-stat[data-view]') : null;
            if (!btn || !statusHost.contains(btn)) return;
            setViewFilter(btn.getAttribute('data-view') || 'all');
        });
    }
    renderSkuFilters();
    syncHeaderCheckbox([]);
}

function teachersToLines(rows) {
    return (rows || [])
        .map(function (x) {
            return (
                String(x.code || '').trim().toUpperCase() +
                ';' +
                normStr(x.name || '') +
                ';' +
                String(x.email || '').trim().toLowerCase()
            ).trim();
        })
        .filter(Boolean)
        .join('\n');
}

function studentsToLines(rows) {
    return (rows || [])
        .map(function (x) {
            const base =
                normStr(x.klasse || '') +
                ';' +
                normStr(x.name || '') +
                ';' +
                String(x.email || '').trim().toLowerCase();
            const pairs = Array.isArray(x.parentPairs) ? x.parentPairs : [];
            if (!pairs.length) return base.trim();
            const extra = pairs
                .map(function (p) {
                    return normStr(p && p.name) + ';' + String((p && p.email) || '').trim().toLowerCase();
                })
                .join(';');
            return (base + ';' + extra).trim();
        })
        .filter(function (s) {
            return normStr(s.replace(/;/g, ''));
        })
        .join('\n');
}

function patchDirectoryMatches(matches) {
    if (!matches || !Object.keys(matches).length) return;
    try {
        if (window.ms365AppDataV2 && typeof window.ms365AppDataV2.patchSetup === 'function') {
            window.ms365AppDataV2.patchSetup({ directoryMatchByEmail: matches });
        }
    } catch {
        // ignore
    }
}

function applyToTextarea(textareaId, result) {
    const ta = el(textareaId);
    if (!ta) return;
    if (result.students) ta.value = studentsToLines(result.students);
    else ta.value = teachersToLines(result.teachers);
    ta.dispatchEvent(new Event('input', { bubbles: true }));
    patchDirectoryMatches(result.directoryMatches);
}

function autoBind() {
    if (el('swBtnImportTeachersFromTenant')) {
        bindTeacherTenantImport({
            btnId: 'swBtnImportTeachersFromTenant',
            panelId: 'swTeacherTenantImportPanel',
            statusId: 'swTeacherTenantImportStatus',
            skuFiltersId: 'swTeacherTenantImportSkuFilters',
            tbodyId: 'swTeacherTenantImportBody',
            applyBtnId: 'swBtnTeacherTenantApply',
            closeBtnId: 'swBtnTeacherTenantClose',
            closeFooterBtnId: 'swBtnTeacherTenantCloseFooter',
            selectNewBtnId: 'swBtnTeacherTenantSelectNew',
            selectDiffsBtnId: 'swBtnTeacherTenantSelectDiffs',
            selectAllBtnId: 'swBtnTeacherTenantSelectAll',
            selectNoneBtnId: 'swBtnTeacherTenantSelectNone',
            selectAllRowsId: 'swTeacherTenantSelectAllRows',
            textFilterId: 'swTeacherTenantImportTextFilter',
            activeOnlyId: 'swTeacherTenantImportActiveOnly',
            matchNameId: 'swTeacherTenantMatchName',
            updateNameId: 'swTeacherTenantUpdateName',
            updateEmailId: 'swTeacherTenantUpdateEmail',
            selectDiffsId: 'swTeacherTenantSelectDiffsOpt',
            viewFilterId: 'swTeacherTenantViewFilter',
            getExistingTeachers: function () {
                const ta = el('swTeachersLines');
                if (!ta || typeof window.ms365TenantSettingsParseTeachersLines !== 'function') return [];
                return window.ms365TenantSettingsParseTeachersLines(ta.value);
            },
            onApply: function (result) {
                applyToTextarea('swTeachersLines', result);
            },
            saveHint: 'Bitte noch „Lehrerliste speichern“ wählen.'
        });
    }
    if (el('tenantBtnImportTeachersFromTenant')) {
        bindTeacherTenantImport({
            btnId: 'tenantBtnImportTeachersFromTenant',
            panelId: 'tenantTeacherTenantImportPanel',
            statusId: 'tenantTeacherTenantImportStatus',
            skuFiltersId: 'tenantTeacherTenantImportSkuFilters',
            tbodyId: 'tenantTeacherTenantImportBody',
            applyBtnId: 'tenantBtnTeacherTenantApply',
            closeBtnId: 'tenantBtnTeacherTenantClose',
            closeFooterBtnId: 'tenantBtnTeacherTenantCloseFooter',
            selectNewBtnId: 'tenantBtnTeacherTenantSelectNew',
            selectDiffsBtnId: 'tenantBtnTeacherTenantSelectDiffs',
            selectAllBtnId: 'tenantBtnTeacherTenantSelectAll',
            selectNoneBtnId: 'tenantBtnTeacherTenantSelectNone',
            selectAllRowsId: 'tenantTeacherTenantSelectAllRows',
            textFilterId: 'tenantTeacherTenantImportTextFilter',
            activeOnlyId: 'tenantTeacherTenantImportActiveOnly',
            matchNameId: 'tenantTeacherTenantMatchName',
            updateNameId: 'tenantTeacherTenantUpdateName',
            updateEmailId: 'tenantTeacherTenantUpdateEmail',
            selectDiffsId: 'tenantTeacherTenantSelectDiffsOpt',
            viewFilterId: 'tenantTeacherTenantViewFilter',
            selectedCountId: 'tenantTeacherTenantSelectedCount',
            metaFilterBarId: 'tenantTeacherTenantMetaFilters',
            departmentFilterId: 'tenantTeacherTenantDepartmentFilter',
            officeFilterId: 'tenantTeacherTenantOfficeFilter',
            jobTitleFilterId: 'tenantTeacherTenantJobTitleFilter',
            teacherMetaHintId: 'tenantTeacherTenantTeacherMetaHint',
            getExistingTeachers: function () {
                const ta = el('tenantTeachersLines');
                if (!ta || typeof window.ms365TenantSettingsParseTeachersLines !== 'function') return [];
                return window.ms365TenantSettingsParseTeachersLines(ta.value);
            },
            onApply: function (result) {
                let prev = [];
                const ta = el('tenantTeachersLines');
                if (ta && typeof window.ms365TenantSettingsParseTeachersLines === 'function') {
                    prev = window.ms365TenantSettingsParseTeachersLines(ta.value);
                }
                applyToTextarea('tenantTeachersLines', result);
                if (typeof window.ms365TenantTeachersAfterListChange === 'function') {
                    window.ms365TenantTeachersAfterListChange(prev);
                }
            }
        });
    }
    if (el('swBtnImportStudentsFromTenant')) {
        bindStudentTenantImport({
            btnId: 'swBtnImportStudentsFromTenant',
            panelId: 'swStudentTenantImportPanel',
            statusId: 'swStudentTenantImportStatus',
            skuFiltersId: 'swStudentTenantImportSkuFilters',
            tbodyId: 'swStudentTenantImportBody',
            applyBtnId: 'swBtnStudentTenantApply',
            closeBtnId: 'swBtnStudentTenantClose',
            closeFooterBtnId: 'swBtnStudentTenantCloseFooter',
            selectNewBtnId: 'swBtnStudentTenantSelectNew',
            selectDiffsBtnId: 'swBtnStudentTenantSelectDiffs',
            selectAllBtnId: 'swBtnStudentTenantSelectAll',
            selectNoneBtnId: 'swBtnStudentTenantSelectNone',
            selectAllRowsId: 'swStudentTenantSelectAllRows',
            textFilterId: 'swStudentTenantImportTextFilter',
            activeOnlyId: 'swStudentTenantImportActiveOnly',
            matchNameClassId: 'swStudentTenantMatchNameClass',
            matchNameId: 'swStudentTenantMatchName',
            updateNameId: 'swStudentTenantUpdateName',
            updateKlasseId: 'swStudentTenantUpdateKlasse',
            overwriteKlasseId: 'swStudentTenantOverwriteKlasse',
            updateEmailId: 'swStudentTenantUpdateEmail',
            selectDiffsId: 'swStudentTenantSelectDiffsOpt',
            viewFilterId: 'swStudentTenantViewFilter',
            getExistingStudents: function () {
                const ta = el('swStudentsLines');
                if (!ta || typeof window.ms365TenantSettingsParseStudentsLines !== 'function') return [];
                return window.ms365TenantSettingsParseStudentsLines(ta.value);
            },
            onApply: function (result) {
                let prev = [];
                const ta = el('swStudentsLines');
                if (ta && typeof window.ms365TenantSettingsParseStudentsLines === 'function') {
                    prev = window.ms365TenantSettingsParseStudentsLines(ta.value);
                }
                applyToTextarea('swStudentsLines', result);
                if (typeof window.ms365TenantStudentsAfterListChange === 'function') {
                    window.ms365TenantStudentsAfterListChange(prev);
                }
            },
            saveHint: 'Bitte noch „Schülerliste speichern“ wählen.'
        });
    }
    if (el('tenantBtnImportStudentsFromTenant')) {
        bindStudentTenantImport({
            btnId: 'tenantBtnImportStudentsFromTenant',
            panelId: 'tenantStudentTenantImportPanel',
            statusId: 'tenantStudentTenantImportStatus',
            skuFiltersId: 'tenantStudentTenantImportSkuFilters',
            tbodyId: 'tenantStudentTenantImportBody',
            applyBtnId: 'tenantBtnStudentTenantApply',
            closeBtnId: 'tenantBtnStudentTenantClose',
            closeFooterBtnId: 'tenantBtnStudentTenantCloseFooter',
            selectNewBtnId: 'tenantBtnStudentTenantSelectNew',
            selectDiffsBtnId: 'tenantBtnStudentTenantSelectDiffs',
            selectAllBtnId: 'tenantBtnStudentTenantSelectAll',
            selectNoneBtnId: 'tenantBtnStudentTenantSelectNone',
            selectAllRowsId: 'tenantStudentTenantSelectAllRows',
            textFilterId: 'tenantStudentTenantImportTextFilter',
            activeOnlyId: 'tenantStudentTenantImportActiveOnly',
            matchNameClassId: 'tenantStudentTenantMatchNameClass',
            matchNameId: 'tenantStudentTenantMatchName',
            updateNameId: 'tenantStudentTenantUpdateName',
            updateKlasseId: 'tenantStudentTenantUpdateKlasse',
            overwriteKlasseId: 'tenantStudentTenantOverwriteKlasse',
            updateEmailId: 'tenantStudentTenantUpdateEmail',
            selectDiffsId: 'tenantStudentTenantSelectDiffsOpt',
            viewFilterId: 'tenantStudentTenantViewFilter',
            selectedCountId: 'tenantStudentTenantSelectedCount',
            metaFilterBarId: 'tenantStudentTenantMetaFilters',
            departmentFilterId: 'tenantStudentTenantDepartmentFilter',
            officeFilterId: 'tenantStudentTenantOfficeFilter',
            jobTitleFilterId: 'tenantStudentTenantJobTitleFilter',
            getExistingStudents: function () {
                const ta = el('tenantStudentsLines');
                if (!ta || typeof window.ms365TenantSettingsParseStudentsLines !== 'function') return [];
                return window.ms365TenantSettingsParseStudentsLines(ta.value);
            },
            onApply: function (result) {
                let prev = [];
                const ta = el('tenantStudentsLines');
                if (ta && typeof window.ms365TenantSettingsParseStudentsLines === 'function') {
                    prev = window.ms365TenantSettingsParseStudentsLines(ta.value);
                }
                applyToTextarea('tenantStudentsLines', result);
                if (typeof window.ms365TenantStudentsAfterListChange === 'function') {
                    window.ms365TenantStudentsAfterListChange(prev);
                }
            }
        });
    }
}

if (typeof window !== 'undefined') {
    window.ms365TeacherTenantImport = {
        bindTeacherTenantImport,
        bindStudentTenantImport,
        rowMatchesTextFilter
    };
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', autoBind);
    } else {
        autoBind();
    }
}

/**
 * Stammdaten › Eltern – abgeleitete Sicht auf Schüler.parentPairs.
 * @param {Record<string, any>} ctx
 */
import {
    deriveGuardianRegisterRows,
    filterGuardianRegisterRows,
    guardianRegisterToCsvLines,
    guardianRegisterToAoa,
    parseGuardianRegisterImportText,
    mergeGuardianImportIntoStudents,
    patchGuardianOnStudents,
    removeGuardianFromStudents
} from './guardians-register-logic.js';
import { presentValue } from './tenant-workbench-chrome.js';
import { downloadXlsxTemplate } from './tenant-settings-ui-utils-spreadsheet.js';

const VIEW_KEY = 'ms365-stammdaten-eltern-view-v1';

function readView() {
    try {
        const v = localStorage.getItem(VIEW_KEY);
        return v === 'klassen' ? 'klassen' : 'liste';
    } catch {
        return 'liste';
    }
}

function writeView(mode) {
    try {
        localStorage.setItem(VIEW_KEY, mode === 'klassen' ? 'klassen' : 'liste');
    } catch {
        /* ignore */
    }
}

function downloadText(filename, text, mime) {
    const blob = new Blob(['\ufeff' + String(text || '')], {
        type: mime || 'text/csv;charset=utf-8'
    });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename || 'Elternliste.csv';
    a.click();
    setTimeout(function () {
        try {
            URL.revokeObjectURL(a.href);
        } catch {
            /* ignore */
        }
    }, 1500);
}

function safeClassFilePart(code) {
    return String(code || 'Klasse')
        .replace(/[^\w\-äöüÄÖÜß.+]+/gi, '_')
        .replace(/^_+|_+$/g, '')
        .slice(0, 40) || 'Klasse';
}

export function installTenantElternPanel(ctx) {
    ctx.elternViewMode = readView();
    ctx.elternFilterQ = '';
    ctx.elternFilterKlasse = '';

    ctx.getElternRegisterRows = function getElternRegisterRows() {
        const students =
            typeof ctx.getStudentsFromTextarea === 'function' ? ctx.getStudentsFromTextarea() : [];
        return deriveGuardianRegisterRows(students);
    };

    ctx.getElternFilteredRows = function getElternFilteredRows(extra) {
        const f = Object.assign(
            {
                q: ctx.elternFilterQ,
                klasse: ctx.elternFilterKlasse
            },
            extra && typeof extra === 'object' ? extra : {}
        );
        return filterGuardianRegisterRows(ctx.getElternRegisterRows(), f);
    };

    ctx.getElternListFilter = function getElternListFilter() {
        const rows = ctx.getElternFilteredRows();
        return {
            q: ctx.elternFilterQ || '',
            klasse: ctx.elternFilterKlasse || '',
            emails: new Set(
                rows.map(function (r) {
                    return String(r.email || '')
                        .trim()
                        .toLowerCase();
                })
            )
        };
    };

    ctx.refreshElternLinkedViews = function refreshElternLinkedViews() {
        if (ctx.elternDualRef && typeof ctx.elternDualRef.refresh === 'function') {
            ctx.elternDualRef.refresh();
        }
    };

    ctx.persistStudentsFromEltern = function persistStudentsFromEltern(students) {
        if (typeof ctx.setStudentsTextareaFromRows === 'function') {
            ctx.setStudentsTextareaFromRows(students);
        } else if (ctx.taStudents) {
            const lines =
                typeof ctx.studentsToLines === 'function'
                    ? ctx.studentsToLines(students)
                    : '';
            ctx.taStudents.value = lines;
        }
        if (typeof ctx.renderStudentsTableFromTextarea === 'function') {
            ctx.renderStudentsTableFromTextarea();
        }
        ctx.renderElternPanel();
        if (typeof ctx.scheduleAutoSave === 'function') ctx.scheduleAutoSave();
    };

    ctx.fillElternClassFilter = function fillElternClassFilter() {
        const sel = document.getElementById('tenantElternClassFilter');
        if (!sel) return;
        const prev = ctx.elternFilterKlasse || '';
        const rows = ctx.getElternRegisterRows();
        const codes = new Set();
        rows.forEach(function (r) {
            (r.classCodes || []).forEach(function (c) {
                if (c) codes.add(c);
            });
        });
        const sorted = Array.from(codes).sort(function (a, b) {
            return a.localeCompare(b, 'de', { numeric: true });
        });
        sel.replaceChildren();
        const opt0 = document.createElement('option');
        opt0.value = '';
        opt0.textContent = 'Alle Klassen';
        sel.appendChild(opt0);
        sorted.forEach(function (c) {
            const o = document.createElement('option');
            o.value = c;
            o.textContent = c;
            if (c === prev) o.selected = true;
            sel.appendChild(o);
        });
        ctx.fillElternExportClassMenu(sorted);
    };

    ctx.fillElternExportClassMenu = function fillElternExportClassMenu(codes) {
        const menu = document.getElementById('tenantElternExportClassMenu');
        if (!menu) return;
        const list =
            Array.isArray(codes) && codes.length
                ? codes
                : (function () {
                      const set = new Set();
                      ctx.getElternRegisterRows().forEach(function (r) {
                          (r.classCodes || []).forEach(function (c) {
                              if (c) set.add(c);
                          });
                      });
                      return Array.from(set).sort(function (a, b) {
                          return a.localeCompare(b, 'de', { numeric: true });
                      });
                  })();
        menu.replaceChildren();
        if (!list.length) {
            const empty = document.createElement('p');
            empty.className = 'muted ts-list-import-drop__hint';
            empty.textContent = 'Noch keine Klassen mit Eltern.';
            menu.appendChild(empty);
            return;
        }
        list.forEach(function (code) {
            const row = document.createElement('div');
            row.className = 'ts-eltern-export-class-row';
            const label = document.createElement('span');
            label.className = 'ts-eltern-export-class-row__label';
            label.textContent = 'Klasse ' + code;
            const btnCsv = document.createElement('button');
            btnCsv.type = 'button';
            btnCsv.className = 'ts-register-save-link';
            btnCsv.setAttribute('role', 'menuitem');
            btnCsv.title = 'Eltern der Klasse ' + code + ' als CSV';
            btnCsv.innerHTML = '<i class="bi bi-filetype-csv" aria-hidden="true"></i>CSV';
            btnCsv.addEventListener('click', function () {
                ctx.exportElternCsv({ klasse: code });
            });
            const btnXlsx = document.createElement('button');
            btnXlsx.type = 'button';
            btnXlsx.className = 'ts-register-save-link';
            btnXlsx.setAttribute('role', 'menuitem');
            btnXlsx.title = 'Eltern der Klasse ' + code + ' als Excel';
            btnXlsx.innerHTML = '<i class="bi bi-file-earmark-excel" aria-hidden="true"></i>Excel';
            btnXlsx.addEventListener('click', function () {
                ctx.exportElternXlsx({ klasse: code });
            });
            row.append(label, btnCsv, btnXlsx);
            menu.appendChild(row);
        });
    };

    ctx.renderElternPanel = function renderElternPanel() {
        const tbody = document.getElementById('tenantElternTableBody');
        const klassenMount = document.getElementById('tenantElternKlassenMount');
        const listeWrap = document.getElementById('tenantElternListeWrap');
        const klassenWrap = document.getElementById('tenantElternKlassenWrap');
        const btnListe = document.getElementById('tenantElternViewListe');
        const btnKlassen = document.getElementById('tenantElternViewKlassen');
        if (!tbody && !klassenMount) return;

        ctx.fillElternClassFilter();
        const mode = ctx.elternViewMode === 'klassen' ? 'klassen' : 'liste';
        if (btnListe) btnListe.classList.toggle('is-active', mode === 'liste');
        if (btnKlassen) btnKlassen.classList.toggle('is-active', mode === 'klassen');
        if (listeWrap) listeWrap.hidden = mode !== 'liste';
        if (klassenWrap) klassenWrap.hidden = mode !== 'klassen';

        const all = ctx.getElternFilteredRows();
        const summary = document.getElementById('tenantElternSummary');
        if (summary) {
            summary.textContent =
                all.length +
                ' Elternteil' +
                (all.length === 1 ? '' : 'e') +
                (ctx.elternFilterKlasse ? ' · Klasse ' + ctx.elternFilterKlasse : '') +
                (ctx.elternFilterQ ? ' · Suche' : '');
        }

        function bindRowActions(tr, row) {
            const tdAction = document.createElement('td');
            tdAction.className = 'action-cell';
            if (
                typeof ctx.openStammdatenPersonDrawer === 'function' &&
                row.email &&
                row.email.indexOf('@') !== -1
            ) {
                const btnOpen =
                    typeof ctx.createPersonOpenButton === 'function'
                        ? ctx.createPersonOpenButton({ title: 'Elternteil in Microsoft 365' })
                        : null;
                if (btnOpen) {
                    btnOpen.addEventListener('click', function () {
                        void ctx.openStammdatenPersonDrawer(
                            { name: row.name, email: row.email },
                            {
                                role: 'Eltern',
                                sourceLabel: 'Stammdaten › Eltern › ' + (row.name || row.email)
                            }
                        );
                    });
                    tdAction.appendChild(btnOpen);
                }
            }
            const btnDel = document.createElement('button');
            btnDel.type = 'button';
            btnDel.className = 'mini-btn';
            btnDel.textContent = '✕';
            btnDel.title = 'Elternteil von allen verknüpften Schüler:innen entfernen';
            btnDel.addEventListener('click', async function () {
                const ok =
                    typeof ctx.dlgConfirm === 'function'
                        ? await ctx.dlgConfirm(
                              '„' +
                                  (row.name || row.email) +
                                  '“ von allen verknüpften Schüler:innen entfernen?',
                              { title: 'Eltern entfernen' }
                          )
                        : window.confirm('Elternteil entfernen?');
                if (!ok) return;
                const students =
                    typeof ctx.getStudentsFromTextarea === 'function'
                        ? ctx.getStudentsFromTextarea()
                        : [];
                ctx.persistStudentsFromEltern(removeGuardianFromStudents(students, row.email));
                if (typeof ctx.setSummary === 'function') {
                    ctx.setSummary('Elternteil entfernt.', 'ok');
                }
            });
            tdAction.appendChild(btnDel);
            tr.appendChild(tdAction);
        }

        function appendEditableCells(tr, row) {
            const tdName = document.createElement('td');
            tdName.textContent = row.name || '';
            tdName.title = 'Doppelklick: Name bearbeiten';
            tdName.addEventListener('dblclick', function () {
                if (typeof ctx.startCellEdit !== 'function') return;
                ctx.startCellEdit(tdName, row.name, function (next, meta) {
                    if (meta && meta.cancelled) return;
                    const students = ctx.getStudentsFromTextarea();
                    ctx.persistStudentsFromEltern(
                        patchGuardianOnStudents(students, row.email, { name: next })
                    );
                });
            });
            if (
                typeof ctx.openStammdatenPersonDrawer === 'function' &&
                row.email &&
                row.email.indexOf('@') !== -1
            ) {
                tdName.style.cursor = 'pointer';
                tdName.addEventListener('click', function (ev) {
                    if (ev.detail > 1) return;
                    void ctx.openStammdatenPersonDrawer(
                        { name: row.name, email: row.email },
                        {
                            role: 'Eltern',
                            sourceLabel: 'Stammdaten › Eltern › ' + (row.name || row.email)
                        }
                    );
                });
            }

            const tdEmail = document.createElement('td');
            tdEmail.textContent = row.email || '';
            tdEmail.title = 'Doppelklick: E-Mail bearbeiten';
            tdEmail.addEventListener('dblclick', function () {
                if (typeof ctx.startCellEdit !== 'function') return;
                ctx.startCellEdit(tdEmail, row.email, function (next, meta) {
                    if (meta && meta.cancelled) return;
                    const students = ctx.getStudentsFromTextarea();
                    ctx.persistStudentsFromEltern(
                        patchGuardianOnStudents(students, row.email, { email: next })
                    );
                });
            });

            const tdPhone = document.createElement('td');
            tdPhone.textContent = row.phone || '';
            tdPhone.title = 'Doppelklick: Telefon bearbeiten';
            tdPhone.addEventListener('dblclick', function () {
                if (typeof ctx.startCellEdit !== 'function') return;
                ctx.startCellEdit(tdPhone, row.phone, function (next, meta) {
                    if (meta && meta.cancelled) return;
                    const students = ctx.getStudentsFromTextarea();
                    ctx.persistStudentsFromEltern(
                        patchGuardianOnStudents(students, row.email, { phone: next })
                    );
                });
            });

            const tdKids = document.createElement('td');
            tdKids.textContent = (row.children || [])
                .map(function (c) {
                    return presentValue(c.name) || presentValue(c.email) || '—';
                })
                .join(', ');

            const tdClasses = document.createElement('td');
            tdClasses.textContent = (row.classCodes || []).join(', ');

            tr.append(tdName, tdEmail, tdPhone, tdKids, tdClasses);
        }

        if (tbody && mode === 'liste') {
            tbody.replaceChildren();
            if (!all.length) {
                const tr = document.createElement('tr');
                const td = document.createElement('td');
                td.colSpan = 6;
                td.className = 'muted';
                td.textContent =
                    'Noch keine Eltern – über die Schülerliste importieren oder unten CSV einspielen.';
                tr.appendChild(td);
                tbody.appendChild(tr);
            } else {
                all.forEach(function (row) {
                    const tr = document.createElement('tr');
                    appendEditableCells(tr, row);
                    bindRowActions(tr, row);
                    tbody.appendChild(tr);
                });
            }
        }

        if (klassenMount && mode === 'klassen') {
            klassenMount.replaceChildren();
            /** @type {Map<string, typeof all>} */
            const byClass = new Map();
            all.forEach(function (row) {
                const codes = row.classCodes && row.classCodes.length ? row.classCodes : ['—'];
                codes.forEach(function (code) {
                    if (ctx.elternFilterKlasse && code !== ctx.elternFilterKlasse) return;
                    if (!byClass.has(code)) byClass.set(code, []);
                    byClass.get(code).push(row);
                });
            });
            const keys = Array.from(byClass.keys()).sort(function (a, b) {
                if (a === '—') return 1;
                if (b === '—') return -1;
                return a.localeCompare(b, 'de', { numeric: true });
            });
            if (!keys.length) {
                const p = document.createElement('p');
                p.className = 'muted';
                p.textContent = 'Noch keine Eltern nach Klassen.';
                klassenMount.appendChild(p);
            } else {
                keys.forEach(function (code) {
                    const block = document.createElement('section');
                    block.className = 'ts-eltern-class-block';
                    const h = document.createElement('h3');
                    h.className = 'ts-eltern-class-block__title';
                    h.textContent = code === '—' ? 'Ohne Klassenbezug' : 'Klasse ' + code;
                    block.appendChild(h);
                    const table = document.createElement('table');
                    table.className = 'teachers-table';
                    table.innerHTML =
                        '<thead><tr><th>Name</th><th>E-Mail</th><th>Telefon</th><th>Kind(er)</th><th>Klasse(n)</th><th class="action-cell"></th></tr></thead>';
                    const body = document.createElement('tbody');
                    (byClass.get(code) || []).forEach(function (row) {
                        const tr = document.createElement('tr');
                        appendEditableCells(tr, row);
                        bindRowActions(tr, row);
                        body.appendChild(tr);
                    });
                    table.appendChild(body);
                    block.appendChild(table);
                    if (code !== '—') {
                        const foot = document.createElement('div');
                        foot.className = 'ts-eltern-class-block__foot';
                        const footLabel = document.createElement('span');
                        footLabel.className = 'muted ts-eltern-class-block__foot-label';
                        footLabel.textContent = 'Klasse ' + code + ' exportieren';
                        const exports = document.createElement('div');
                        exports.className = 'ts-eltern-class-block__export';
                        const btnCsv = document.createElement('button');
                        btnCsv.type = 'button';
                        btnCsv.className = 'mini-btn';
                        btnCsv.title = 'Klasse ' + code + ' als CSV';
                        btnCsv.innerHTML = '<i class="bi bi-filetype-csv" aria-hidden="true"></i> CSV';
                        btnCsv.addEventListener('click', function () {
                            ctx.exportElternCsv({ klasse: code, q: '' });
                        });
                        const btnXlsx = document.createElement('button');
                        btnXlsx.type = 'button';
                        btnXlsx.className = 'mini-btn';
                        btnXlsx.title = 'Klasse ' + code + ' als Excel';
                        btnXlsx.innerHTML =
                            '<i class="bi bi-file-earmark-excel" aria-hidden="true"></i> Excel';
                        btnXlsx.addEventListener('click', function () {
                            ctx.exportElternXlsx({ klasse: code, q: '' });
                        });
                        exports.append(btnCsv, btnXlsx);
                        foot.append(footLabel, exports);
                        block.appendChild(foot);
                    }
                    klassenMount.appendChild(block);
                });
            }
        }
    };

    ctx.exportElternCsv = function exportElternCsv(extra) {
        const f = Object.assign(
            {
                q: ctx.elternFilterQ,
                klasse: ctx.elternFilterKlasse
            },
            extra && typeof extra === 'object' ? extra : {}
        );
        const rows = filterGuardianRegisterRows(ctx.getElternRegisterRows(), f);
        const part = f.klasse ? 'Klasse-' + safeClassFilePart(f.klasse) : 'Elternliste';
        downloadText(part + '.csv', guardianRegisterToCsvLines(rows));
        if (typeof ctx.setSummary === 'function') {
            ctx.setSummary(
                rows.length +
                    ' Elternzeile(n) als CSV' +
                    (f.klasse ? ' · Klasse ' + f.klasse : '') +
                    '.',
                'ok'
            );
        }
    };

    ctx.exportElternXlsx = function exportElternXlsx(extra) {
        const f = Object.assign(
            {
                q: ctx.elternFilterQ,
                klasse: ctx.elternFilterKlasse
            },
            extra && typeof extra === 'object' ? extra : {}
        );
        const rows = filterGuardianRegisterRows(ctx.getElternRegisterRows(), f);
        const part = f.klasse ? 'Klasse-' + safeClassFilePart(f.klasse) : 'Elternliste';
        const ok = downloadXlsxTemplate(part + '.xlsx', guardianRegisterToAoa(rows), 'Eltern');
        if (typeof ctx.setSummary === 'function') {
            ctx.setSummary(
                ok
                    ? rows.length +
                          ' Elternzeile(n) als Excel' +
                          (f.klasse ? ' · Klasse ' + f.klasse : '') +
                          '.'
                    : 'Excel-Export nicht möglich – Seite neu laden.',
                ok ? 'ok' : 'warn'
            );
        }
    };

    ctx.importElternText = function importElternText(text) {
        const imports = parseGuardianRegisterImportText(text);
        if (!imports.length) {
            if (typeof ctx.setSummary === 'function') {
                ctx.setSummary('Keine gültigen Elternzeilen erkannt.', 'warn');
            }
            return;
        }
        const students =
            typeof ctx.getStudentsFromTextarea === 'function' ? ctx.getStudentsFromTextarea() : [];
        const result = mergeGuardianImportIntoStudents(students, imports);
        ctx.persistStudentsFromEltern(result.students);
        if (typeof ctx.setSummary === 'function') {
            ctx.setSummary(
                'Eltern-Import: ' +
                    result.linked +
                    ' verknüpft' +
                    (result.unmatched ? ', ' + result.unmatched + ' ohne passendes Kind' : '') +
                    '.',
                result.linked ? 'ok' : 'warn'
            );
        }
    };

    function bindOnce() {
        const root = document.getElementById('panelMainEltern');
        if (!root || root.dataset.elternBound === '1') return;
        root.dataset.elternBound = '1';

        document.getElementById('tenantElternViewListe')?.addEventListener('click', function () {
            ctx.elternViewMode = 'liste';
            writeView('liste');
            ctx.renderElternPanel();
        });
        document.getElementById('tenantElternViewKlassen')?.addEventListener('click', function () {
            ctx.elternViewMode = 'klassen';
            writeView('klassen');
            ctx.renderElternPanel();
        });
        document.getElementById('tenantElternSearch')?.addEventListener('input', function (ev) {
            ctx.elternFilterQ = String((ev.target && ev.target.value) || '');
            ctx.renderElternPanel();
            ctx.refreshElternLinkedViews();
        });
        document.getElementById('tenantElternClassFilter')?.addEventListener('change', function (ev) {
            ctx.elternFilterKlasse = String((ev.target && ev.target.value) || '');
            ctx.renderElternPanel();
            ctx.refreshElternLinkedViews();
        });
        document.getElementById('tenantElternExportCsv')?.addEventListener('click', function () {
            ctx.exportElternCsv();
        });
        document.getElementById('tenantElternExportXlsx')?.addEventListener('click', function () {
            ctx.exportElternXlsx();
        });
        const file = document.getElementById('tenantElternImportFile');
        if (file) {
            file.addEventListener('change', async function () {
                const f = file.files && file.files[0];
                file.value = '';
                if (!f) return;
                try {
                    const text = await f.text();
                    ctx.importElternText(text);
                } catch (e) {
                    if (typeof ctx.setSummary === 'function') {
                        ctx.setSummary(
                            'Import: ' + (e && e.message ? e.message : String(e)),
                            'warn'
                        );
                    }
                }
            });
        }
        document.getElementById('tabMainEltern')?.addEventListener('click', function () {
            ctx.renderElternPanel();
        });
    }

    bindOnce();
}

export default { installTenantElternPanel };

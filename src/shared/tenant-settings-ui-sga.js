/**
 * tenant-settings-ui-sga.js
 * @param {Record<string, any>} ctx
 */
import {
    bindOccupancyEdit,
    collapseActionCell,
    editTableRow,
    markEmptyOccupancy,
    presentValue
} from './tenant-workbench-chrome.js';

export function installTenantSgaPanel(ctx) {
        ctx.sgaToLines = function sgaToLines(rows) {
            return (rows || [])
                .map((x) => {
                    const scope =
                        x.scope === 'teacher'
                            ? 'Lehrer'
                            : x.scope === 'student'
                              ? 'Schueler'
                              : x.scope === 'external'
                                ? 'Extern'
                                : '';
                    return `${scope};${ctx.normStr(x.name || '')};${ctx.normStr(x.email || '').toLowerCase()}`.trim();
                })
                .filter(Boolean)
                .join('\n');
        }

        ctx.getSgaFromTextarea = function getSgaFromTextarea() {
            return typeof ctx.parseLinesToSga === 'function' ? ctx.parseLinesToSga(ctx.taSga ? ctx.taSga.value : '') : [];
        }

        ctx.setSgaTextareaFromRows = function setSgaTextareaFromRows(rows) {
            if (!ctx.taSga) return;
            ctx.taSga.value = ctx.sgaToLines(rows);
        }

        /** @type {{ scope: string, name: string, email: string }[]} */
        ctx.sgaBoardOverflowRows = [];

        ctx.sgaScopeLabel = function sgaScopeLabel(scope) {
            if (typeof window.ms365TenantSettingsSgaScopeLabel === 'function') {
                return window.ms365TenantSettingsSgaScopeLabel(scope);
            }
            if (scope === 'teacher') return 'Lehrervertretung';
            if (scope === 'student') return 'Schülervertretung';
            if (scope === 'external') return 'Elternvertretung';
            return scope || '—';
        }

        ctx.sgaScopeOptions = function sgaScopeOptions() {
            return [
                { value: 'teacher', label: ctx.sgaScopeLabel('teacher') },
                { value: 'student', label: ctx.sgaScopeLabel('student') },
                { value: 'external', label: ctx.sgaScopeLabel('external') }
            ];
        }

        ctx.parentPickLabel = function parentPickLabel(row) {
            const name = presentValue(row && row.name);
            const em = presentValue(row && row.email);
            const child = presentValue(row && row.childName);
            if (name && child) return name + ' (Kind: ' + child + ')' + (em ? ' · ' + em : '');
            if (name) return name + (em ? ' (' + em + ')' : '');
            return em || '—';
        }

        /** Kaputte Platzhalter-Namen (z. B. „undefined undefined“) verwerfen. */
        ctx.sgaCleanPersonName = function sgaCleanPersonName(name, email) {
            let n = ctx.normStr(name);
            if (n && /\bundefined\b|\bnull\b/i.test(n)) n = '';
            if (n) return n;
            const em = ctx.normStr(email).toLowerCase();
            if (em && em.indexOf('@') !== -1) return em.split('@')[0] || '';
            return '';
        }

        /** Eltern aus Schüler-parentPairs (dedupliziert nach E-Mail). */
        ctx.collectSgaParentPickRows = function collectSgaParentPickRows() {
            const byEmail = new Map();
            (ctx.getStudentsFromTextarea() || []).forEach(function (stu) {
                const childName = presentValue(stu && stu.name);
                const pairs = Array.isArray(stu && stu.parentPairs) ? stu.parentPairs : [];
                pairs.forEach(function (p) {
                    const em = ctx.normStr(p && p.email).toLowerCase();
                    if (!em || em.indexOf('@') === -1) return;
                    if (byEmail.has(em)) return;
                    const row = {
                        name: ctx.sgaCleanPersonName(p && p.name, em),
                        email: em,
                        childName: childName
                    };
                    row._sgaPickLabel = ctx.parentPickLabel(row);
                    byEmail.set(em, row);
                });
            });
            return Array.from(byEmail.values()).sort(function (a, b) {
                return ctx.normStr(a.name || a.email).localeCompare(ctx.normStr(b.name || b.email), 'de');
            });
        }

        ctx.sgaPickRowsForScope = function sgaPickRowsForScope(scope) {
            if (scope === 'teacher') {
                return (ctx.getTeachersFromTextarea() || []).map(function (t) {
                    return Object.assign({}, t, { _sgaPickLabel: ctx.teacherPickLabel(t) });
                });
            }
            if (scope === 'student') {
                return (ctx.getStudentsFromTextarea() || []).map(function (s) {
                    return Object.assign({}, s, { _sgaPickLabel: ctx.studentPickLabel(s) });
                });
            }
            if (scope === 'external') {
                return ctx.collectSgaParentPickRows();
            }
            return [];
        }

        ctx.applySgaPersonPick = function applySgaPersonPick(rowIdx, email, pickRows) {
            const all = ctx.getSgaFromTextarea();
            if (!all[rowIdx]) return;
            const chosen = ctx.normStr(email).toLowerCase();
            if (!chosen) {
                all[rowIdx].name = '';
                all[rowIdx].email = '';
            } else {
                const hit = (pickRows || []).find(function (r) {
                    return ctx.normStr(r.email).toLowerCase() === chosen;
                });
                all[rowIdx].email = chosen;
                // Immer einen speicherbaren Namen setzen – leerer Name ging im alten SGA-Parser verloren.
                all[rowIdx].name = ctx.sgaCleanPersonName(
                    hit
                        ? ctx.normStr(hit.name) || ctx.normStr(hit.code) || all[rowIdx].name
                        : all[rowIdx].name,
                    chosen
                );
            }
            ctx.setSgaTextareaFromRows(all);
            ctx.renderSgaTableFromTextarea();
            ctx.renderSgaBoard();
            ctx.scheduleAutoSave();
        }

        ctx.setSgaRowScope = function setSgaRowScope(rowIdx, scope) {
            const all = ctx.getSgaFromTextarea();
            if (!all[rowIdx]) return;
            const next = scope === 'teacher' || scope === 'student' || scope === 'external' ? scope : 'teacher';
            const prev = all[rowIdx].scope;
            all[rowIdx].scope = next;
            // Bei Funktionswechsel Person leeren, wenn sie zur alten Liste gehörte
            if (prev && prev !== next && (all[rowIdx].name || all[rowIdx].email)) {
                const oldList = ctx.sgaPickRowsForScope(prev);
                const em = ctx.normStr(all[rowIdx].email).toLowerCase();
                const inOld = oldList.some(function (r) {
                    return ctx.normStr(r.email).toLowerCase() === em;
                });
                if (inOld) {
                    all[rowIdx].name = '';
                    all[rowIdx].email = '';
                }
            }
            ctx.setSgaTextareaFromRows(all);
            ctx.renderSgaTableFromTextarea();
            ctx.renderSgaBoard();
            ctx.scheduleAutoSave();
        }

        ctx.partitionSgaForBoard = function partitionSgaForBoard() {
            const fn = window.ms365TenantSettingsSgaPartition;
            return typeof fn === 'function' ? fn(ctx.getSgaFromTextarea()) : { board: { teachers: [], students: [], externals: [] }, overflow: [] };
        }

        /** Verhindert Ping-Pong zwischen SGA-Schülerplätzen und Schülervertretung. */
        ctx.sgaStudentCouncilSyncLock = false;

        ctx.sgaStudentSlotCount = function sgaStudentSlotCount() {
            return typeof window.ms365TenantSettingsSgaBoardSlots === 'number'
                ? window.ms365TenantSettingsSgaBoardSlots
                : 3;
        }

        ctx.pushSgaStudentsFromCouncilRows = function pushSgaStudentsFromCouncilRows(councilRows) {
            if (ctx.sgaStudentCouncilSyncLock) return;
            const fn = window.ms365TenantSettingsSgaRowsFromBoard;
            if (typeof fn !== 'function') return;
            ctx.sgaStudentCouncilSyncLock = true;
            try {
                const part = ctx.partitionSgaForBoard();
                const b = part.board || { teachers: [], students: [], externals: [] };
                b.students = ctx.sgaStudentsFromStudentCouncil(councilRows, ctx.sgaStudentSlotCount());
                ctx.sgaBoardOverflowRows = part.overflow || [];
                ctx.setSgaTextareaFromRows(fn(b, ctx.sgaBoardOverflowRows));
                ctx.renderSgaTableFromTextarea();
                if (typeof ctx.renderSgaBoard === 'function') ctx.renderSgaBoard();
            } finally {
                ctx.sgaStudentCouncilSyncLock = false;
            }
        }

        ctx.pushStudentCouncilFromSgaBoard = function pushStudentCouncilFromSgaBoard(board) {
            if (!ctx.taStudentCouncil) return;
            const slotN = ctx.sgaStudentSlotCount();
            const next = ctx.studentCouncilFromSgaStudents(
                (board && board.students) || [],
                ctx.getStudentsFromTextarea(),
                ctx.getStudentCouncilFromTextarea(),
                slotN
            );
            ctx.sgaStudentCouncilSyncLock = true;
            try {
                ctx.setStudentCouncilTextareaFromRows(next);
                if (typeof ctx.renderStudentCouncilTableFromTextarea === 'function') {
                    ctx.renderStudentCouncilTableFromTextarea();
                }
                if (typeof ctx.renderStudentCouncilPickBoard === 'function') {
                    ctx.renderStudentCouncilPickBoard();
                }
            } finally {
                ctx.sgaStudentCouncilSyncLock = false;
            }
        }

        ctx.reconcileSgaAndStudentCouncil = function reconcileSgaAndStudentCouncil() {
            if (ctx.sgaStudentCouncilSyncLock) return;
            const part = ctx.partitionSgaForBoard();
            const board = part.board || { teachers: [], students: [], externals: [] };
            const council = ctx.getStudentCouncilFromTextarea();
            const source = ctx.resolveStudentRepSyncSource(
                board.students,
                council,
                ctx.sgaStudentSlotCount()
            );
            if (source === 'none') return;
            if (source === 'sga') ctx.pushStudentCouncilFromSgaBoard(board);
            else if (source === 'council') ctx.pushSgaStudentsFromCouncilRows(council);
        }

        ctx.commitSgaBoard = function commitSgaBoard(board, overflow) {
            const fn = window.ms365TenantSettingsSgaRowsFromBoard;
            if (typeof fn !== 'function') return;
            ctx.sgaBoardOverflowRows = Array.isArray(overflow) ? overflow : [];
            ctx.setSgaTextareaFromRows(fn(board, ctx.sgaBoardOverflowRows));
            ctx.renderSgaTableFromTextarea();
            if (!ctx.sgaStudentCouncilSyncLock) {
                ctx.pushStudentCouncilFromSgaBoard(board);
            }
            ctx.scheduleAutoSave();
        }

        ctx.teacherPickLabel = function teacherPickLabel(row) {
            const code = presentValue(row && row.code);
            const name = presentValue(row && row.name);
            const em = presentValue(row && row.email);
            if (code && name) return code + ' — ' + name + (em ? ' (' + em + ')' : '');
            if (name) return name + (em ? ' (' + em + ')' : '');
            return em || '—';
        }

        ctx.studentPickLabel = function studentPickLabel(row) {
            const klasse = presentValue(row && row.klasse);
            const name = presentValue(row && row.name);
            const em = presentValue(row && row.email);
            const head = klasse ? klasse + ' — ' + (name || em) : name || em || '—';
            return em && name ? head + ' (' + em + ')' : head;
        }

        ctx.fillSgaPickSelect = function fillSgaPickSelect(sel, options, selectedEmail, emptyLabel) {
            sel.replaceChildren();
            const opt0 = document.createElement('option');
            opt0.value = '';
            opt0.textContent = emptyLabel || '— aus Listen wählen —';
            sel.appendChild(opt0);
            (options || []).forEach(function (row) {
                const em = ctx.normStr(row && row.email).toLowerCase();
                if (!em || em.indexOf('@') === -1) return;
                const opt = document.createElement('option');
                opt.value = em;
                opt.textContent = row._sgaPickLabel || em;
                if (selectedEmail && em === selectedEmail) opt.selected = true;
                sel.appendChild(opt);
            });
            if (selectedEmail && !sel.value) {
                const extra = document.createElement('option');
                extra.value = selectedEmail;
                extra.textContent = selectedEmail + ' (nicht in Liste)';
                extra.selected = true;
                sel.appendChild(extra);
            }
        }

        ctx.renderSgaBoard = function renderSgaBoard() {
            if (!ctx.sgaBoardTeachersHost && !ctx.sgaBoardStudentsHost && !ctx.sgaBoardExternalsHost) return;
            const part = ctx.partitionSgaForBoard();
            ctx.sgaBoardOverflowRows = part.overflow || [];
            const board = part.board || { teachers: [], students: [], externals: [] };
            const slotN =
                typeof window.ms365TenantSettingsSgaBoardSlots === 'number'
                    ? window.ms365TenantSettingsSgaBoardSlots
                    : 3;
            const teachers = ctx.sgaPickRowsForScope('teacher');
            const students = ctx.sgaPickRowsForScope('student');
            const parents = ctx.sgaPickRowsForScope('external');

            function renderPickColumn(host, scopeKey, scopeValue, slots, pickRows) {
                if (!host) return;
                host.replaceChildren();
                for (let i = 0; i < slotN; i++) {
                    const slot = (slots && slots[i]) || { name: '', email: '' };
                    const em = presentValue(slot.email).toLowerCase();
                    const shownName = presentValue(slot.name);
                    const wrap = document.createElement('div');
                    wrap.className = 'ts-sga-board__slot' + (em || shownName ? ' is-filled' : ' is-empty');

                    const num = document.createElement('span');
                    num.className = 'ts-sga-board__num';
                    num.textContent = String(i + 1);
                    wrap.appendChild(num);

                    const sel = document.createElement('select');
                    sel.className = 'ts-sga-board__pick';
                    sel.title = 'Person aus der Stammdatenliste wählen';
                    ctx.fillSgaPickSelect(sel, pickRows, em, '— aus Listen wählen —');
                    sel.addEventListener('change', function () {
                        const p = ctx.partitionSgaForBoard();
                        const b = p.board;
                        const chosen = ctx.normStr(sel.value).toLowerCase();
                        let name = '';
                        let email = '';
                        if (chosen) {
                            const hit = pickRows.find(function (r) {
                                return ctx.normStr(r.email).toLowerCase() === chosen;
                            });
                            if (hit) {
                                name = ctx.normStr(hit.name) || ctx.normStr(hit.code);
                                email = chosen;
                            } else {
                                email = chosen;
                                name = ctx.normStr(slot.name);
                            }
                        }
                        b[scopeKey][i] = {
                            name: ctx.sgaCleanPersonName(name, email),
                            email: email
                        };
                        ctx.commitSgaBoard(b, p.overflow);
                        ctx.renderSgaBoard();
                    });
                    wrap.appendChild(sel);

                    const preview = document.createElement('div');
                    preview.className = 'ts-sga-board__preview muted';
                    if (em || shownName) {
                        preview.textContent = shownName ? shownName + (em ? ' · ' + em : '') : em;
                    } else {
                        markEmptyOccupancy(preview);
                    }
                    wrap.appendChild(preview);
                    bindOccupancyEdit(wrap, preview, sel);

                    host.appendChild(wrap);
                }
            }

            function renderExternalColumn(host, slots) {
                if (!host) return;
                // Eltern: zuerst aus Schüler-Elternpaaren wählen, sonst Name/E-Mail manuell
                host.replaceChildren();
                for (let i = 0; i < slotN; i++) {
                    const slot = (slots && slots[i]) || { name: '', email: '' };
                    const em = presentValue(slot.email).toLowerCase();
                    const shownName = presentValue(slot.name);
                    const filled = !!(em || shownName);
                    const wrap = document.createElement('div');
                    wrap.className = 'ts-sga-board__slot' + (filled ? ' is-filled' : ' is-empty');

                    const num = document.createElement('span');
                    num.className = 'ts-sga-board__num';
                    num.textContent = String(i + 1);
                    wrap.appendChild(num);

                    const sel = document.createElement('select');
                    sel.className = 'ts-sga-board__pick';
                    sel.title = 'Elternteil aus den Stammdaten (Eltern der Schülerliste) wählen';
                    ctx.fillSgaPickSelect(sel, parents, em, '— aus Elternliste wählen —');
                    const optManual = document.createElement('option');
                    optManual.value = '__manual__';
                    optManual.textContent = '— manuell eintragen —';
                    if (em && !parents.some(function (r) {
                        return ctx.normStr(r.email).toLowerCase() === em;
                    })) {
                        optManual.selected = true;
                    }
                    sel.appendChild(optManual);

                    const inpName = document.createElement('input');
                    inpName.type = 'text';
                    inpName.className = 'ts-sga-board__name';
                    inpName.placeholder = 'Name';
                    inpName.value = slot.name || '';
                    inpName.autocomplete = 'off';

                    const inpEmail = document.createElement('input');
                    inpEmail.type = 'email';
                    inpEmail.className = 'ts-sga-board__email';
                    inpEmail.placeholder = 'E-Mail';
                    inpEmail.value = slot.email || '';
                    inpEmail.autocomplete = 'off';

                    const syncManualVisibility = function () {
                        const manual = sel.value === '__manual__' || (!sel.value && !em);
                        inpName.hidden = !manual && !!sel.value && sel.value !== '__manual__';
                        inpEmail.hidden = !manual && !!sel.value && sel.value !== '__manual__';
                    };

                    const commitSlot = function () {
                        const p = ctx.partitionSgaForBoard();
                        const b = p.board;
                        const chosen = ctx.normStr(sel.value).toLowerCase();
                        if (chosen && chosen !== '__manual__') {
                            const hit = parents.find(function (r) {
                                return ctx.normStr(r.email).toLowerCase() === chosen;
                            });
                            b.externals[i] = {
                                name: ctx.sgaCleanPersonName(
                                    hit ? hit.name : inpName.value,
                                    chosen
                                ),
                                email: chosen
                            };
                        } else {
                            const manualEmail = ctx.normStr(inpEmail.value).toLowerCase();
                            b.externals[i] = {
                                name: ctx.sgaCleanPersonName(inpName.value, manualEmail),
                                email: manualEmail
                            };
                        }
                        ctx.commitSgaBoard(b, p.overflow);
                        ctx.renderSgaBoard();
                    };

                    sel.addEventListener('change', function () {
                        if (sel.value === '__manual__') {
                            syncManualVisibility();
                            return;
                        }
                        commitSlot();
                    });
                    inpName.addEventListener('change', commitSlot);
                    inpEmail.addEventListener('change', commitSlot);
                    inpName.addEventListener('blur', commitSlot);
                    inpEmail.addEventListener('blur', commitSlot);

                    const preview = document.createElement('div');
                    preview.className = 'ts-sga-board__preview muted';
                    if (filled) {
                        preview.textContent =
                            (shownName || 'Ohne Name') + (em ? ' · ' + em : '');
                    } else {
                        markEmptyOccupancy(preview);
                    }

                    wrap.appendChild(sel);
                    wrap.appendChild(inpName);
                    wrap.appendChild(inpEmail);
                    wrap.appendChild(preview);
                    syncManualVisibility();
                    bindOccupancyEdit(wrap, preview, sel);
                    host.appendChild(wrap);
                }
            }

            renderPickColumn(ctx.sgaBoardTeachersHost, 'teachers', 'teacher', board.teachers, teachers);
            renderPickColumn(ctx.sgaBoardStudentsHost, 'students', 'student', board.students, students);
            renderExternalColumn(ctx.sgaBoardExternalsHost, board.externals);
        }

        ctx.applyDirectoryRowActionCellStyles = function applyDirectoryRowActionCellStyles(tdAction, btnCheck, btnCreate) {
            tdAction.style.whiteSpace = 'nowrap';
            tdAction.style.display = 'flex';
            tdAction.style.gap = '6px';
            tdAction.style.alignItems = 'center';
            if (btnCheck) btnCheck.style.background = 'var(--brand1)';
            if (btnCreate) btnCreate.style.background = '#11cdef';
        }

        ctx.renderSgaTableFromTextarea = function renderSgaTableFromTextarea() {
            if (!ctx.sgaTbody) return;
            ctx.updateTableSortIndicators(ctx.sgaTable, ctx.sgaSortState);
            const sourceRows = ctx.getSgaFromTextarea();
            let rows = sourceRows.map(function (row, sourceIdx) {
                return { row: row, sourceIdx: sourceIdx };
            });
            if (ctx.sgaSortState && ctx.sgaSortState.key && typeof ctx.sortTenantRows === 'function') {
                const sorted = ctx.sortTenantRows(
                    rows.map(function (x) {
                        return x.row;
                    }),
                    ctx.sgaSortState.key,
                    ctx.sgaSortState.dir || 1
                );
                rows = sorted.map(function (row) {
                    const sourceIdx = sourceRows.indexOf(row);
                    return { row: row, sourceIdx: sourceIdx >= 0 ? sourceIdx : 0 };
                });
            }
            ctx.sgaTbody.replaceChildren();
            if (!rows.length) {
                const tr = document.createElement('tr');
                const td = document.createElement('td');
                td.colSpan = 5;
                td.style.color = 'var(--muted)';
                td.textContent = 'Noch keine SGA-Mitglieder – „+ Zeile“ oder unten in den Spalten besetzen.';
                tr.appendChild(td);
                ctx.sgaTbody.appendChild(tr);
                return;
            }
            rows.forEach(function (entry) {
                const row = entry.row;
                const idx = entry.sourceIdx;
                const tr = document.createElement('tr');
                const isEmptyMember = !presentValue(row.name) && !presentValue(row.email);
                const shouldFocusPick = ctx.sgaTableFocusNewIdx === idx;

                const tdScope = document.createElement('td');
                const scopeKey = ctx.normStr(row.scope) || 'teacher';
                const scopeSel = document.createElement('select');
                scopeSel.className = 'ts-sga-scope-select ts-sga-origin-badge--' + scopeKey;
                scopeSel.title = 'Funktion im SGA';
                scopeSel.setAttribute('aria-label', 'Funktion');
                ctx.sgaScopeOptions().forEach(function (opt) {
                    const o = document.createElement('option');
                    o.value = opt.value;
                    o.textContent = opt.label;
                    if (opt.value === scopeKey) o.selected = true;
                    scopeSel.appendChild(o);
                });
                scopeSel.addEventListener('change', function () {
                    ctx.setSgaRowScope(idx, scopeSel.value);
                });
                tdScope.appendChild(scopeSel);

                const tdName = document.createElement('td');
                const pickRows = ctx.sgaPickRowsForScope(scopeKey);
                const pickSel = document.createElement('select');
                pickSel.className = 'ts-sga-person-select';
                pickSel.title =
                    scopeKey === 'teacher'
                        ? 'Lehrkraft aus der Lehrerliste wählen'
                        : scopeKey === 'student'
                          ? 'Schüler:in aus der Schülerliste wählen'
                          : 'Elternteil aus den Eltern der Schülerliste wählen';
                pickSel.setAttribute('aria-label', 'Person aus Liste');
                const emptyPickLabel =
                    scopeKey === 'external'
                        ? '— aus Elternliste wählen —'
                        : scopeKey === 'student'
                          ? '— aus Schülerliste wählen —'
                          : '— aus Lehrerliste wählen —';
                ctx.fillSgaPickSelect(
                    pickSel,
                    pickRows,
                    presentValue(row.email).toLowerCase(),
                    emptyPickLabel
                );
                const optManual = document.createElement('option');
                optManual.value = '__manual__';
                optManual.textContent = '— Name manuell eintragen —';
                pickSel.appendChild(optManual);
                pickSel.addEventListener('change', function () {
                    if (pickSel.value === '__manual__') {
                        ctx.startCellEdit(tdName, row.name || '', function (next, meta) {
                            const all = ctx.getSgaFromTextarea();
                            if (!all[idx]) return ctx.renderSgaTableFromTextarea();
                            if (!(meta && meta.cancelled)) all[idx].name = ctx.normStr(next);
                            ctx.setSgaTextareaFromRows(all);
                            ctx.renderSgaTableFromTextarea();
                            ctx.renderSgaBoard();
                            ctx.scheduleAutoSave();
                        });
                        return;
                    }
                    ctx.applySgaPersonPick(idx, pickSel.value, pickRows);
                });

                const nameLabel = document.createElement('span');
                nameLabel.className = 'ts-sga-person-label';
                nameLabel.textContent = row.name || '';
                if (isEmptyMember) {
                    nameLabel.hidden = true;
                } else {
                    pickSel.hidden = true;
                }
                tdName.appendChild(pickSel);
                tdName.appendChild(nameLabel);
                tdName.title =
                    'Person aus Liste wählen · Klick auf Name: Microsoft 365 · Doppelklick: Name bearbeiten';
                if (
                    typeof ctx.openStammdatenPersonDrawer === 'function' &&
                    row.email &&
                    String(row.email).includes('@')
                ) {
                    nameLabel.style.cursor = 'pointer';
                    nameLabel.addEventListener('click', function (ev) {
                        if (ev.detail > 1) return;
                        const all = ctx.getSgaFromTextarea();
                        void ctx.openStammdatenPersonDrawer(all[idx] || row, {
                            role: 'SGA',
                            sourceLabel: 'Stammdaten › SGA › ' + (row.name || row.email)
                        });
                    });
                }
                nameLabel.addEventListener('dblclick', () => {
                    ctx.startCellEdit(tdName, row.name, (next, meta) => {
                        const all = ctx.getSgaFromTextarea();
                        if (!all[idx]) return ctx.renderSgaTableFromTextarea();
                        const prev = all[idx].name;
                        all[idx].name = meta && meta.cancelled ? prev : ctx.normStr(next);
                        ctx.setSgaTextareaFromRows(all);
                        ctx.renderSgaTableFromTextarea();
                        ctx.renderSgaBoard();
                        ctx.scheduleAutoSave();
                    });
                });
                if (!isEmptyMember) {
                    const btnRepick = document.createElement('button');
                    btnRepick.type = 'button';
                    btnRepick.className = 'mini-btn ts-sga-repick';
                    btnRepick.title = 'Andere Person aus der Liste wählen';
                    btnRepick.innerHTML = '<i class="bi bi-people" aria-hidden="true"></i>';
                    btnRepick.addEventListener('click', function (ev) {
                        ev.preventDefault();
                        ev.stopPropagation();
                        nameLabel.hidden = true;
                        pickSel.hidden = false;
                        pickSel.focus();
                    });
                    tdName.appendChild(btnRepick);
                }

                const tdEmail = document.createElement('td');
                tdEmail.textContent = row.email || '';
                tdEmail.title = 'Doppelklick zum Bearbeiten';
                tdEmail.addEventListener('dblclick', () => {
                    ctx.startCellEdit(tdEmail, row.email, (next, meta) => {
                        const all = ctx.getSgaFromTextarea();
                        if (!all[idx]) return ctx.renderSgaTableFromTextarea();
                        const prev = all[idx].email;
                        all[idx].email = meta && meta.cancelled ? prev : ctx.normStr(next).toLowerCase();
                        ctx.setSgaTextareaFromRows(all);
                        ctx.renderSgaTableFromTextarea();
                        ctx.renderSgaBoard();
                        ctx.scheduleAutoSave();
                    });
                });

                if (shouldFocusPick) {
                    ctx.sgaTableFocusNewIdx = null;
                    requestAnimationFrame(function () {
                        try {
                            pickSel.focus();
                        } catch {
                            /* ignore */
                        }
                    });
                }

                const tdMs = ctx.buildDirectoryMatchCell(tr, row.email);

                const tdAction = document.createElement('td');
                tdAction.className = 'action-cell';
                const emRow = ctx.normStr(row.email || '').toLowerCase();
                const dirSga = emRow && emRow.indexOf('@') !== -1 ? ctx.getDirectoryMatchByEmail(emRow) : null;
                if (
                    emRow &&
                    emRow.indexOf('@') !== -1 &&
                    typeof ctx.createPersonOpenButton === 'function' &&
                    typeof ctx.openStammdatenPersonDrawer === 'function'
                ) {
                    const btnOpen = ctx.createPersonOpenButton({
                        title: 'Person in Microsoft 365 verwalten'
                    });
                    btnOpen.addEventListener('click', function () {
                        const all = ctx.getSgaFromTextarea();
                        void ctx.openStammdatenPersonDrawer(all[idx] || row, {
                            role: 'SGA',
                            sourceLabel: 'Stammdaten › SGA › ' + (row.name || row.email)
                        });
                    });
                    tdAction.appendChild(btnOpen);
                }
                const btnCheck = document.createElement('button');
                btnCheck.type = 'button';
                btnCheck.className = 'mini-btn';
                btnCheck.title = 'In Microsoft Entra prüfen';
                btnCheck.innerHTML = '<i class="bi bi-microsoft" aria-hidden="true"></i>';
                if (dirSga && dirSga.graphUserId) {
                    btnCheck.disabled = true;
                } else {
                btnCheck.addEventListener('click', async () => {
                    const em = ctx.normStr(row.email || '').toLowerCase();
                    if (!em || em.indexOf('@') === -1) return ctx.setSummary('Keine gültige E-Mail für den Abgleich.', 'warn');
                    try {
                        const token = await ctx.graphApi().getGraphToken();
                        const u = await ctx.graphApi().resolveUserByEmail(token, em);
                        const iso = new Date().toISOString();
                        const setup = window.ms365AppDataV2 && typeof window.ms365AppDataV2.getSetup === 'function' ? window.ms365AppDataV2.getSetup() : {};
                        const updates = Object.assign({}, (setup && setup.directoryMatchByEmail) || {});
                        if (u && u.id) {
                            updates[em] = ctx.directoryMatchUserPayload(u, iso);
                            ctx.setSummary(row.name + ': gefunden (' + (u.displayName || em) + ')', 'ok');
                        } else {
                            updates[em] = { notFound: true, checkedAt: iso };
                            ctx.setSummary(row.name + ': nicht in Microsoft Entra gefunden.', 'warn');
                        }
                        window.ms365AppDataV2.patchSetup({ directoryMatchByEmail: updates });
                        ctx.renderSgaTableFromTextarea();
                        ctx.renderSgaBoard();
                    } catch (e) {
                        ctx.setSummary('Fehler beim Prüfen: ' + (e && e.message ? e.message : String(e)), 'warn');
                    }
                });
                }
                tdAction.appendChild(btnCheck);

                const btnCreate = document.createElement('button');
                btnCreate.type = 'button';
                btnCreate.className = 'mini-btn';
                btnCreate.title = 'Benutzer in Microsoft Entra anlegen';
                btnCreate.innerHTML = '<i class="bi bi-person-plus" aria-hidden="true"></i>';
                if (dirSga && dirSga.graphUserId) {
                    btnCreate.disabled = true;
                } else {
                btnCreate.addEventListener('click', () => {
                    if (typeof window.ms365TenantSettingsCreateUser === 'function') {
                        window.ms365TenantSettingsCreateUser(row, () => ctx.renderSgaTableFromTextarea());
                    } else {
                        ctx.setSummary('Anlegen nicht verfügbar – Modul nicht geladen.', 'warn');
                    }
                });
                }
                tdAction.appendChild(btnCreate);

                const btnDel = document.createElement('button');
                btnDel.type = 'button';
                btnDel.className = 'mini-btn';
                btnDel.textContent = '✕';
                btnDel.title = 'Zeile löschen';
                btnDel.addEventListener('click', () => {
                    const all = ctx.getSgaFromTextarea();
                    all.splice(idx, 1);
                    ctx.setSgaTextareaFromRows(all);
                    ctx.renderSgaTableFromTextarea();
                    ctx.renderSgaBoard();
                    ctx.scheduleAutoSave();
                });
                tdAction.appendChild(btnDel);
                ctx.applyDirectoryRowActionCellStyles(tdAction, btnCheck, btnCreate);
                collapseActionCell(tdAction, { onEdit: function () { editTableRow(tr); } });

                tr.append(tdScope, tdName, tdEmail, tdMs, tdAction);
                ctx.sgaTbody.appendChild(tr);
            });
        }

}

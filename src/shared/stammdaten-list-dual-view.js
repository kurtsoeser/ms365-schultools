/**
 * Multi-View für Stammdaten-Listenpanels: bestehende Tabelle + Struktur + Canvas.
 */
import {
    STAMMDATEN_SCOPE_LABELS,
    STAMMDATEN_VIEW_CANVAS,
    STAMMDATEN_VIEW_ORG,
    STAMMDATEN_VIEW_TABLE,
    buildStammdatenViewToggle,
    readStammdatenViewMode,
    writeStammdatenViewMode
} from './stammdaten-dual-view.js';
import { buildListStructureTree } from './stammdaten-list-structure.js';
import {
    buildStammdatenScopeCanvasSlice,
    mergeOrganigrammSubtreeSlice
} from './stammdaten-organigramm-slice.js';
import {
    applySchulOrganigrammToStammdaten,
    rebuildSchulOrganigrammFromStammdaten
} from '../tools/schul-organigramm/schul-organigramm-logic.js';
import { mountSchulOrganigrammLandkarte } from '../tools/schul-organigramm/schul-organigramm-canvas.js';

/**
 * @param {{
 *   panel: HTMLElement,
 *   scopeId: 'klassen'|'lehrer'|'schueler'|string,
 *   tableWrap?: HTMLElement|null,
 *   tableModeEls?: HTMLElement[],
 *   getSettings: () => object,
 *   saveSettings?: (settings: object) => void,
 *   scheduleAutoSave?: () => void,
 *   onOpenPerson?: (row: object, opts?: object) => void,
 *   onOpenClass?: (row: object) => void,
 *   onRefreshTable?: () => void,
 *   getListFilter?: () => ({ q?: string, klasse?: string, emails?: Set<string> }|null)
 * }} opts
 */
export function mountStammdatenListDualView(opts) {
    const panel = opts && opts.panel;
    const scopeId = String((opts && opts.scopeId) || 'klassen');
    if (!panel) return { refresh: function () {} };

    const scopeLabel = STAMMDATEN_SCOPE_LABELS[scopeId] || scopeId;
    let viewMode = readStammdatenViewMode(scopeId);
    /** @type {{ destroy?: Function }|null} */
    let canvasApi = null;
    /** @type {{ keepIds: Set<string>, originalParent: Map<string, string> }|null} */
    let canvasMeta = null;

    const titleRow =
        panel.querySelector('.ts-work-panel__title-row') ||
        panel.querySelector('.ts-work-panel__head') ||
        null;
    let tableWrap =
        (opts && opts.tableWrap) ||
        panel.querySelector('.teachers-table-wrap') ||
        panel.querySelector('[aria-label*="Tabelle"]') ||
        null;
    if (!tableWrap) {
        const table = panel.querySelector('table.teachers-table');
        tableWrap = table ? table.closest('.teachers-table-wrap') || table.parentElement : null;
    }
    /** @type {HTMLElement[]} */
    const tableModeEls = (
        Array.isArray(opts && opts.tableModeEls) ? opts.tableModeEls : tableWrap ? [tableWrap] : []
    ).filter(Boolean);

    const host = document.createElement('div');
    host.className = 'ts-list-dual ts-vw-dual';
    host.dataset.stammdatenScope = scopeId;

    const toggleSlot = document.createElement('div');
    toggleSlot.className = 'ts-list-dual__toggle';
    if (titleRow) {
        titleRow.classList.add('ts-list-dual__title-row');
        titleRow.appendChild(toggleSlot);
    } else {
        host.appendChild(toggleSlot);
    }

    const lead = document.createElement('p');
    lead.className = 'muted ts-list-dual__lead';
    host.appendChild(lead);

    const orgHost = document.createElement('div');
    orgHost.className = 'ts-list-dual__org ts-vw-tree__master ts-vw-tree__master--full';
    orgHost.hidden = true;
    host.appendChild(orgHost);

    const canvasHost = document.createElement('div');
    canvasHost.className = 'ts-list-dual__canvas ts-vw-canvas';
    canvasHost.hidden = true;
    host.appendChild(canvasHost);

    const tableContainer = document.createElement('div');
    tableContainer.className = 'ts-list-dual__table';
    if (tableModeEls.length) {
        const anchor = tableModeEls[0];
        if (anchor.parentElement) {
            anchor.parentElement.insertBefore(host, anchor);
        } else {
            const main = panel.querySelector('.ts-work-rail__main') || panel;
            main.appendChild(host);
        }
        host.appendChild(tableContainer);
        tableModeEls.forEach(function (el) {
            tableContainer.appendChild(el);
        });
        tableWrap = tableContainer;
    } else {
        const main = panel.querySelector('.ts-work-rail__main') || panel;
        main.appendChild(host);
        host.appendChild(tableContainer);
        tableWrap = tableContainer;
    }

    function loadSettings() {
        if (typeof opts.getSettings === 'function') return opts.getSettings() || {};
        return {};
    }

    function persistSettings(next) {
        if (typeof window !== 'undefined') window.__ms365SchulOrgSkipSyncOnce = true;
        if (typeof opts.saveSettings === 'function') opts.saveSettings(next);
        if (typeof opts.scheduleAutoSave === 'function') {
            if (typeof window !== 'undefined') window.__ms365SchulOrgSkipSyncOnce = true;
            opts.scheduleAutoSave();
        }
    }

    function escapeHtml(s) {
        return String(s ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function kindIcon(kind) {
        if (kind === 'year' || kind === 'group') return 'bi-folder2-open';
        if (kind === 'class') return 'bi-mortarboard';
        return 'bi-person';
    }

    function destroyCanvas() {
        if (canvasApi && typeof canvasApi.destroy === 'function') {
            try {
                canvasApi.destroy();
            } catch {
                /* ignore */
            }
        }
        canvasApi = null;
        canvasMeta = null;
        canvasHost.replaceChildren();
    }

    function ensureOrganigramm(settings) {
        const cur = settings && typeof settings === 'object' ? settings : {};
        const nodes =
            cur.schulOrganigramm && Array.isArray(cur.schulOrganigramm.nodes)
                ? cur.schulOrganigramm.nodes
                : [];
        if (nodes.length) return { settings: cur, rebuilt: false };
        const rebuilt = rebuildSchulOrganigrammFromStammdaten(
            cur.schulOrganigramm || { version: 2, nodes: [] },
            cur
        );
        return {
            settings: Object.assign({}, cur, { schulOrganigramm: rebuilt }),
            rebuilt: true
        };
    }

    /**
     * @param {object} node
     * @returns {HTMLElement}
     */
    function renderTreeNode(node) {
        const li = document.createElement('li');
        li.className = 'ts-vw-tree__node';
        li.dataset.kind = node.kind || '';
        li.dataset.id = node.id || '';
        const row = document.createElement('div');
        row.className = 'ts-vw-tree__row';
        row.tabIndex = 0;
        row.innerHTML =
            '<span class="ts-vw-tree__ico"><i class="bi ' +
            kindIcon(node.kind) +
            '" aria-hidden="true"></i></span>' +
            '<span class="ts-vw-tree__label">' +
            escapeHtml(node.label || node.id || '') +
            '</span>' +
            (node.role
                ? '<span class="muted ts-vw-tree__meta">' + escapeHtml(node.role) + '</span>'
                : node.email
                  ? '<span class="muted ts-vw-tree__meta">' + escapeHtml(node.email) + '</span>'
                  : '');
        row.addEventListener('click', function () {
            if (node.kind === 'person') {
                if (typeof opts.onOpenPerson === 'function') {
                    opts.onOpenPerson(
                        {
                            name: node.label,
                            email: node.email,
                            code: node.code
                        },
                        {
                            role: node.role || scopeLabel,
                            sourceLabel: 'Stammdaten › ' + scopeLabel + ' › Struktur'
                        }
                    );
                }
                return;
            }
            if (node.kind === 'class' && node.classRow && typeof opts.onOpenClass === 'function') {
                opts.onOpenClass(node.classRow);
            }
        });
        li.appendChild(row);
        if (node.children && node.children.length) {
            const ul = document.createElement('ul');
            ul.className = 'ts-vw-tree__list';
            node.children.forEach(function (ch) {
                ul.appendChild(renderTreeNode(ch));
            });
            li.appendChild(ul);
        }
        return li;
    }

    function readListFilter() {
        if (typeof opts.getListFilter !== 'function') return null;
        try {
            return opts.getListFilter() || null;
        } catch {
            return null;
        }
    }

    /**
     * Eltern-Canvas auf Klasse/Suche eingrenzen (gleiche Filter wie Tabelle/Struktur).
     * @param {{ layout: object, keepIds: Set<string>, originalParent: Map<string, string>, rootIds?: string[] }} slice
     * @param {{ q?: string, klasse?: string, emails?: Set<string> }|null} filter
     */
    function applyElternCanvasFilter(slice, filter) {
        if (!slice || !filter) return slice;
        const q = String(filter.q || '').trim();
        const klasse = String(filter.klasse || '')
            .trim()
            .toUpperCase();
        const emails =
            filter.emails instanceof Set
                ? filter.emails
                : filter.emails
                  ? new Set(filter.emails)
                  : null;
        const hasEmailFilter = !!(emails && emails.size);
        if (!klasse && !hasEmailFilter) {
            if (!q) return slice;
            return Object.assign({}, slice, {
                layout: Object.assign({}, slice.layout, { nodes: [] }),
                keepIds: new Set()
            });
        }
        const nodes = Array.isArray(slice.layout && slice.layout.nodes) ? slice.layout.nodes : [];
        /** @type {Map<string, object>} */
        const byId = new Map();
        nodes.forEach(function (n) {
            if (n && n.id) byId.set(String(n.id), n);
        });
        /** @type {Map<string, string[]>} */
        const children = new Map();
        nodes.forEach(function (n) {
            if (!n || !n.id) return;
            const pid = n.parentId == null || n.parentId === '' ? '' : String(n.parentId);
            if (!pid) return;
            if (!children.has(pid)) children.set(pid, []);
            children.get(pid).push(String(n.id));
        });

        function classNodeMatches(n) {
            if (!klasse || !n) return !klasse;
            const id = String(n.id || '');
            const refKey = String(n.refKey || '')
                .trim()
                .toUpperCase();
            const label = String(n.label || '')
                .trim()
                .toUpperCase();
            if (refKey === klasse) return true;
            if (id.toLowerCase() === ('eltern_class_' + klasse).toLowerCase()) return true;
            if (label === klasse || label === 'KLASSE ' + klasse) return true;
            return false;
        }

        /** @type {Set<string>} */
        const keep = new Set();
        function keepAncestors(id) {
            let cur = String(id || '');
            while (cur && byId.has(cur) && !keep.has(cur)) {
                keep.add(cur);
                const n = byId.get(cur);
                cur = n && n.parentId != null && n.parentId !== '' ? String(n.parentId) : '';
            }
        }
        function keepDescendants(id) {
            const stack = [String(id || '')];
            const seen = new Set();
            while (stack.length) {
                const key = stack.pop();
                if (!key || seen.has(key)) continue;
                seen.add(key);
                keep.add(key);
                (children.get(key) || []).forEach(function (ch) {
                    stack.push(ch);
                });
            }
        }

        nodes.forEach(function (n) {
            if (!n || !n.id) return;
            const id = String(n.id);
            const type = String(n.type || '').toLowerCase();
            const isPerson = type === 'person' || !!(n.email && String(n.email).indexOf('@') !== -1);
            if (klasse && classNodeMatches(n)) {
                keepAncestors(id);
                keepDescendants(id);
                return;
            }
            if (!isPerson) return;
            const em = String(n.email || '')
                .trim()
                .toLowerCase();
            if (hasEmailFilter && em && emails.has(em)) {
                if (klasse) {
                    // nur Personen unter der gefilterten Klasse behalten (über Ancestors prüfen)
                    let cur = n.parentId != null && n.parentId !== '' ? String(n.parentId) : '';
                    let underClass = false;
                    while (cur && byId.has(cur)) {
                        if (classNodeMatches(byId.get(cur))) {
                            underClass = true;
                            break;
                        }
                        const p = byId.get(cur);
                        cur = p && p.parentId != null && p.parentId !== '' ? String(p.parentId) : '';
                    }
                    if (!underClass) return;
                }
                keepAncestors(id);
            } else if (!hasEmailFilter && !klasse) {
                keepAncestors(id);
            }
        });

        if (!keep.size) {
            return Object.assign({}, slice, {
                layout: Object.assign({}, slice.layout, { nodes: [] }),
                keepIds: new Set()
            });
        }

        const nextNodes = nodes.filter(function (n) {
            return n && keep.has(String(n.id));
        });
        /** @type {Map<string, string>} */
        const originalParent = new Map();
        nextNodes.forEach(function (n) {
            const id = String(n.id);
            const pid = n.parentId == null || n.parentId === '' ? '' : String(n.parentId);
            originalParent.set(id, pid);
        });
        return {
            layout: Object.assign({}, slice.layout, { nodes: nextNodes }),
            keepIds: keep,
            originalParent: originalParent,
            rootIds: slice.rootIds || []
        };
    }

    function renderOrgView() {
        const tree = buildListStructureTree(scopeId, loadSettings(), readListFilter());
        orgHost.replaceChildren();
        if (!tree.roots.length) {
            const p = document.createElement('p');
            p.className = 'muted';
            p.textContent =
                scopeId === 'lehrer'
                    ? 'Noch keine Lehrkräfte – in der Tabelle importieren oder anlegen.'
                    : scopeId === 'schueler'
                      ? 'Noch keine Schüler:innen – sie erscheinen hier nach Klasse gruppiert.'
                      : scopeId === 'eltern'
                        ? 'Noch keine Eltern – sie erscheinen hier nach Klasse, sobald sie an Schüler:innen hängen.'
                      : scopeId === 'sga'
                        ? 'Noch keine SGA-Besetzung – Lehrer-, Schüler- und Elternvertretung oben wählen.'
                        : scopeId === 'schuelervertretung'
                          ? 'Noch keine Schülervertretung – Plätze in der Tabellenansicht besetzen.'
                          : 'Noch keine Klassen – in der Tabelle importieren oder anlegen.';
            orgHost.appendChild(p);
            return;
        }
        const stats = document.createElement('p');
        stats.className = 'ts-vw-tree__stats muted';
        if (scopeId === 'lehrer') {
            stats.textContent = tree.counts.people + ' Lehrkräfte';
        } else if (scopeId === 'schueler') {
            stats.textContent =
                tree.counts.people +
                ' Schüler:innen · ' +
                tree.counts.classes +
                ' Klassen';
        } else if (scopeId === 'eltern') {
            stats.textContent =
                tree.counts.people +
                ' Eltern · ' +
                tree.counts.classes +
                ' Klassen';
        } else if (scopeId === 'sga' || scopeId === 'schuelervertretung') {
            stats.textContent =
                tree.counts.people +
                ' Person' +
                (tree.counts.people === 1 ? '' : 'en') +
                (tree.counts.groups
                    ? ' · ' + tree.counts.groups + ' Gruppe' + (tree.counts.groups === 1 ? '' : 'n')
                    : '');
        } else {
            stats.textContent =
                tree.counts.classes +
                ' Klassen · ' +
                tree.counts.people +
                ' Klassenvorstände';
        }
        orgHost.appendChild(stats);
        const ul = document.createElement('ul');
        ul.className = 'ts-vw-tree__list';
        ul.setAttribute('role', 'tree');
        tree.roots.forEach(function (root) {
            ul.appendChild(renderTreeNode(root));
        });
        orgHost.appendChild(ul);
    }

    function renderCanvasView() {
        destroyCanvas();
        const ensured = ensureOrganigramm(loadSettings());
        let settings = ensured.settings;
        if (ensured.rebuilt && settings.schulOrganigramm) {
            const applied = applySchulOrganigrammToStammdaten(settings, settings.schulOrganigramm);
            settings = (applied && applied.settings) || settings;
            persistSettings(settings);
        }
        let slice = buildStammdatenScopeCanvasSlice(settings, scopeId);
        if (scopeId === 'eltern') {
            slice = applyElternCanvasFilter(slice, readListFilter());
        }
        canvasMeta = {
            keepIds: slice.keepIds,
            originalParent: slice.originalParent
        };
        if (!slice.keepIds.size) {
            canvasHost.innerHTML =
                '<p class="muted">Noch kein Organigramm-Ausschnitt für ' +
                escapeHtml(scopeLabel) +
                '. Zuerst Daten in der Tabelle pflegen – dann erscheint der Canvas hier.</p>';
            return;
        }
        const mapHost = document.createElement('div');
        mapHost.className = 'schul-org__map-host ts-vw-canvas__map';
        mapHost.setAttribute('aria-label', scopeLabel + ' Canvas');
        canvasHost.appendChild(mapHost);

        function persistCanvasLayout(nextSlice) {
            const cur = loadSettings();
            const merged = mergeOrganigrammSubtreeSlice(
                cur.schulOrganigramm,
                nextSlice,
                canvasMeta || {
                    keepIds: slice.keepIds,
                    originalParent: slice.originalParent
                }
            );
            const next = Object.assign({}, cur, { schulOrganigramm: merged });
            const applied = applySchulOrganigrammToStammdaten(next, merged);
            persistSettings((applied && applied.settings) || next);
        }

        canvasApi = mountSchulOrganigrammLandkarte({
            host: mapHost,
            layout: slice.layout,
            onLayoutChange: function (next) {
                persistCanvasLayout(next);
            },
            onEditPerson: function (person) {
                if (!person || typeof opts.onOpenPerson !== 'function') return;
                opts.onOpenPerson(
                    { name: person.name || person.label, email: person.email },
                    {
                        role: scopeLabel,
                        sourceLabel: 'Stammdaten › ' + scopeLabel + ' › Canvas'
                    }
                );
            },
            onEditNode: function (node) {
                if (
                    !node ||
                    (String(node.type || '').toLowerCase() !== 'class' &&
                        String(node.refKind || '').toLowerCase() !== 'class')
                ) {
                    return;
                }
                if (typeof opts.onOpenClass !== 'function') return;
                const code = String(node.refKey || node.label || '').trim();
                const classes = Array.isArray(loadSettings().classes) ? loadSettings().classes : [];
                const hit =
                    classes.find(function (c) {
                        return (
                            String((c && c.code) || '')
                                .trim()
                                .toUpperCase() === code.toUpperCase() ||
                            String((c && c.name) || '')
                                .trim()
                                .toUpperCase() === code.toUpperCase()
                        );
                    }) || { code: code, name: node.label };
                opts.onOpenClass(hit);
            }
        });
    }

    function applyMode(mode) {
        viewMode = mode;
        host.classList.toggle('is-view-table', mode === STAMMDATEN_VIEW_TABLE);
        host.classList.toggle('is-view-org', mode === STAMMDATEN_VIEW_ORG);
        host.classList.toggle('is-view-canvas', mode === STAMMDATEN_VIEW_CANVAS);
        if (tableWrap) tableWrap.hidden = mode !== STAMMDATEN_VIEW_TABLE;
        orgHost.hidden = mode !== STAMMDATEN_VIEW_ORG;
        canvasHost.hidden = mode !== STAMMDATEN_VIEW_CANVAS;

        if (mode === STAMMDATEN_VIEW_TABLE) {
            lead.textContent =
                scopeId === 'sga'
                    ? 'Überblick als Liste nach Herkunft/Funktion. Darunter optional die Drei-Spalten-Besetzung und das Zeilenformat.'
                    : scopeId === 'schuelervertretung'
                      ? 'Technische Zuordnung zuerst. Plätze besetzen und Zeilenformat liegen darunter.'
                      : 'Tabellenansicht – bearbeiten, importieren, Microsoft 365. Struktur und Canvas zeigen dieselbe Welt anders.';
            destroyCanvas();
            orgHost.replaceChildren();
            if (typeof opts.onRefreshTable === 'function') opts.onRefreshTable();
        } else if (mode === STAMMDATEN_VIEW_ORG) {
            lead.textContent =
                scopeId === 'schueler'
                    ? 'Struktur nach Klassen – Schüler:innen hängen an ihrer Klasse. Gesamtschule: Organigramm.'
                    : scopeId === 'eltern'
                      ? 'Struktur nach Klassen – Eltern über ihre Kinder. Gesamtschule: Organigramm.'
                    : scopeId === 'lehrer'
                      ? 'Struktur der Lehrkräfte – Klick öffnet die Person. Gesamtschule: Organigramm.'
                      : scopeId === 'sga'
                        ? 'Struktur nach Funktion – Lehrer-, Schüler- und Elternvertretung. Klick öffnet die Person.'
                        : scopeId === 'schuelervertretung'
                          ? 'Struktur der Schülervertretung – Rolle und Klasse je Platz. Klick öffnet die Person.'
                          : 'Struktur nach Abschlussjahr und Klasse – Klick auf Klasse oder Klassenvorstand öffnet Details.';
            destroyCanvas();
            renderOrgView();
        } else {
            lead.textContent =
                'Canvas nur für ' +
                scopeLabel +
                ' – verschieben und zoomen. Gesamtschule bleibt im Organigramm.';
            orgHost.replaceChildren();
            renderCanvasView();
        }
    }

    toggleSlot.replaceChildren(
        buildStammdatenViewToggle({
            scopeId: scopeId,
            mode: viewMode,
            onChange: function (mode) {
                writeStammdatenViewMode(scopeId, mode);
                applyMode(mode);
            }
        })
    );

    applyMode(viewMode);

    return {
        refresh: function () {
            viewMode = readStammdatenViewMode(scopeId);
            applyMode(viewMode);
        },
        scopeId: scopeId
    };
}

/**
 * Verdrahtet Klassen / Lehrer / Schüler / SGA / Schülervertretung am Tenant-Kontext.
 * @param {Record<string, any>} ctx
 */
export function wireTenantListDualViews(ctx) {
    if (!ctx || typeof document === 'undefined') return;

    function sharedOpts(scopeId, panel, tableWrap, refreshTable, tableModeEls) {
        const base = {
            panel: panel,
            scopeId: scopeId,
            tableWrap: tableWrap,
            tableModeEls: tableModeEls,
            getSettings: function () {
                return typeof ctx.load === 'function' ? ctx.load() || {} : {};
            },
            saveSettings: function (next) {
                if (typeof ctx.save === 'function') ctx.save(next);
            },
            scheduleAutoSave: typeof ctx.scheduleAutoSave === 'function' ? ctx.scheduleAutoSave : undefined,
            onRefreshTable: refreshTable,
            onOpenPerson: function (row, opts) {
                if (typeof ctx.openStammdatenPersonDrawer === 'function') {
                    return ctx.openStammdatenPersonDrawer(row, opts);
                }
                return null;
            },
            onOpenClass: function (row) {
                if (typeof ctx.openClassM365Drawer === 'function') {
                    return ctx.openClassM365Drawer(row);
                }
                return null;
            }
        };
        if (scopeId === 'eltern') {
            base.getListFilter = function () {
                if (typeof ctx.getElternListFilter === 'function') return ctx.getElternListFilter();
                return {
                    q: ctx.elternFilterQ || '',
                    klasse: ctx.elternFilterKlasse || ''
                };
            };
        }
        return base;
    }

    function mainTableWrap(panel, ariaLabel) {
        if (!panel) return null;
        const exact = ariaLabel
            ? panel.querySelector('.teachers-table-wrap[aria-label="' + ariaLabel + '"]')
            : null;
        if (exact) return exact;
        const byBody =
            panel.querySelector('#tenantClassesTableBody') ||
            panel.querySelector('#tenantTeachersTableBody') ||
            panel.querySelector('#tenantStudentsTableBody') ||
            panel.querySelector('#tenantSgaTableBody') ||
            panel.querySelector('#tenantStudentCouncilTableBody');
        if (byBody) {
            return byBody.closest('.teachers-table-wrap') || byBody.closest('div');
        }
        return panel.querySelector('.teachers-table-wrap');
    }

    /**
     * Primärtabelle + optionale Spalten-/Platz-Folds als eine Tabellenansicht.
     * @param {HTMLElement} panel
     * @param {string} _boardSel
     * @param {string} tableAria
     */
    function boardTableModeEls(panel, _boardSel, tableAria) {
        const stack = panel.querySelector('[data-stammdaten-table-stack]');
        if (stack) return [/** @type {HTMLElement} */ (stack)];
        const table = mainTableWrap(panel, tableAria);
        return table ? [table] : [];
    }

    const panelKlassen = document.getElementById('panelMainKlassen');
    if (panelKlassen) {
        ctx.klassenDualRef = mountStammdatenListDualView(
            sharedOpts(
                'klassen',
                panelKlassen,
                mainTableWrap(panelKlassen, 'Klassenliste als Tabelle'),
                function () {
                    if (typeof ctx.renderClassesTableFromTextarea === 'function') {
                        ctx.renderClassesTableFromTextarea();
                    }
                }
            )
        );
    }

    const panelLehrer = document.getElementById('panelMainLehrer');
    if (panelLehrer) {
        ctx.lehrerDualRef = mountStammdatenListDualView(
            sharedOpts(
                'lehrer',
                panelLehrer,
                mainTableWrap(panelLehrer, 'Lehrerliste als Tabelle'),
                function () {
                    if (typeof ctx.renderTeachersTableFromTextarea === 'function') {
                        ctx.renderTeachersTableFromTextarea();
                    }
                }
            )
        );
    }

    const panelSchueler = document.getElementById('panelStudentsData');
    if (panelSchueler) {
        ctx.schuelerDualRef = mountStammdatenListDualView(
            sharedOpts(
                'schueler',
                panelSchueler,
                mainTableWrap(panelSchueler, 'Schülerliste als Tabelle'),
                function () {
                    if (typeof ctx.renderStudentsTableFromTextarea === 'function') {
                        ctx.renderStudentsTableFromTextarea();
                    }
                }
            )
        );
    }

    const panelEltern = document.getElementById('panelMainEltern');
    if (panelEltern) {
        ctx.elternDualRef = mountStammdatenListDualView(
            sharedOpts(
                'eltern',
                panelEltern,
                mainTableWrap(panelEltern, 'Elternliste'),
                function () {
                    if (typeof ctx.renderElternPanel === 'function') ctx.renderElternPanel();
                },
                [
                    document.getElementById('tenantElternListeWrap'),
                    document.getElementById('tenantElternKlassenWrap')
                ].filter(Boolean)
            )
        );
    }

    const panelSga = document.getElementById('panelMainSga');
    if (panelSga) {
        const sgaEls = boardTableModeEls(panelSga, '#tenantSgaBoard', 'SGA-Mitglieder als Tabelle');
        ctx.sgaDualRef = mountStammdatenListDualView(
            sharedOpts(
                'sga',
                panelSga,
                sgaEls[0] || mainTableWrap(panelSga, 'SGA-Mitglieder als Tabelle'),
                function () {
                    if (typeof ctx.renderSgaTableFromTextarea === 'function') {
                        ctx.renderSgaTableFromTextarea();
                    }
                    if (typeof ctx.renderSgaBoard === 'function') ctx.renderSgaBoard();
                },
                sgaEls
            )
        );
    }

    const panelSv = document.getElementById('panelStudentCouncilData');
    if (panelSv) {
        const svEls = boardTableModeEls(
            panelSv,
            '#tenantStudentCouncilPickBoard',
            'Schülervertretung als Tabelle'
        );
        ctx.schuelervertretungDualRef = mountStammdatenListDualView(
            sharedOpts(
                'schuelervertretung',
                panelSv,
                svEls[0] || mainTableWrap(panelSv, 'Schülervertretung als Tabelle'),
                function () {
                    if (typeof ctx.renderStudentCouncilTableFromTextarea === 'function') {
                        ctx.renderStudentCouncilTableFromTextarea();
                    }
                    if (typeof ctx.renderStudentCouncilPickBoard === 'function') {
                        ctx.renderStudentCouncilPickBoard();
                    }
                },
                svEls
            )
        );
    }

    [
        'tabMainKlassen',
        'tabMainLehrer',
        'tabMainSchueler',
        'tabMainEltern',
        'tabMainSga',
        'tabMainSchuelervertretung'
    ].forEach(function (tabId) {
        const tab = document.getElementById(tabId);
        if (!tab) return;
        tab.addEventListener('click', function () {
            if (tabId === 'tabMainKlassen' && ctx.klassenDualRef) ctx.klassenDualRef.refresh();
            if (tabId === 'tabMainLehrer' && ctx.lehrerDualRef) ctx.lehrerDualRef.refresh();
            if (tabId === 'tabMainSchueler' && ctx.schuelerDualRef) ctx.schuelerDualRef.refresh();
            if (tabId === 'tabMainEltern' && ctx.elternDualRef) ctx.elternDualRef.refresh();
            if (tabId === 'tabMainSga' && ctx.sgaDualRef) ctx.sgaDualRef.refresh();
            if (tabId === 'tabMainSchuelervertretung' && ctx.schuelervertretungDualRef) {
                ctx.schuelervertretungDualRef.refresh();
            }
        });
    });
}

export default {
    mountStammdatenListDualView,
    wireTenantListDualViews
};

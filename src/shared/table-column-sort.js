/**
 * Generische Spaltensortierung für App-Tabellen (DOM-basiert).
 * Opt-out: data-ms365-sort="0"
 * Native Stammdaten-Sort (data-sort-key / is-sortable) bleibt unangetastet.
 */
import { MS365_DATA_TABLE_SEL } from './table-column-resize.js';

const SKIP_TH =
    '.action-cell, .ts-status-col, .ms365-no-sort, [data-ms365-sort="0"], .fr-table__chevron, .lfr-table__chevron, .akt-table__chevron, .sa-table__chevron, .srdp-table__chevron';

/** @type {WeakMap<HTMLTableElement, { key: string, dir: 1|-1 }>} */
const state = typeof WeakMap !== 'undefined' ? new WeakMap() : null;

/**
 * @param {HTMLTableCellElement|null|undefined} td
 * @returns {string}
 */
function cellSortText(td) {
    if (!td) return '';
    const field = td.querySelector('input, select, textarea');
    if (field) {
        if (field instanceof HTMLInputElement || field instanceof HTMLTextAreaElement) {
            return String(field.value || '')
                .replace(/\s+/g, ' ')
                .trim()
                .toLowerCase();
        }
        if (field instanceof HTMLSelectElement) {
            return String(field.value || field.options[field.selectedIndex]?.text || '')
                .replace(/\s+/g, ' ')
                .trim()
                .toLowerCase();
        }
    }
    return String(td.innerText || td.textContent || '')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();
}

/**
 * @param {string} a
 * @param {string} b
 * @returns {number}
 */
function compareSortValues(a, b) {
    const na = Number(String(a).replace(',', '.').replace(/[^\d.-]/g, ''));
    const nb = Number(String(b).replace(',', '.').replace(/[^\d.-]/g, ''));
    const aNum = String(a).trim() !== '' && Number.isFinite(na) && /^-?\d/.test(String(a).trim());
    const bNum = String(b).trim() !== '' && Number.isFinite(nb) && /^-?\d/.test(String(b).trim());
    if (aNum && bNum && na !== nb) return na < nb ? -1 : 1;
    if (a < b) return -1;
    if (a > b) return 1;
    return 0;
}

/**
 * @param {HTMLTableCellElement} th
 * @param {number} index
 * @returns {string}
 */
function thSortKey(th, index) {
    return (
        String(
            th.getAttribute('data-ms365-sort-key') ||
                th.getAttribute('data-sort-key') ||
                th.dataset.label ||
                ''
        ).trim() ||
        'i:' + index
    );
}

/**
 * @param {HTMLTableElement} table
 * @param {number} colIndex
 * @param {1|-1} dir
 */
function applySort(table, colIndex, dir) {
    const body = table.tBodies && table.tBodies[0];
    if (!body) return;
    const rows = Array.from(body.rows);
    rows.sort(function (ra, rb) {
        const cmp = compareSortValues(
            cellSortText(ra.cells[colIndex]),
            cellSortText(rb.cells[colIndex])
        );
        return cmp * dir;
    });
    const frag = document.createDocumentFragment();
    rows.forEach(function (r) {
        frag.appendChild(r);
    });
    body.appendChild(frag);
}

/**
 * @param {HTMLTableElement} table
 * @param {string} [activeKey]
 * @param {1|-1} [dir]
 */
function paintSortIndicators(table, activeKey, dir) {
    const head = table.tHead && table.tHead.rows[0];
    if (!head) return;
    Array.from(head.cells).forEach(function (th, i) {
        if (th.matches(SKIP_TH)) return;
        const label = String(th.textContent || '')
            .replace(/\s*[▲▼]\s*$/u, '')
            .replace(/\s+/g, ' ')
            .trim();
        if (!label) return;
        th.classList.add('is-sortable');
        th.setAttribute('role', 'columnheader');
        if (!th.getAttribute('title')) th.setAttribute('title', 'Klicken: Sortieren');
        let ind = th.querySelector('.teachers-sort-ind, .ms365-sort-ind');
        if (!ind) {
            ind = document.createElement('span');
            ind.className = 'ms365-sort-ind teachers-sort-ind';
            ind.setAttribute('aria-hidden', 'true');
            th.appendChild(ind);
        }
        const key = thSortKey(th, i);
        if (activeKey && key === activeKey && dir) {
            th.setAttribute('aria-sort', dir === 1 ? 'ascending' : 'descending');
            ind.textContent = dir === 1 ? ' ▲' : ' ▼';
        } else if (!activeKey) {
            /* nur Klassen setzen */
        } else {
            th.removeAttribute('aria-sort');
            ind.textContent = '';
        }
    });
}

/**
 * @param {HTMLTableElement|null|undefined} table
 */
export function ensureTableColumnSort(table) {
    if (!table || !table.tHead || !table.tHead.rows[0]) return;
    if (table.getAttribute('data-ms365-sort') === '0') return;
    if (table.classList.contains('pw-plan') || table.classList.contains('pw-cal')) return;
    // Matrizen / Fachraster: Spalten sortieren zerstört die Semantik
    if (
        table.classList.contains('sa-fm-table') ||
        /\b(matrix|perm-matrix|grant-matrix|access-matrix)\b/i.test(String(table.className || ''))
    ) {
        return;
    }
    // Kursteams: eigene Sort-Header
    if (table.querySelector('th.kt-sortable-th')) return;
    // Stammdaten / native Sort-Keys: bestehende Logik behalten
    if (
        table.querySelector(
            'th.is-sortable[data-sort-key], th.is-sortable[data-arge-field], th.is-sortable[data-teacher-field], th.is-sortable[data-student-field], th.is-sortable[data-class-field]'
        )
    ) {
        return;
    }

    const prev = state ? state.get(table) : null;
    paintSortIndicators(table, prev && prev.key, prev && prev.dir);

    if (table.dataset.ms365SortWired === '1') return;
    table.dataset.ms365SortWired = '1';

    table.addEventListener('click', function (ev) {
        const t = ev.target instanceof Element ? ev.target : null;
        if (!t) return;
        if (t.closest('.ms365-col-resize')) return;
        const th = /** @type {HTMLTableCellElement|null} */ (t.closest('thead th'));
        if (!th || !table.tHead || !table.tHead.contains(th)) return;
        if (th.matches(SKIP_TH)) return;
        if (!th.classList.contains('is-sortable')) return;

        const index = th.cellIndex;
        const key = thSortKey(th, index);
        const cur = state ? state.get(table) : null;
        /** @type {1|-1} */
        let dir = 1;
        if (cur && cur.key === key) dir = /** @type {1|-1} */ (cur.dir === 1 ? -1 : 1);
        if (state) state.set(table, { key, dir });
        applySort(table, index, dir);
        paintSortIndicators(table, key, dir);
    });
}

/**
 * @param {ParentNode} [root]
 */
export function wireTableColumnSort(root) {
    const scope = root && root.querySelectorAll ? root : document;
    scope.querySelectorAll(MS365_DATA_TABLE_SEL).forEach(function (table) {
        ensureTableColumnSort(/** @type {HTMLTableElement} */ (table));
    });
}

export default { ensureTableColumnSort, wireTableColumnSort };

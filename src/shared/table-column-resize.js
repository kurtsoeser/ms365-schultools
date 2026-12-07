/**
 * Zentrale Spaltenbreiten für App-Tabellen (.teachers-table u. a.).
 * Ziehen: nur diese Spalte; Doppelklick auf den Griff: Auto-Fit (wie Excel).
 * Ohne gespeicherte Breiten: einmalig Inhalt optimal einmessen.
 */
const STORAGE_KEY = 'ms365-table-col-widths-v4';
const MIN_W = 56;
const MAX_W = 720;
const HANDLE_CLASS = 'ms365-col-resize';
/** Daten-Tabellen in Schultools + Stammdaten (Kalender/Plan-Layouts bewusst ausgenommen). */
export const MS365_DATA_TABLE_SEL = [
    'table.ms365-data-table',
    'table.teachers-table',
    'table.utk-table',
    'table[data-ms365-col-resize]:not([data-ms365-col-resize="0"])',
    'table.fr-table',
    'table.lfr-table',
    'table.akt-table',
    'table.sa-table',
    'table.srdp-table',
    'table.pw-table',
    'table.ein-table',
    'table.eb-table',
    'table.km-table',
    'table.wz-table',
    'table.ssp-table',
    'table.ta-table',
    'table.da-table',
    'table.tm-table',
    'table.dash-hygiene-table',
    'table.lgr-table',
    'table.gz-table',
    'table.kc-table',
    'table.wtg-table',
    'table.kv-class-table',
    'table.rr-table',
    'table.ag-table',
    'table.wsm-table',
    'table.sp-table',
    'table.data-table',
    'table.fr-kl-admin__table',
    'table.schul-org-edit-table',
    'table.gi-people-table',
    'table.nc-map-table',
    'table.srdp-termine__table',
    'table.slg-deviation-table',
    'table.slg-import-table',
    'table.mr-diff-table',
    'table.ktpl-diff-table',
    'table.fr-test-table',
    'table.su-browse-table',
    /* Kursteams u. a.: oft ohne feste CSS-Klasse */
    '.table-container > table',
    '#dataTable',
    '#editableDataTable'
].join(', ');
const TABLE_SEL = MS365_DATA_TABLE_SEL;
const PAD_X = 28;

/** @type {WeakSet<HTMLTableElement>} */
const wired = typeof WeakSet !== 'undefined' ? new WeakSet() : null;
/** @type {WeakSet<HTMLTableElement>} */
const autoFitted = typeof WeakSet !== 'undefined' ? new WeakSet() : null;

function readStore() {
    try {
        const raw = localStorage.getItem(STORAGE_KEY);
        const parsed = raw ? JSON.parse(raw) : null;
        return parsed && typeof parsed === 'object' ? parsed : {};
    } catch {
        return {};
    }
}

function writeStore(store) {
    try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(store || {}));
    } catch {
        /* ignore */
    }
}

/**
 * @param {HTMLTableElement} table
 * @returns {string}
 */
function tableKey(table) {
    const explicit = String(table.getAttribute('data-col-resize-key') || '').trim();
    if (explicit) return explicit;
    if (table.id) return 'id:' + table.id;
    const panel = table.closest('[id]');
    const panelId = panel && panel.id ? panel.id : '';
    const label = String(table.getAttribute('aria-label') || '')
        .trim()
        .slice(0, 60);
    if (panelId && label) return panelId + '|' + label;
    if (panelId) return 'panel:' + panelId;
    if (label) return 'aria:' + label;
    return 'anon:' + String(table.className || 'table').slice(0, 40);
}

/**
 * @param {HTMLTableCellElement} th
 * @param {number} index
 */
function colKey(th, index) {
    const fromData = String(
        th.getAttribute('data-col-key') ||
            th.dataset.sortKey ||
            th.dataset.argeField ||
            th.dataset.utkField ||
            ''
    ).trim();
    if (fromData) return fromData;
    if (th.classList.contains('action-cell')) return 'action';
    if (th.classList.contains('ts-status-col')) return 'm365';
    const label = String(th.dataset.label || th.textContent || '')
        .replace(/\s*[▲▼]\s*$/u, '')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();
    return label ? 'h:' + label.slice(0, 40) : 'i:' + index;
}

/**
 * @param {HTMLTableElement} table
 * @returns {HTMLTableColElement[]}
 */
function ensureColgroup(table) {
    const headRow = table.tHead && table.tHead.rows[0];
    const n = headRow ? headRow.cells.length : 0;
    if (!n) return [];
    let group = table.querySelector('colgroup[data-ms365-col-resize="1"]');
    if (!group) {
        group = document.createElement('colgroup');
        group.setAttribute('data-ms365-col-resize', '1');
        table.insertBefore(group, table.firstChild);
    }
    while (group.children.length < n) {
        group.appendChild(document.createElement('col'));
    }
    while (group.children.length > n) {
        group.removeChild(group.lastChild);
    }
    return Array.from(group.children);
}

/**
 * @param {HTMLTableColElement} col
 * @returns {number}
 */
function readColPx(col) {
    const w = parseFloat(col && col.style.width);
    return Number.isFinite(w) && w > 0 ? w : 0;
}

/**
 * @param {HTMLTableElement} table
 * @param {HTMLTableColElement[]} cols
 */
function syncTableWidthFromCols(table, cols) {
    let sum = 0;
    cols.forEach(function (c) {
        sum += readColPx(c) || MIN_W;
    });
    const px = Math.round(sum);
    table.style.width = px + 'px';
    table.style.minWidth = px + 'px';
    table.style.maxWidth = 'none';
}

/**
 * @param {HTMLElement} el
 * @returns {number}
 */
function measureNodeWidth(el) {
    if (!el) return 0;
    try {
        const rect = el.getBoundingClientRect();
        if (rect && rect.width) return rect.width;
    } catch {
        /* ignore */
    }
    return 0;
}

/**
 * Optimale Spaltenbreite aus Kopf + sichtbaren Zellen (Excel-ähnlich).
 * @param {HTMLTableElement} table
 * @param {number} index
 * @returns {number}
 */
function measureColumnFitWidth(table, index) {
    const headRow = table.tHead && table.tHead.rows[0];
    if (!headRow || !headRow.cells[index]) return MIN_W;
    const th = headRow.cells[index];
    let max = 0;

    const probe = document.createElement('span');
    probe.style.cssText =
        'position:absolute;left:-9999px;top:0;visibility:hidden;white-space:nowrap;font:inherit;';
    const sampleFont = window.getComputedStyle(th);
    probe.style.font = sampleFont.font || sampleFont.fontSize + ' ' + sampleFont.fontFamily;
    document.body.appendChild(probe);

    function measureText(text) {
        const t = String(text || '')
            .replace(/\s*[▲▼]\s*$/u, '')
            .replace(/\s+/g, ' ')
            .trim();
        if (!t) return 0;
        probe.textContent = t;
        return probe.offsetWidth || 0;
    }

    max = Math.max(max, measureText(th.dataset.label || th.textContent) + PAD_X);

    const rows = table.tBodies[0] ? Array.from(table.tBodies[0].rows) : [];
    const limit = Math.min(rows.length, 80);
    for (let r = 0; r < limit; r++) {
        const cell = rows[r].cells[index];
        if (!cell) continue;
        const btn = cell.querySelector(
            '.ts-row-menu__trigger, .ts-status--btn, button, .mini-btn, code, a'
        );
        if (btn) {
            max = Math.max(max, measureNodeWidth(/** @type {HTMLElement} */ (btn)) + PAD_X);
        }
        const text = (cell.innerText || cell.textContent || '').replace(/\s+/g, ' ').trim();
        if (text) max = Math.max(max, measureText(text) + PAD_X);
        else max = Math.max(max, measureNodeWidth(cell));
    }

    probe.remove();

    if (th.classList.contains('action-cell')) {
        max = Math.max(max, 76);
    }
    if (th.classList.contains('ts-status-col')) {
        max = Math.max(max, 140);
    }
    return Math.min(MAX_W, Math.max(MIN_W, Math.ceil(max)));
}

/**
 * @param {HTMLTableElement} table
 * @param {number} index
 * @param {number} widthPx
 */
function setColumnWidth(table, index, widthPx) {
    const headRow = table.tHead && table.tHead.rows[0];
    if (!headRow || !headRow.cells[index]) return;
    const cols = ensureColgroup(table);
    const col = cols[index];
    const th = headRow.cells[index];
    const px = Math.min(MAX_W, Math.max(MIN_W, Math.round(widthPx)));
    if (col) {
        col.style.width = px + 'px';
        col.style.minWidth = px + 'px';
    }
    th.style.width = px + 'px';
    th.style.minWidth = px + 'px';
    table.style.tableLayout = 'fixed';
    table.classList.add('is-col-resized');
    syncTableWidthFromCols(table, cols);
}

/**
 * @param {HTMLTableElement} table
 * @param {number} index
 */
function autofitColumn(table, index) {
    const w = measureColumnFitWidth(table, index);
    setColumnWidth(table, index, w);
}

/**
 * @param {HTMLTableElement} table
 */
function autofitAllColumns(table) {
    const headRow = table.tHead && table.tHead.rows[0];
    if (!headRow) return;
    freezeAllColumnWidths(table);
    Array.from(headRow.cells).forEach(function (_th, i) {
        autofitColumn(table, i);
    });
    persistAllWidths(table);
    if (autoFitted) autoFitted.add(table);
}

/**
 * @param {HTMLTableElement} table
 * @returns {HTMLTableColElement[]}
 */
function freezeAllColumnWidths(table) {
    const headRow = table.tHead && table.tHead.rows[0];
    if (!headRow) return [];
    const cols = ensureColgroup(table);
    Array.from(headRow.cells).forEach(function (cell, i) {
        const c = cols[i];
        if (!c) return;
        const cw = Math.round(cell.getBoundingClientRect().width || readColPx(c) || 120);
        const px = Math.min(MAX_W, Math.max(MIN_W, cw));
        c.style.width = px + 'px';
        c.style.minWidth = px + 'px';
        cell.style.width = px + 'px';
        cell.style.minWidth = px + 'px';
    });
    table.style.tableLayout = 'fixed';
    table.classList.add('is-col-resized');
    syncTableWidthFromCols(table, cols);
    return cols;
}

/**
 * @param {HTMLTableElement} table
 */
function applyStoredWidths(table) {
    const headRow = table.tHead && table.tHead.rows[0];
    if (!headRow) return false;
    const store = readStore()[tableKey(table)] || {};
    const keys = Object.keys(store);
    if (!keys.length) return false;

    const cols = freezeAllColumnWidths(table);
    Array.from(headRow.cells).forEach(function (th, i) {
        const w = Number(store[colKey(th, i)]);
        if (!Number.isFinite(w) || w < MIN_W) return;
        const px = Math.min(MAX_W, Math.round(w));
        if (cols[i]) {
            cols[i].style.width = px + 'px';
            cols[i].style.minWidth = px + 'px';
        }
        th.style.width = px + 'px';
        th.style.minWidth = px + 'px';
    });
    syncTableWidthFromCols(table, cols);
    return true;
}

/**
 * @param {HTMLTableElement} table
 */
function persistAllWidths(table) {
    const headRow = table.tHead && table.tHead.rows[0];
    if (!headRow) return;
    const cols = ensureColgroup(table);
    const all = readStore();
    const tk = tableKey(table);
    /** @type {Record<string, number>} */
    const row = {};
    Array.from(headRow.cells).forEach(function (th, i) {
        const px = readColPx(cols[i]) || Math.round(th.getBoundingClientRect().width);
        if (px >= MIN_W) row[colKey(th, i)] = Math.round(px);
    });
    all[tk] = row;
    writeStore(all);
}

/**
 * @param {HTMLTableCellElement} th
 * @param {HTMLTableElement} table
 * @param {number} index
 */
function ensureHandle(th, table, index) {
    let handle = th.querySelector('.' + HANDLE_CLASS);
    if (!handle) {
        handle = document.createElement('span');
        handle.className = HANDLE_CLASS;
        handle.setAttribute('aria-hidden', 'true');
        handle.title = 'Ziehen: Breite · Doppelklick: optimal';
        th.appendChild(handle);
    }
    if (handle.dataset.bound === '1') return;
    handle.dataset.bound = '1';

    handle.addEventListener('click', function (ev) {
        ev.preventDefault();
        ev.stopPropagation();
    });
    handle.addEventListener('dblclick', function (ev) {
        ev.preventDefault();
        ev.stopPropagation();
        autofitColumn(table, index);
        persistAllWidths(table);
    });
    handle.addEventListener('mousedown', function (ev) {
        if (ev.button !== 0) return;
        // Doppelklick-Sequenz nicht als Drag starten
        if (ev.detail > 1) {
            ev.preventDefault();
            ev.stopPropagation();
            return;
        }
        ev.preventDefault();
        ev.stopPropagation();

        const cols = freezeAllColumnWidths(table);
        const col = cols[index];
        const startX = ev.clientX;
        const startW = Math.max(MIN_W, readColPx(col) || th.getBoundingClientRect().width || 120);
        const startTableW = cols.reduce(function (sum, c) {
            return sum + (readColPx(c) || MIN_W);
        }, 0);

        table.classList.add('is-col-resizing');
        document.body.classList.add('ms365-col-resizing');

        function onMove(e) {
            const next = Math.min(MAX_W, Math.max(MIN_W, startW + (e.clientX - startX)));
            if (col) {
                col.style.width = next + 'px';
                col.style.minWidth = next + 'px';
            }
            th.style.width = next + 'px';
            th.style.minWidth = next + 'px';
            const tableW = Math.round(startTableW - startW + next);
            table.style.width = tableW + 'px';
            table.style.minWidth = tableW + 'px';
        }
        function onUp(e) {
            document.removeEventListener('mousemove', onMove, true);
            document.removeEventListener('mouseup', onUp, true);
            table.classList.remove('is-col-resizing');
            document.body.classList.remove('ms365-col-resizing');
            const finalW = Math.min(MAX_W, Math.max(MIN_W, startW + (e.clientX - startX)));
            setColumnWidth(table, index, finalW);
            persistAllWidths(table);
        }
        document.addEventListener('mousemove', onMove, true);
        document.addEventListener('mouseup', onUp, true);
    });
}

/**
 * @param {HTMLTableElement|null|undefined} table
 */
export function ensureTableColumnResize(table) {
    if (!table || !table.tHead || !table.tHead.rows[0]) return;
    if (document.body.classList.contains('ms365-col-resizing')) return;
    if (
        table.getAttribute('data-ms365-no-col-resize') === '1' ||
        table.getAttribute('data-ms365-col-resize') === '0'
    ) {
        return;
    }
    if (table.classList.contains('pw-plan') || table.classList.contains('pw-cal')) return;

    const hadStore = applyStoredWidths(table);
    if (!hadStore) {
        const already = autoFitted && autoFitted.has(table);
        if (!already) {
            // Einmalig Inhalt einmessen (Standard = optimal)
            requestAnimationFrame(function () {
                if (!table.isConnected) return;
                if (Object.keys(readStore()[tableKey(table)] || {}).length) return;
                autofitAllColumns(table);
            });
        }
    }

    const headRow = table.tHead.rows[0];
    Array.from(headRow.cells).forEach(function (th, i) {
        if (!th.style.position) th.style.position = 'relative';
        ensureHandle(th, table, i);
    });
    if (wired) wired.add(table);
    else table.dataset.colResizeWired = '1';
}

/**
 * @param {ParentNode} [root]
 */
export function wireTableColumnResize(root) {
    if (document.body.classList.contains('ms365-col-resizing')) return;
    const scope = root && root.querySelectorAll ? root : document;
    scope.querySelectorAll(TABLE_SEL).forEach(function (table) {
        ensureTableColumnResize(/** @type {HTMLTableElement} */ (table));
    });
}

let observerStarted = false;
let observerTimer = 0;

/**
 * @param {ParentNode} [root]
 */
export function initTableColumnResize(root) {
    wireTableColumnResize(root || document);
    if (observerStarted || typeof MutationObserver === 'undefined') return;
    observerStarted = true;
    const obs = new MutationObserver(function () {
        if (document.body.classList.contains('ms365-col-resizing')) return;
        if (observerTimer) window.clearTimeout(observerTimer);
        observerTimer = window.setTimeout(function () {
            observerTimer = 0;
            wireTableColumnResize(document);
        }, 80);
    });
    obs.observe(document.documentElement, { childList: true, subtree: true });
}

export default {
    MS365_DATA_TABLE_SEL,
    ensureTableColumnResize,
    wireTableColumnResize,
    initTableColumnResize
};

if (typeof window !== 'undefined') {
    window.ms365EnsureTableColumnResize = ensureTableColumnResize;
    window.ms365InitTableColumnResize = initTableColumnResize;
}

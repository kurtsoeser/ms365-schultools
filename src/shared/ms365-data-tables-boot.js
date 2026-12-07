/**
 * Einheitliche Daten-Tabellen: Spaltenbreite, Sortierung, Doppelklick-Öffnen.
 * Wird global (Auth-UI / Tool-Chrome) gebootet; MutationObserver greift bei Re-Renders.
 */
import { MS365_DATA_TABLE_SEL, ensureTableColumnResize } from './table-column-resize.js';
import { ensureTableColumnSort } from './table-column-sort.js';
import { ensureTableRowActivate } from './table-row-activate.js';

let booted = false;
let enhanceTimer = 0;

function ensureSharedStylesheet() {
    if (typeof document === 'undefined') return;
    if (document.getElementById('ms365DataTablesCss')) return;
    const link = document.createElement('link');
    link.id = 'ms365DataTablesCss';
    link.rel = 'stylesheet';
    // Nach Tool-CSS einhängen, damit Hover/Sort-Cursor gewinnen
    try {
        const u = new URL('./ms365-data-tables.css', import.meta.url);
        link.href = u.href;
    } catch {
        link.href = '../src/shared/ms365-data-tables.css';
    }
    document.head.appendChild(link);
}

/**
 * @param {ParentNode} [root]
 */
export function enhanceMs365DataTables(root) {
    const scope = root && root.querySelectorAll ? root : document;
    scope.querySelectorAll(MS365_DATA_TABLE_SEL).forEach(function (node) {
        const table = /** @type {HTMLTableElement} */ (node);
        if (!table || !table.tHead) return;
        table.classList.add('ms365-data-table');
        ensureTableColumnResize(table);
        ensureTableColumnSort(table);
        ensureTableRowActivate(table);
    });
}

function scheduleEnhance() {
    if (enhanceTimer) window.clearTimeout(enhanceTimer);
    enhanceTimer = window.setTimeout(function () {
        enhanceTimer = 0;
        if (document.body && document.body.classList.contains('ms365-col-resizing')) return;
        enhanceMs365DataTables(document);
    }, 90);
}

/**
 * @returns {boolean}
 */
export function bootMs365DataTables() {
    if (typeof document === 'undefined') return false;
    ensureSharedStylesheet();
    enhanceMs365DataTables(document);
    if (booted) return true;
    booted = true;

    if (typeof MutationObserver !== 'undefined') {
        const obs = new MutationObserver(function () {
            scheduleEnhance();
        });
        obs.observe(document.documentElement, { childList: true, subtree: true });
    }

    try {
        window.ms365EnhanceDataTables = enhanceMs365DataTables;
        window.ms365BootDataTables = bootMs365DataTables;
    } catch {
        /* ignore */
    }
    return true;
}

export { MS365_DATA_TABLE_SEL };

export default { bootMs365DataTables, enhanceMs365DataTables, MS365_DATA_TABLE_SEL };

/* Auto-Boot: reicht, wenn die Seite das Modul lädt (Auth-UI oder eigener Script-Tag). */
try {
    if (typeof document !== 'undefined') {
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', function () {
                bootMs365DataTables();
            });
        } else {
            bootMs365DataTables();
        }
    }
} catch {
    /* ignore */
}

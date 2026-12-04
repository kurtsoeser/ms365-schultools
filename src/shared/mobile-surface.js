/**
 * Mobile Surface boot: Card-Tables (data-label), Scroll-Hints, MutationObserver.
 * @see docs/mobile-enduser-strategie.md
 */

export const MS_PHONE_MQ = '(max-width: 720px)';

const TABLE_WRAP_SELECTOR = [
    '.ms-table-scroll',
    '.ein-table-wrap',
    '.eb-table-wrap',
    '.km-table-wrap',
    '.ku-table-wrap',
    '.ag-table-wrap',
    '.fr-table-wrap',
    '.lfr-table-wrap',
    '.sa-table-wrap',
    '.akt-table-wrap',
    '.pw-table-wrap',
    '.srdp-table-wrap',
    '.wz-table-wrap',
    '.ta-table-wrap',
    '.est-table-wrap',
    '.rp-table-wrap',
    '.on-table-wrap',
    '.table-container',
    '[class$="-table-wrap"]'
].join(',');

const CARD_TABLE_SELECTOR = [
    'table.ms-table-cards',
    'table.ein-table',
    'table.eb-table',
    'table.km-table',
    'table.ku-table',
    'table.ag-table',
    'table.fr-table',
    'table.lfr-table',
    'table.ta-table',
    'table.est-table',
    'table.wz-table',
    'table.pw-table',
    'table.srdp-table'
].join(',');

function isPhone() {
    try {
        return typeof window !== 'undefined' && window.matchMedia && window.matchMedia(MS_PHONE_MQ).matches;
    } catch {
        return false;
    }
}

/**
 * Setzt data-label aus thead-Zellen, wenn noch nicht gesetzt.
 * @param {HTMLTableElement} table
 */
export function applyTableDataLabels(table) {
    if (!table || table.tagName !== 'TABLE') return;
    const headCells = table.querySelectorAll('thead th');
    if (!headCells.length) return;
    const labels = Array.prototype.map.call(headCells, (th) => String(th.textContent || '').trim());
    table.querySelectorAll('tbody tr').forEach((tr) => {
        const cells = tr.children;
        for (let i = 0; i < cells.length; i++) {
            const td = cells[i];
            if (td.tagName !== 'TD') continue;
            if (td.hasAttribute('data-label')) continue;
            const label = labels[i] || '';
            if (label) td.setAttribute('data-label', label);
        }
    });
}

/**
 * @param {ParentNode} [root]
 */
export function enhanceMobileTables(root) {
    const scope = root && root.querySelectorAll ? root : document;
    if (!isPhone()) {
        scope.querySelectorAll(TABLE_WRAP_SELECTOR).forEach((wrap) => {
            wrap.classList.remove('ms-table-scroll', 'ms-table-scroll--hint');
        });
        return;
    }

    scope.querySelectorAll(TABLE_WRAP_SELECTOR).forEach((wrap) => {
        wrap.classList.add('ms-table-scroll', 'ms-table-scroll--hint');
        const table = wrap.querySelector('table');
        if (!table) return;
        const colCount = table.querySelectorAll('thead th').length;
        if (colCount >= 3) {
            table.classList.add('ms-table-cards');
            applyTableDataLabels(table);
        }
    });

    scope.querySelectorAll(CARD_TABLE_SELECTOR).forEach((table) => {
        table.classList.add('ms-table-cards');
        applyTableDataLabels(table);
    });
}

let observer = null;
let scheduled = false;

function scheduleEnhance() {
    if (scheduled) return;
    scheduled = true;
    requestAnimationFrame(() => {
        scheduled = false;
        enhanceMobileTables(document);
    });
}

/**
 * Einmalig booten (App-Shell und Public-Seiten).
 */
export function bootMobileSurface() {
    if (typeof document === 'undefined') return;
    enhanceMobileTables(document);

    if (typeof MutationObserver !== 'undefined' && !observer) {
        observer = new MutationObserver(() => scheduleEnhance());
        observer.observe(document.documentElement, { childList: true, subtree: true });
    }

    if (typeof window !== 'undefined' && window.matchMedia) {
        try {
            const mq = window.matchMedia(MS_PHONE_MQ);
            const onChange = () => scheduleEnhance();
            if (mq.addEventListener) mq.addEventListener('change', onChange);
            else if (mq.addListener) mq.addListener(onChange);
        } catch {
            /* ignore */
        }
    }
}

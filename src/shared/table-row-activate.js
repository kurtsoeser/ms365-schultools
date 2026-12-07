/**
 * Doppelklick auf Tabellenzeile → Detail öffnen (wie einfacher Klick auf Link-Zeile).
 * Opt-out: data-ms365-row-activate="0"
 */

const INTERACTIVE =
    'input, button, a, select, textarea, label, .ms365-col-resize, .fb-btn, .mini-btn, .btn';

const DETAIL_ROW =
    '[role="link"], [data-fr-detail], [data-lfr-detail], [data-akt-detail], [data-sa-detail], [data-srdp-open-detail], [data-pw-detail], [data-ein-detail], [data-eb-detail], [data-km-detail]';

/**
 * @param {HTMLTableRowElement} tr
 * @returns {HTMLElement|null}
 */
function resolveActivateTarget(tr) {
    if (tr.matches(DETAIL_ROW)) return tr;
    const prefer = Array.from(tr.querySelectorAll('button, a')).find(function (el) {
        const t = String(el.textContent || el.getAttribute('aria-label') || '').toLowerCase();
        return /detail|öffnen|open|anzeigen|bearbeiten/.test(t);
    });
    if (prefer) return /** @type {HTMLElement} */ (prefer);
    return null;
}

/**
 * @param {HTMLTableElement|null|undefined} table
 */
export function ensureTableRowActivate(table) {
    if (!table || !table.tBodies || !table.tBodies[0]) return;
    if (table.getAttribute('data-ms365-row-activate') === '0') return;
    if (table.classList.contains('pw-plan') || table.classList.contains('pw-cal')) return;
    const body = table.tBodies[0];
    if (body.dataset.ms365RowActivate === '1') return;
    body.dataset.ms365RowActivate = '1';

    body.addEventListener('dblclick', function (ev) {
        const t = /** @type {Element|null} */ (ev.target instanceof Element ? ev.target : null);
        if (!t) return;
        if (t.closest(INTERACTIVE)) return;
        const tr = /** @type {HTMLTableRowElement|null} */ (t.closest('tr'));
        if (!tr || !body.contains(tr)) return;
        const target = resolveActivateTarget(tr);
        if (!target) return;
        ev.preventDefault();
        try {
            target.click();
        } catch {
            /* ignore */
        }
    });
}

/**
 * @param {ParentNode} [root]
 * @param {string} tableSel
 */
export function wireTableRowActivate(root, tableSel) {
    const scope = root && root.querySelectorAll ? root : document;
    const sel = tableSel || 'table.ms365-data-table';
    scope.querySelectorAll(sel).forEach(function (table) {
        ensureTableRowActivate(/** @type {HTMLTableElement} */ (table));
    });
}

export default { ensureTableRowActivate, wireTableRowActivate };

/**
 * Stammdaten Multi-View: Tabelle | Struktur-Liste | Canvas (Landkarte-Ausschnitt).
 * Gesamt-Organigramm bleibt das eigene Werkzeug (volle Landkarte).
 *
 * Verdrahtet: Schulleitung, Verwaltung, Klassen, Lehrer, Schüler, SGA, Schülervertretung.
 * Noch geplant: Unterrichtsteams.
 */

/** @typedef {'table'|'org'|'canvas'} StammdatenViewMode */
/** @typedef {'schulleitung'|'verwaltung'|'klassen'|'lehrer'|'schueler'|'eltern'|'unterrichtsteams'|'sga'|'schuelervertretung'} StammdatenScopeId */

export const STAMMDATEN_VIEW_TABLE = 'table';
export const STAMMDATEN_VIEW_ORG = 'org';
export const STAMMDATEN_VIEW_CANVAS = 'canvas';

/**
 * Scope-Labels für denselben Ansichtsschalter.
 * @type {Record<StammdatenScopeId, string>}
 */
export const STAMMDATEN_SCOPE_LABELS = {
    schulleitung: 'Schulleitung',
    verwaltung: 'Verwaltung',
    klassen: 'Klassen',
    lehrer: 'Lehrer',
    schueler: 'Schüler',
    eltern: 'Eltern',
    unterrichtsteams: 'Unterrichtsteams',
    sga: 'SGA',
    schuelervertretung: 'Schülervertretung'
};

const STORAGE_PREFIX = 'ms365-stammdaten-view-v1:';

/**
 * @param {string} scopeId
 * @returns {string}
 */
function storageKey(scopeId) {
    return STORAGE_PREFIX + String(scopeId || 'verwaltung');
}

/**
 * @param {string} raw
 * @returns {StammdatenViewMode}
 */
export function normalizeStammdatenViewMode(raw) {
    const v = String(raw || '').toLowerCase();
    if (v === STAMMDATEN_VIEW_ORG || v === 'struktur' || v === 'structure') {
        return STAMMDATEN_VIEW_ORG;
    }
    if (v === STAMMDATEN_VIEW_CANVAS || v === 'landkarte' || v === 'map') {
        return STAMMDATEN_VIEW_CANVAS;
    }
    return STAMMDATEN_VIEW_TABLE;
}

/**
 * @param {StammdatenScopeId|string} scopeId
 * @returns {StammdatenViewMode}
 */
export function readStammdatenViewMode(scopeId) {
    try {
        return normalizeStammdatenViewMode(localStorage.getItem(storageKey(scopeId)));
    } catch {
        return STAMMDATEN_VIEW_TABLE;
    }
}

/**
 * @param {StammdatenScopeId|string} scopeId
 * @param {StammdatenViewMode|string} mode
 */
export function writeStammdatenViewMode(scopeId, mode) {
    try {
        localStorage.setItem(storageKey(scopeId), normalizeStammdatenViewMode(mode));
    } catch {
        /* ignore */
    }
}

/**
 * Toolbar-Segment Tabelle | Struktur | Canvas.
 * @param {{
 *   scopeId: string,
 *   mode: StammdatenViewMode,
 *   onChange: (mode: StammdatenViewMode) => void
 * }} opts
 * @returns {HTMLElement}
 */
export function buildStammdatenViewToggle(opts) {
    const scopeId = String((opts && opts.scopeId) || 'verwaltung');
    const mode = normalizeStammdatenViewMode(opts && opts.mode);
    const wrap = document.createElement('div');
    wrap.className = 'ts-dual-view-toggle';
    wrap.setAttribute('role', 'group');
    wrap.setAttribute('aria-label', 'Ansicht Tabelle, Struktur oder Canvas');
    wrap.innerHTML =
        '<button type="button" class="ts-dual-view-toggle__btn" data-view="table" aria-pressed="false" title="Tabellenansicht">' +
        '<i class="bi bi-table" aria-hidden="true"></i><span>Tabelle</span></button>' +
        '<button type="button" class="ts-dual-view-toggle__btn" data-view="org" aria-pressed="false" title="Struktur-Liste">' +
        '<i class="bi bi-list-nested" aria-hidden="true"></i><span>Struktur</span></button>' +
        '<button type="button" class="ts-dual-view-toggle__btn" data-view="canvas" aria-pressed="false" title="Canvas / Landkarte dieses Bereichs">' +
        '<i class="bi bi-grid-3x3" aria-hidden="true"></i><span>Canvas</span></button>';

    function paint(active) {
        wrap.querySelectorAll('[data-view]').forEach(function (btn) {
            const on = btn.getAttribute('data-view') === active;
            btn.classList.toggle('is-active', on);
            btn.setAttribute('aria-pressed', on ? 'true' : 'false');
        });
    }
    paint(mode);

    wrap.querySelectorAll('[data-view]').forEach(function (btn) {
        btn.addEventListener('click', function () {
            const next = normalizeStammdatenViewMode(btn.getAttribute('data-view'));
            writeStammdatenViewMode(scopeId, next);
            paint(next);
            if (typeof opts.onChange === 'function') opts.onChange(next);
        });
    });
    return wrap;
}

export default {
    STAMMDATEN_VIEW_TABLE,
    STAMMDATEN_VIEW_ORG,
    STAMMDATEN_VIEW_CANVAS,
    STAMMDATEN_SCOPE_LABELS,
    normalizeStammdatenViewMode,
    readStammdatenViewMode,
    writeStammdatenViewMode,
    buildStammdatenViewToggle
};

/**
 * Vorschau-Zeilen für Stammdaten-Listen (Schritt „Vorschau“ im Wizard).
 */

import { belegungRowsForSpoSync } from '../../shared/klassenlehrer-stammdaten-logic.js';

export const SPS_PREVIEW_MAX = 8;

/**
 * @param {unknown} s
 */
function esc(s) {
    return String(s == null ? '' : s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

/**
 * @param {object|null|undefined} settings
 * @returns {Array<object>}
 */
function loadBelegungRows(settings) {
    try {
        const api = typeof window !== 'undefined' ? window.ms365AppDataV2 : null;
        if (api && typeof api.getUnterrichtsbelegung === 'function') {
            const snap = api.getUnterrichtsbelegung();
            if (snap && Array.isArray(snap.rows)) return snap.rows;
        }
    } catch {
        /* ignore */
    }
    if (settings && settings.unterrichtsbelegung && Array.isArray(settings.unterrichtsbelegung.rows)) {
        return settings.unterrichtsbelegung.rows;
    }
    return [];
}

/**
 * @typedef {{ key: string, title: string, columns: string[], rows: string[][], total: number, emptyHint: string }} SpsPreviewModel
 */

/**
 * @param {object|null|undefined} settings
 * @param {Record<string, boolean>} lists
 * @param {Record<string, string>} titles
 * @param {{ maxRows?: number }} [opts]
 * @returns {SpsPreviewModel[]}
 */
export function buildStammdatenPreviewModels(settings, lists, titles, opts) {
    const max = Math.max(1, Number(opts && opts.maxRows) || SPS_PREVIEW_MAX);
    const s = settings || {};
    const want = lists || {};
    const t = titles || {};
    /** @type {SpsPreviewModel[]} */
    const out = [];

    if (want.schueler) {
        const all = (Array.isArray(s.students) ? s.students : []).filter(function (st) {
            return st && (String(st.name || '').trim() || String(st.email || '').trim() || String(st.klasse || '').trim());
        });
        out.push({
            key: 'schueler',
            title: String(t.schueler || '').trim() || 'Schülerinnen',
            columns: ['Name', 'Klasse', 'E-Mail'],
            rows: all.slice(0, max).map(function (st) {
                return [
                    String(st.name || '').trim() || '—',
                    String(st.klasse || '').trim() || '—',
                    String(st.email || '').trim() || '—'
                ];
            }),
            total: all.length,
            emptyHint: 'Keine Schüler:innen in den Stammdaten.'
        });
    }

    if (want.faecher) {
        const all = (Array.isArray(s.subjects) ? s.subjects : []).filter(function (sub) {
            return sub && String(sub.code || '').trim();
        });
        out.push({
            key: 'faecher',
            title: String(t.faecher || '').trim() || 'Fächer',
            columns: ['Bezeichnung', 'Kürzel'],
            rows: all.slice(0, max).map(function (sub) {
                const code = String(sub.code || '').trim();
                return [String(sub.name || '').trim() || code, code];
            }),
            total: all.length,
            emptyHint: 'Keine Fächer in den Stammdaten.'
        });
    }

    if (want.fachgruppen) {
        const all = (Array.isArray(s.subjects) ? s.subjects : []).filter(function (sub) {
            return sub && String(sub.code || '').trim();
        });
        out.push({
            key: 'fachgruppen',
            title: String(t.fachgruppen || '').trim() || 'Fachgruppen',
            columns: ['Bezeichnung', 'Kürzel'],
            rows: all.slice(0, max).map(function (sub) {
                const code = String(sub.code || '').trim();
                return [String(sub.name || '').trim() || code, code];
            }),
            total: all.length,
            emptyHint: 'Keine Fachgruppen (Fächer) in den Stammdaten.'
        });
    }

    if (want.arges) {
        const all = (Array.isArray(s.arges) ? s.arges : []).filter(function (a) {
            return a && String(a.code || '').trim();
        });
        out.push({
            key: 'arges',
            title: String(t.arges || '').trim() || 'ARGEs',
            columns: ['Name', 'Kürzel', 'Fächer'],
            rows: all.slice(0, max).map(function (a) {
                const code = String(a.code || '').trim();
                const faecher = (Array.isArray(a.subjects) ? a.subjects : [])
                    .map(function (x) {
                        return String(x || '').trim();
                    })
                    .filter(Boolean)
                    .join('; ');
                return [String(a.name || '').trim() || code, code, faecher || '—'];
            }),
            total: all.length,
            emptyHint: 'Keine ARGEs in den Stammdaten.'
        });
    }

    if (want.klassen) {
        const all = (Array.isArray(s.classes) ? s.classes : []).filter(function (c) {
            return c && (String(c.code || '').trim() || String(c.name || '').trim());
        });
        out.push({
            key: 'klassen',
            title: String(t.klassen || '').trim() || 'Klassen',
            columns: ['Klasse', 'Kürzel', 'KV'],
            rows: all.slice(0, max).map(function (c) {
                const code = String(c.code || '').trim();
                const name = String(c.name || '').trim() || code;
                const kv =
                    String(c.kvName || c.classTeacherName || c.lehrerName || '').trim() ||
                    String(c.kvEmail || c.classTeacherEmail || '').trim() ||
                    '—';
                return [name, code || '—', kv];
            }),
            total: all.length,
            emptyHint: 'Keine Klassen in den Stammdaten.'
        });
    }

    if (want.lehrer) {
        const all = (Array.isArray(s.teachers) ? s.teachers : []).filter(function (te) {
            return te && String(te.code || '').trim();
        });
        out.push({
            key: 'lehrer',
            title: String(t.lehrer || '').trim() || 'Lehrerinnen',
            columns: ['Name', 'Kürzel', 'E-Mail', 'Person'],
            rows: all.slice(0, max).map(function (te) {
                const email = String(te.email || '').trim();
                return [
                    String(te.name || '').trim() || String(te.code || '').trim(),
                    String(te.code || '').trim(),
                    email || '—',
                    email ? '✓' : '—'
                ];
            }),
            total: all.length,
            emptyHint: 'Keine Lehrkräfte in den Stammdaten.'
        });
    }

    if (want.lehrerJeKlasse) {
        const teachers = Array.isArray(s.teachers) ? s.teachers : [];
        const all = belegungRowsForSpoSync(loadBelegungRows(s), teachers);
        out.push({
            key: 'lehrerJeKlasse',
            title: String(t.lehrerJeKlasse || '').trim() || 'Lehrer je Klasse',
            columns: ['Klasse', 'Lehrkraft', 'Kürzel', 'Fach'],
            rows: all.slice(0, max).map(function (r) {
                return [
                    String(r.klasse || '').trim() || '—',
                    String(r.lehrerName || r.lehrerEmail || '').trim() || '—',
                    String(r.lehrerCode || '').trim() || '—',
                    String(r.fach || '').trim() || '—'
                ];
            }),
            total: all.length,
            emptyHint: 'Keine Unterrichtsbelegung („Lehrer je Klasse“) in den Stammdaten.'
        });
    }

    return out;
}

/**
 * @param {SpsPreviewModel[]} models
 * @returns {string}
 */
export function renderStammdatenPreviewHtml(models) {
    const list = Array.isArray(models) ? models : [];
    if (!list.length) {
        return (
            '<p class="hint" style="margin:0;">Keine Liste gewählt – bitte in Schritt 2 mindestens eine Liste anhaken.</p>'
        );
    }
    return list
        .map(function (m) {
            const colCount = Math.max(1, (m.columns || []).length);
            let body;
            if (!m.total) {
                body =
                    '<tr><td colspan="' +
                    colCount +
                    '" style="color:var(--muted);">' +
                    esc(m.emptyHint || 'Keine Daten.') +
                    '</td></tr>';
            } else {
                body = (m.rows || [])
                    .map(function (row) {
                        return (
                            '<tr>' +
                            row
                                .map(function (cell, idx) {
                                    const text = esc(cell);
                                    if (m.key === 'lehrer' && idx === 1) {
                                        return '<td><span class="pill">' + text + '</span></td>';
                                    }
                                    return '<td>' + text + '</td>';
                                })
                                .join('') +
                            '</tr>'
                        );
                    })
                    .join('');
                if (m.total > (m.rows || []).length) {
                    body +=
                        '<tr><td colspan="' +
                        colCount +
                        '" style="color:var(--muted);">… und ' +
                        (m.total - m.rows.length) +
                        ' weitere aus den Stammdaten</td></tr>';
                }
            }
            const head = (m.columns || [])
                .map(function (c) {
                    return '<th>' + esc(c) + '</th>';
                })
                .join('');
            return (
                '<section class="tm-panel sps-preview-block" data-sps-preview="' +
                esc(m.key) +
                '">' +
                '<div class="tm-panel__head">' +
                '<i class="bi bi-table" aria-hidden="true"></i>' +
                '<div><h3>' +
                esc(m.title) +
                '</h3>' +
                '<p>' +
                (m.total
                    ? m.total + ' Einträge aus Stammdaten – so wirkt die Liste in SharePoint.'
                    : esc(m.emptyHint || 'Keine Daten.')) +
                '</p></div></div>' +
                '<div class="tm-list-preview">' +
                '<div class="tm-list-preview__bar"><i class="bi bi-list-ul"></i> <span>' +
                esc(m.title) +
                '</span></div>' +
                '<table><thead><tr>' +
                head +
                '</tr></thead><tbody>' +
                body +
                '</tbody></table></div></section>'
            );
        })
        .join('');
}

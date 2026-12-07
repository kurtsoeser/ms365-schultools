/**
 * ARGE-Liste: Excel-/CSV-Export und Vorlagen-Spalten (Stammdaten).
 */
import { normStr, normCode } from './utils/strings.js';

export const ARGE_LIST_XLSX_FILENAME = 'ARGE-Liste-Vorlage.xlsx';
export const ARGE_LIST_SHEET_NAME = 'ARGEs';
export const ARGE_LIST_TEMPLATE_HEADERS = ['Kürzel', 'Name', 'Fächer', 'Leitung', 'E-Mail'];

/** @returns {string[][]} */
export function argeListTemplateAoa() {
    return [
        ARGE_LIST_TEMPLATE_HEADERS.slice(),
        ['SPRACHEN', 'Sprachen', 'D,E,FS2', '', ''],
        ['NAWI', 'Naturwissenschaften', 'BIO,CH,PH', '', '']
    ];
}

/**
 * @param {Array<{ code?: string, name?: string, subjects?: string[]|string, headName?: string, headEmail?: string }>} rows
 * @returns {string[][]}
 */
export function argesRowsToAoa(rows) {
    const aoa = [ARGE_LIST_TEMPLATE_HEADERS.slice()];
    (rows || []).forEach((x) => {
        const code = normCode(x && x.code);
        if (!code) return;
        const list = Array.isArray(x.subjects)
            ? x.subjects
            : String(x.subjects || '')
                  .split(/[,;|/]/)
                  .map((s) => s.trim())
                  .filter(Boolean);
        const subj = list.map((s) => normCode(s)).filter(Boolean).join(',');
        aoa.push([
            code,
            normStr(x && x.name),
            subj,
            normStr(x && x.headName),
            normStr(x && x.headEmail).toLowerCase()
        ]);
    });
    return aoa;
}

function csvEscapeField(v) {
    const s = String(v ?? '');
    if (/[;"\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
    return s;
}

/** @param {string} filename @param {object[]} rows */
export function downloadArgesCsv(filename, rows) {
    try {
        const aoa = argesRowsToAoa(rows);
        const body = aoa.map((line) => line.map(csvEscapeField).join(';')).join('\r\n');
        const blob = new Blob(['\ufeff' + body], { type: 'text/csv;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename || 'ARGE-Liste.csv';
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 250);
        return true;
    } catch {
        return false;
    }
}

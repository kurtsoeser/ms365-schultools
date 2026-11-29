/**
 * Spreadsheet / XLSX / CSV IO helpers for tenant-settings-ui.
 */
import { normHeaderKey } from './tenant-settings-ui-utils-dialog.js';
import {
    parseSpreadsheetBytes,
    preflightSpreadsheetBatch,
    preflightSpreadsheetFile,
    spreadsheetSafetyMessage,
    validateWorkbookSafety
} from './spreadsheet-safety.js';
function ensureXlsxReady() {
    return typeof XLSX !== 'undefined' && XLSX.utils && typeof XLSX.read === 'function';
}

function sheetToJsonRows(workbook) {
    const sheetName = workbook.SheetNames && workbook.SheetNames[0];
    if (!sheetName) return [];
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) return [];
    return XLSX.utils.sheet_to_json(sheet, { defval: '' });
}

function workbookFirstSheetAoa(wb) {
    const sheetName = wb && wb.SheetNames && wb.SheetNames[0];
    const sheet = sheetName && wb.Sheets ? wb.Sheets[sheetName] : null;
    return sheet ? XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' }) : [];
}

function readFileBytes(file) {
    if (file && typeof file.arrayBuffer === 'function') return file.arrayBuffer();
    return new Promise(function (resolve, reject) {
        const reader = new FileReader();
        reader.onload = function (event) {
            resolve(event.target.result);
        };
        reader.onerror = function () {
            reject(new Error('Datei konnte nicht gelesen werden: ' + fileName(file)));
        };
        reader.readAsArrayBuffer(file);
    });
}

function fileName(file) {
    return String(file && file.name ? file.name : 'Datei');
}

function parseTextWorkbook(file, bytes, encoding, overrides) {
    const text = new TextDecoder(String(encoding || 'utf-8')).decode(bytes);
    return parseSpreadsheetBytes(
        file,
        bytes,
        function () {
            return csvTextToWorkbook(text);
        },
        overrides
    ).workbook;
}

function parseBinaryWorkbook(file, bytes, overrides) {
    return parseSpreadsheetBytes(
        file,
        bytes,
        function (checkedBytes) {
            return XLSX.read(checkedBytes, { type: 'array' });
        },
        overrides
    ).workbook;
}

function parseWorkbookBytes(file, bytes, encoding, overrides) {
    const name = String(file && file.name ? file.name : '').toLowerCase();
    return name.endsWith('.csv') || name.endsWith('.txt')
        ? parseTextWorkbook(file, bytes, encoding, overrides)
        : parseBinaryWorkbook(file, bytes, overrides);
}

export async function readSpreadsheetFile(file, overrides) {
    preflightSpreadsheetFile(file, overrides);
    const buffer = new Uint8Array(await readFileBytes(file));
    const name = String(file && file.name ? file.name : '').toLowerCase();
    if (name.endsWith('.csv') || name.endsWith('.txt')) {
        let text = '';
        let workbook = null;
        let lastError = null;
        for (const encoding of ['utf-8', 'windows-1252']) {
            try {
                text = new TextDecoder(encoding, encoding === 'utf-8' ? { fatal: true } : undefined).decode(buffer);
                workbook = parseWorkbookBytes(file, buffer, encoding, overrides);
                break;
            } catch (err) {
                lastError = err;
            }
        }
        if (!workbook) throw lastError || new Error('CSV-Datei konnte nicht gelesen werden.');
        return {
            fileName: file.name || 'Datei',
            kind: name.endsWith('.txt') ? 'text' : 'csv',
            text,
            workbook
        };
    }
    const parsed = parseSpreadsheetBytes(
        file,
        buffer,
        function (checkedBytes) {
            return XLSX.read(checkedBytes, { type: 'array' });
        },
        overrides
    );
    return Object.assign({}, parsed, { text: '' });
}

/** Maximale Spaltenzahl in den ersten Zeilen (WebUntis-CSV ist oft tab-getrennt). */
function aoaMaxColumnCount(aoa, sampleRows) {
    const n = typeof sampleRows === 'number' ? sampleRows : 5;
    let max = 0;
    const rows = Array.isArray(aoa) ? aoa : [];
    for (let i = 0; i < rows.length && i < n; i++) {
        const row = rows[i];
        if (Array.isArray(row)) max = Math.max(max, row.length);
    }
    return max;
}

function csvTextToWorkbook(text) {
    let s = String(text || '');
    if (s.charCodeAt(0) === 0xfeff) s = s.slice(1);
    const delimiters = ['\t', ';', ','];
    let best = null;
    let bestCols = 0;
    delimiters.forEach(function (FS) {
        try {
            const wb = XLSX.read(s, { type: 'string', FS: FS, raw: true });
            const cols = aoaMaxColumnCount(workbookFirstSheetAoa(wb));
            if (cols > bestCols) {
                bestCols = cols;
                best = wb;
            }
        } catch {
            /* nächstes Trennzeichen */
        }
    });
    return best || XLSX.read(s, { type: 'string', FS: ';', raw: true });
}

function parseCsvTextToJsonRows(text) {
    if (!ensureXlsxReady()) return [];
    return sheetToJsonRows(csvTextToWorkbook(text));
}

function downloadXlsxTemplate(filename, aoa, sheetName) {
    if (!ensureXlsxReady() || typeof XLSX.writeFile !== 'function') return false;
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, sheetName || 'Daten');
    XLSX.writeFile(wb, filename);
    return true;
}

/** @param {{ name: string, aoa: any[][] }[]} sheets */
function downloadXlsxMultiSheet(filename, sheets) {
    if (!ensureXlsxReady() || typeof XLSX.writeFile !== 'function') return false;
    const wb = XLSX.utils.book_new();
    (sheets || []).forEach((sh) => {
        const rawName = String(sh.name || 'Daten').replace(/[:\\/?*[\]]/g, '-');
        const sn = rawName.slice(0, 31) || 'Daten';
        const ws = XLSX.utils.aoa_to_sheet(sh.aoa || []);
        XLSX.utils.book_append_sheet(wb, ws, sn);
    });
    XLSX.writeFile(wb, filename);
    return true;
}

/**
 * Generischer Excel/CSV-Import → JSON-Zeilen (erstes Arbeitsblatt).
 * @param {File} file
 * @param {(rows: object[]) => void} onRows
 * @param {(msg: string) => void} [onError]
 */
function importSpreadsheetFileToJsonRows(file, onRows, onError) {
    if (!file) return;
    if (!ensureXlsxReady()) {
        if (onError) onError('Import: Excel-Bibliothek nicht geladen – Seite neu laden.');
        return;
    }
    try {
        preflightSpreadsheetFile(file);
    } catch (err) {
        if (onError) onError('Import abgebrochen: ' + spreadsheetSafetyMessage(err));
        return;
    }
    const name = String(file.name || '').toLowerCase();
    readFileBytes(file).then((buffer) => {
        try {
            let jsonRows = [];
            if (name.endsWith('.csv')) {
                const buf = new Uint8Array(buffer);
                const tryDecoders = ['utf-8', 'windows-1252'];
                let parsedText = false;
                let lastParseError = null;
                for (const enc of tryDecoders) {
                    try {
                        const wb = parseWorkbookBytes(file, buf, enc);
                        parsedText = true;
                        jsonRows = sheetToJsonRows(wb);
                        if (jsonRows.length) break;
                    } catch (err) {
                        lastParseError = err;
                    }
                }
                if (!parsedText && lastParseError) throw lastParseError;
            } else {
                const wb = parseWorkbookBytes(file, new Uint8Array(buffer));
                jsonRows = sheetToJsonRows(wb);
            }
            Promise.resolve(onRows(jsonRows || [])).catch(function (err) {
                if (onError) onError('Import fehlgeschlagen: ' + (err && err.message ? err.message : String(err)));
            });
        } catch (err) {
            if (onError) {
                onError('Import fehlgeschlagen: ' + spreadsheetSafetyMessage(err));
            }
        }
    }).catch((err) => {
        if (onError) onError('Import fehlgeschlagen: ' + spreadsheetSafetyMessage(err));
    });
}

function findWorksheetName(wb, aliases) {
    const names = wb.SheetNames || [];
    const want = (aliases || []).map((a) => normHeaderKey(a));
    for (const sn of names) {
        const nk = normHeaderKey(sn);
        if (want.indexOf(nk) >= 0) return sn;
    }
    for (const sn of names) {
        const nk = normHeaderKey(sn);
        for (const w of want) {
            if (!w) continue;
            if (nk === w || nk.indexOf(w) === 0 || w.indexOf(nk) === 0) return sn;
        }
    }
    return null;
}

function importFileToWorkbook(file, onWorkbook, onError) {
    if (!file) return;
    if (!ensureXlsxReady()) {
        if (onError) onError('Import: Excel-Bibliothek nicht geladen – Seite neu laden.');
        return;
    }
    try {
        preflightSpreadsheetFile(file);
    } catch (err) {
        if (onError) onError('Import abgebrochen: ' + spreadsheetSafetyMessage(err));
        return;
    }
    readFileBytes(file).then((buffer) => {
        try {
            const wb = parseWorkbookBytes(file, new Uint8Array(buffer));
            if (onWorkbook) onWorkbook(wb);
        } catch (err) {
            if (onError) {
                onError('Import fehlgeschlagen: ' + spreadsheetSafetyMessage(err));
            }
        }
    }).catch((err) => {
        if (onError) onError('Import fehlgeschlagen: ' + spreadsheetSafetyMessage(err));
    });
}

function workbookToSheetList(wb, fileName) {
    validateWorkbookSafety(wb);
    const names = (wb && wb.SheetNames) || [];
    const out = [];
    names.forEach(function (sn) {
        const sheet = wb.Sheets[sn];
        if (!sheet) return;
        const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
        if (!aoa || !aoa.length) return;
        out.push({
            name: (fileName ? fileName + ' — ' : '') + sn,
            aoa: aoa
        });
    });
    return out;
}

function readFilesToAllSheets(files) {
    const list = files && files.length != null ? Array.from(files) : files ? [files] : [];
    if (!ensureXlsxReady()) return Promise.reject(new Error('Excel-Bibliothek nicht geladen'));
    try {
        preflightSpreadsheetBatch(list);
    } catch (err) {
        return Promise.reject(err);
    }
    return Promise.all(
        list.map(function (file) {
            return readFileBytes(file).then(function (buffer) {
                const wb = parseWorkbookBytes(file, new Uint8Array(buffer));
                return workbookToSheetList(wb, file.name || '');
            });
        })
    ).then(function (nested) {
        const flat = [];
        nested.forEach(function (arr) {
            (arr || []).forEach(function (sh) {
                flat.push(sh);
            });
        });
        return flat;
    });
}

export {
    ensureXlsxReady,
    sheetToJsonRows,
    workbookFirstSheetAoa,
    aoaMaxColumnCount,
    csvTextToWorkbook,
    parseCsvTextToJsonRows,
    downloadXlsxTemplate,
    downloadXlsxMultiSheet,
    importSpreadsheetFileToJsonRows,
    findWorksheetName,
    importFileToWorkbook,
    workbookToSheetList,
    readFilesToAllSheets
};

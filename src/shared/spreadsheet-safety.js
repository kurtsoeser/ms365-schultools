/**
 * Konservative Startwerte für die zentrale Spreadsheet-Sicherheitsgrenze.
 * Vor produktweitem Rollout anhand realer, datenschutzkonform erzeugter
 * Schul-Exports kalibrieren; Werte nicht in Importern duplizieren.
 */
export const SPREADSHEET_SAFETY_LIMITS = Object.freeze({
    maxFileBytes: 10 * 1024 * 1024,
    maxBatchBytes: 25 * 1024 * 1024,
    maxSheets: 16,
    maxRows: 50_000,
    maxColumns: 128,
    maxCells: 1_000_000,
    maxHeaderScanRows: 10,
    allowedExtensions: Object.freeze(['.xlsx', '.xls', '.csv', '.txt']),
    dangerousHeaders: Object.freeze(['__proto__', 'prototype', 'constructor'])
});

const MIME_TYPES = Object.freeze({
    '.xlsx': Object.freeze([
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'application/vnd.ms-excel',
        'application/zip',
        'application/octet-stream'
    ]),
    '.xls': Object.freeze([
        'application/vnd.ms-excel',
        'application/x-ole-storage',
        'application/octet-stream'
    ]),
    '.csv': Object.freeze([
        'text/csv',
        'application/csv',
        'application/vnd.ms-excel',
        'text/plain',
        'application/octet-stream'
    ]),
    '.txt': Object.freeze([
        'text/plain',
        'application/octet-stream'
    ])
});

const OLE_SIGNATURE = Object.freeze([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

export class SpreadsheetSafetyError extends Error {
    constructor(code, message, details = {}) {
        super(message);
        this.name = 'SpreadsheetSafetyError';
        this.code = code;
        this.details = details;
    }
}

function limitsFrom(overrides) {
    return Object.assign({}, SPREADSHEET_SAFETY_LIMITS, overrides || {});
}

function fileName(file) {
    return String(file && file.name ? file.name : 'Datei');
}

function extensionOf(name) {
    const normalized = String(name || '').trim().toLowerCase();
    const dot = normalized.lastIndexOf('.');
    return dot >= 0 ? normalized.slice(dot) : '';
}

function fileSizeOf(file) {
    const size = Number(file && file.size);
    return Number.isFinite(size) && size >= 0 ? size : 0;
}

function fail(code, message, details) {
    throw new SpreadsheetSafetyError(code, message, details);
}

export function spreadsheetKindForExtension(extension) {
    const ext = String(extension || '').toLowerCase();
    if (ext === '.xlsx') return 'xlsx';
    if (ext === '.xls') return 'xls';
    if (ext === '.csv') return 'csv';
    if (ext === '.txt') return 'text';
    return '';
}

export function preflightSpreadsheetFile(file, overrides) {
    const limits = limitsFrom(overrides);
    const name = fileName(file);
    const extension = extensionOf(name);
    const kind = spreadsheetKindForExtension(extension);

    if (!kind || !limits.allowedExtensions.includes(extension)) {
        fail(
            'spreadsheet_unsupported_extension',
            `Die Datei "${name}" hat keinen erlaubten Dateityp. Zulässig sind XLSX, XLS, CSV und TXT.`,
            { fileName: name, extension }
        );
    }

    const size = fileSizeOf(file);
    if (size > limits.maxFileBytes) {
        const maxMiB = Math.floor(limits.maxFileBytes / 1024 / 1024);
        fail(
            'spreadsheet_file_too_large',
            `Die Datei "${name}" ist zu groß. Erlaubt sind höchstens ${maxMiB} MiB.`,
            { fileName: name, size, maxBytes: limits.maxFileBytes }
        );
    }

    const mime = String(file && file.type ? file.type : '').split(';', 1)[0].trim().toLowerCase();
    if (mime && !(MIME_TYPES[extension] || []).includes(mime)) {
        fail(
            'spreadsheet_mime_mismatch',
            `Die Datei "${name}" passt nicht zu ihrem gemeldeten Dateityp.`,
            { fileName: name, extension, mime }
        );
    }

    return { fileName: name, extension, kind, size, mime };
}

export function preflightSpreadsheetBatch(files, overrides) {
    const limits = limitsFrom(overrides);
    const list = files && files.length != null ? Array.from(files) : files ? [files] : [];
    const descriptions = list.map((file) => preflightSpreadsheetFile(file, limits));
    const totalBytes = descriptions.reduce((sum, item) => sum + item.size, 0);
    if (totalBytes > limits.maxBatchBytes) {
        const maxMiB = Math.floor(limits.maxBatchBytes / 1024 / 1024);
        fail(
            'spreadsheet_batch_too_large',
            `Die ausgewählten Dateien sind zusammen zu groß. Erlaubt sind höchstens ${maxMiB} MiB.`,
            { totalBytes, maxBytes: limits.maxBatchBytes }
        );
    }
    return { files: descriptions, totalBytes };
}

function asBytes(value) {
    if (value instanceof Uint8Array) return value;
    if (value instanceof ArrayBuffer) return new Uint8Array(value);
    if (value && value.buffer instanceof ArrayBuffer) {
        return new Uint8Array(value.buffer, value.byteOffset || 0, value.byteLength);
    }
    fail('spreadsheet_invalid_bytes', 'Die Dateidaten konnten nicht gelesen werden.');
    return new Uint8Array();
}

function startsWith(bytes, signature) {
    if (bytes.length < signature.length) return false;
    return signature.every((value, index) => bytes[index] === value);
}

function hasZipSignature(bytes) {
    return (
        startsWith(bytes, [0x50, 0x4b, 0x03, 0x04]) ||
        startsWith(bytes, [0x50, 0x4b, 0x05, 0x06]) ||
        startsWith(bytes, [0x50, 0x4b, 0x07, 0x08])
    );
}

export function preflightSpreadsheetBytes(file, rawBytes, overrides) {
    const limits = limitsFrom(overrides);
    const description = preflightSpreadsheetFile(file, overrides);
    const bytes = asBytes(rawBytes);

    if (bytes.byteLength > limits.maxFileBytes) {
        const maxMiB = Math.floor(limits.maxFileBytes / 1024 / 1024);
        fail(
            'spreadsheet_file_too_large',
            `Die Datei "${description.fileName}" ist zu groß. Erlaubt sind höchstens ${maxMiB} MiB.`,
            {
                fileName: description.fileName,
                size: bytes.byteLength,
                maxBytes: limits.maxFileBytes
            }
        );
    }

    if (description.kind === 'xlsx' && !hasZipSignature(bytes)) {
        fail(
            'spreadsheet_xlsx_signature_mismatch',
            `Die Datei "${description.fileName}" ist keine gültige XLSX-Datei.`,
            { fileName: description.fileName, kind: description.kind }
        );
    }

    if (description.kind === 'xls' && !startsWith(bytes, OLE_SIGNATURE)) {
        fail(
            'spreadsheet_xls_signature_mismatch',
            `Die Datei "${description.fileName}" ist keine gültige XLS-Datei.`,
            { fileName: description.fileName, kind: description.kind }
        );
    }

    if (description.kind === 'csv' || description.kind === 'text') {
        if (hasZipSignature(bytes) || startsWith(bytes, OLE_SIGNATURE)) {
            fail(
                'spreadsheet_text_signature_mismatch',
                `Die Datei "${description.fileName}" enthält keine Textdatei.`,
                { fileName: description.fileName, kind: description.kind }
            );
        }
        if (bytes.some((value) => value === 0)) {
            fail(
                'spreadsheet_text_binary_content',
                `Die Datei "${description.fileName}" enthält nicht unterstützte Binärdaten.`,
                { fileName: description.fileName, kind: description.kind }
            );
        }
    }

    return Object.assign({}, description, { bytes });
}

function columnNumber(letters) {
    let result = 0;
    for (const char of String(letters || '').toUpperCase()) {
        result = result * 26 + (char.charCodeAt(0) - 64);
    }
    return result;
}

function cellAddress(address) {
    const match = /^\$?([A-Z]+)\$?([1-9]\d*)$/i.exec(String(address || '').trim());
    if (!match) return null;
    return { column: columnNumber(match[1]), row: Number(match[2]) };
}

function rangeDimensions(ref) {
    if (!ref) return { rows: 0, columns: 0 };
    const parts = String(ref).split(':');
    const start = cellAddress(parts[0]);
    const end = cellAddress(parts[1] || parts[0]);
    if (!start || !end) return { rows: 0, columns: 0 };
    return {
        rows: Math.max(0, end.row - start.row + 1),
        columns: Math.max(0, end.column - start.column + 1)
    };
}

function isDangerousHeader(value, limits) {
    const normalized = String(value == null ? '' : value).replace(/^\uFEFF/, '').trim().toLowerCase();
    return limits.dangerousHeaders.map((header) => header.toLowerCase()).includes(normalized);
}

function cellValue(cell) {
    if (!cell || typeof cell !== 'object') return '';
    if (Object.prototype.hasOwnProperty.call(cell, 'v')) return cell.v;
    return '';
}

function isRelevantCell(cell) {
    if (!cell || typeof cell !== 'object') return false;
    if (Object.prototype.hasOwnProperty.call(cell, 'f')) return true;
    const value = cellValue(cell);
    return value !== '' && value != null;
}

export function assertSafeSpreadsheetHeaders(headers, overrides) {
    const limits = limitsFrom(overrides);
    for (const value of headers || []) {
        if (isDangerousHeader(value, limits)) {
            fail(
                'spreadsheet_dangerous_header',
                `Der Spaltenname "${String(value)}" ist aus Sicherheitsgründen nicht erlaubt.`,
                { header: String(value) }
            );
        }
    }
    return headers;
}

export function validateWorkbookSafety(workbook, overrides) {
    const limits = limitsFrom(overrides);
    const names = workbook && Array.isArray(workbook.SheetNames) ? workbook.SheetNames : [];
    if (!names.length) {
        fail('spreadsheet_no_sheets', 'Die Datei enthält keine verwertbaren Arbeitsblätter.');
    }
    if (names.length > limits.maxSheets) {
        fail(
            'spreadsheet_too_many_sheets',
            `Die Datei enthält zu viele Arbeitsblätter. Erlaubt sind höchstens ${limits.maxSheets}.`,
            { count: names.length, maxSheets: limits.maxSheets }
        );
    }

    let relevantCells = 0;
    let maxRows = 0;
    let maxColumns = 0;
    const sheetStats = [];

    for (const name of names) {
        const sheet = workbook && workbook.Sheets && workbook.Sheets[name];
        if (!sheet || typeof sheet !== 'object') {
            fail('spreadsheet_invalid_sheet', `Das Arbeitsblatt "${name}" konnte nicht gelesen werden.`, {
                sheet: String(name)
            });
        }

        const dimensions = rangeDimensions(sheet['!ref']);
        maxRows = Math.max(maxRows, dimensions.rows);
        maxColumns = Math.max(maxColumns, dimensions.columns);
        if (dimensions.rows > limits.maxRows) {
            fail(
                'spreadsheet_too_many_rows',
                `Das Arbeitsblatt "${name}" enthält zu viele Zeilen. Erlaubt sind höchstens ${limits.maxRows}.`,
                { sheet: name, rows: dimensions.rows, maxRows: limits.maxRows }
            );
        }
        if (dimensions.columns > limits.maxColumns) {
            fail(
                'spreadsheet_too_many_columns',
                `Das Arbeitsblatt "${name}" enthält zu viele Spalten. Erlaubt sind höchstens ${limits.maxColumns}.`,
                { sheet: name, columns: dimensions.columns, maxColumns: limits.maxColumns }
            );
        }

        let sheetCells = 0;
        const headerCandidates = [];
        for (const key of Object.keys(sheet)) {
            const address = cellAddress(key);
            if (!address) continue;
            const cell = sheet[key];
            if (isRelevantCell(cell)) sheetCells += 1;
            if (address.row <= limits.maxHeaderScanRows) {
                const value = cellValue(cell);
                if (typeof value === 'string' && value.trim()) headerCandidates.push(value);
            }
        }
        assertSafeSpreadsheetHeaders(headerCandidates, limits);
        relevantCells += sheetCells;
        if (relevantCells > limits.maxCells) {
            fail(
                'spreadsheet_too_many_cells',
                `Die Datei enthält zu viele relevante Zellen. Erlaubt sind höchstens ${limits.maxCells}.`,
                { cells: relevantCells, maxCells: limits.maxCells }
            );
        }
        sheetStats.push({ name: String(name), rows: dimensions.rows, columns: dimensions.columns, cells: sheetCells });
    }

    return { sheets: names.length, rows: maxRows, columns: maxColumns, cells: relevantCells, sheetStats };
}

export function safeSpreadsheetValue(value) {
    if (value == null) return '';
    if (value instanceof Date) {
        return Number.isNaN(value.getTime()) ? '' : value.toISOString();
    }
    if (
        typeof value === 'string' ||
        typeof value === 'number' && Number.isFinite(value) ||
        typeof value === 'boolean'
    ) {
        return value;
    }
    if (typeof value === 'bigint') return String(value);
    fail('spreadsheet_unsupported_value', 'Die Datei enthält einen nicht unterstützten Zellwert.');
    return '';
}

export function safeFormulaCachedValue(cell) {
    if (!cell || typeof cell !== 'object') return safeSpreadsheetValue(cell);
    if (Object.prototype.hasOwnProperty.call(cell, 'v')) return safeSpreadsheetValue(cell.v);
    return '';
}

export function normalizeSpreadsheetAoa(rows, overrides) {
    const list = Array.isArray(rows) ? rows : [];
    if (list.length) assertSafeSpreadsheetHeaders(list[0], overrides);
    return list.map((row) => {
        if (!Array.isArray(row)) {
            fail('spreadsheet_invalid_row', 'Eine Zeile der Tabelle konnte nicht sicher gelesen werden.');
        }
        return row.map((value) => safeSpreadsheetValue(value));
    });
}

export function safeObjectRowsFromAoa(rows, overrides) {
    const normalized = normalizeSpreadsheetAoa(rows, overrides);
    if (!normalized.length) return [];
    const headers = normalized[0].map((value) => String(value == null ? '' : value).trim());
    return normalized.slice(1).map((row) => {
        const record = Object.create(null);
        headers.forEach((header, index) => {
            if (header) record[header] = row[index] == null ? '' : row[index];
        });
        return record;
    });
}

export function parseSpreadsheetBytes(file, rawBytes, parser, overrides) {
    const checked = preflightSpreadsheetBytes(file, rawBytes, overrides);
    let workbook;
    try {
        workbook = parser(checked.bytes, { type: 'array', kind: checked.kind });
    } catch (error) {
        if (error instanceof SpreadsheetSafetyError) throw error;
        fail(
            'spreadsheet_parse_failed',
            `Die Datei "${checked.fileName}" ist beschädigt oder kann nicht gelesen werden.`,
            { fileName: checked.fileName }
        );
    }
    const stats = validateWorkbookSafety(workbook, overrides);
    return { workbook, kind: checked.kind, stats, fileName: checked.fileName };
}

export function spreadsheetSafetyMessage(error) {
    if (error instanceof SpreadsheetSafetyError) return error.message;
    return 'Die Datei konnte nicht sicher importiert werden.';
}

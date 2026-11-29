import { createRequire } from 'node:module';
import { afterEach, describe, expect, it } from 'vitest';
import {
    SPREADSHEET_SAFETY_LIMITS,
    SpreadsheetSafetyError,
    normalizeSpreadsheetAoa,
    parseSpreadsheetBytes,
    preflightSpreadsheetBatch,
    preflightSpreadsheetBytes,
    preflightSpreadsheetFile,
    safeFormulaCachedValue,
    safeObjectRowsFromAoa,
    validateWorkbookSafety
} from '../src/shared/spreadsheet-safety.js';
import { readFilesToAllSheets } from '../src/shared/tenant-settings-ui-utils-spreadsheet.js';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx');

function bytesOf(value) {
    if (value instanceof ArrayBuffer) return new Uint8Array(value);
    if (value instanceof Uint8Array) return value;
    return new Uint8Array(value.buffer, value.byteOffset || 0, value.byteLength);
}

class SyntheticFile {
    constructor(name, value, type = '') {
        this.name = name;
        this.type = type;
        this.bytes = typeof value === 'string' ? new TextEncoder().encode(value) : bytesOf(value);
        this.size = this.bytes.byteLength;
    }

    async arrayBuffer() {
        return this.bytes.slice().buffer;
    }
}

function workbookWithSheets(spec = {}) {
    const wb = XLSX.utils.book_new();
    const sheets = spec.sheets || [['Daten', [['ID', 'Wert'], ['00001', 7]]]];
    for (const [name, aoa] of sheets) {
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), name);
    }
    return wb;
}

function parseWorkbook(file, bytes) {
    return parseSpreadsheetBytes(
        file,
        bytes,
        (checkedBytes) => XLSX.read(checkedBytes, { type: 'array' })
    );
}

afterEach(() => {
    delete globalThis.XLSX;
});

describe('spreadsheet safety defaults', () => {
    it('verwendet zentrale dokumentierte Limits', () => {
        expect(SPREADSHEET_SAFETY_LIMITS).toMatchObject({
            maxFileBytes: 10 * 1024 * 1024,
            maxBatchBytes: 25 * 1024 * 1024,
            maxSheets: 16,
            maxRows: 50_000,
            maxColumns: 128,
            maxCells: 1_000_000
        });
    });

    it('akzeptiert kleine synthetische XLSX-Dateien', () => {
        const bytes = XLSX.write(workbookWithSheets(), { bookType: 'xlsx', type: 'array' });
        const file = new SyntheticFile(
            'klassen.xlsx',
            bytes,
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        );

        const result = parseWorkbook(file, bytes);
        expect(result.kind).toBe('xlsx');
        expect(result.stats.sheets).toBe(1);
    });

    it('akzeptiert synthetische XLS-Dateien aus der vorhandenen Toolchain', () => {
        const bytes = XLSX.write(workbookWithSheets(), { bookType: 'biff8', type: 'array' });
        const file = new SyntheticFile('altbestand.xls', bytes, 'application/vnd.ms-excel');

        const result = parseWorkbook(file, bytes);
        expect(result.kind).toBe('xls');
        expect(result.stats.sheets).toBe(1);
    });

    it('akzeptiert CSV und unterscheidet Text von Workbook-Formaten', () => {
        const content = 'ID;Datum;Wert\n00007;2026-01-02;ok\n';
        const file = new SyntheticFile('daten.csv', content, 'text/csv');
        const result = parseSpreadsheetBytes(
            file,
            file.bytes,
            (bytes) => XLSX.read(new TextDecoder('utf-8').decode(bytes), { type: 'string', FS: ';' })
        );

        expect(result.kind).toBe('csv');
        expect(result.stats.rows).toBe(2);
    });

    it('akzeptiert mehrere Worksheets innerhalb des Limits', () => {
        const workbook = workbookWithSheets({
            sheets: [
                ['Schueler', [['ID'], ['00001']]],
                ['Lehrer', [['Code'], ['ABC']]]
            ]
        });
        expect(validateWorkbookSafety(workbook).sheets).toBe(2);
    });
});

describe('spreadsheet safety rejections', () => {
    it('lehnt eine Datei über dem Größenlimit vor dem Lesen ab', () => {
        const file = new SyntheticFile('gross.xlsx', new Uint8Array(1), 'application/octet-stream');
        file.size = 11 * 1024 * 1024;

        expect(() => preflightSpreadsheetFile(file)).toThrowError(
            expect.objectContaining({ code: 'spreadsheet_file_too_large' })
        );
    });

    it('lehnt einen zu großen Batch vor dem Lesen ab', () => {
        const a = new SyntheticFile('a.csv', 'A\n1', 'text/csv');
        const b = new SyntheticFile('b.csv', 'B\n2', 'text/csv');
        const c = new SyntheticFile('c.csv', 'C\n3', 'text/csv');
        a.size = 9 * 1024 * 1024;
        b.size = 9 * 1024 * 1024;
        c.size = 9 * 1024 * 1024;

        expect(() => preflightSpreadsheetBatch([a, b, c])).toThrowError(
            expect.objectContaining({ code: 'spreadsheet_batch_too_large' })
        );
    });

    it('lehnt zu viele Sheets ab', () => {
        const workbook = workbookWithSheets({
            sheets: [['A', [['A']]], ['B', [['B']]]]
        });

        expect(() => validateWorkbookSafety(workbook, { maxSheets: 1 })).toThrowError(
            expect.objectContaining({ code: 'spreadsheet_too_many_sheets' })
        );
    });

    it('lehnt zu viele Zeilen ab', () => {
        const workbook = workbookWithSheets();
        workbook.Sheets.Daten['!ref'] = 'A1:A11';

        expect(() => validateWorkbookSafety(workbook, { maxRows: 10 })).toThrowError(
            expect.objectContaining({ code: 'spreadsheet_too_many_rows' })
        );
    });

    it('lehnt zu viele Spalten ab', () => {
        const workbook = workbookWithSheets();
        workbook.Sheets.Daten['!ref'] = 'A1:Z100';

        expect(() => validateWorkbookSafety(workbook, { maxColumns: 10 })).toThrowError(
            expect.objectContaining({ code: 'spreadsheet_too_many_columns' })
        );
    });

    it('lehnt zu viele relevante Zellen ab', () => {
        const workbook = workbookWithSheets();

        expect(() => validateWorkbookSafety(workbook, { maxCells: 1 })).toThrowError(
            expect.objectContaining({ code: 'spreadsheet_too_many_cells' })
        );
    });

    it.each(['__proto__', 'prototype', 'constructor'])(
        'lehnt gefährlichen Header %s ab',
        (header) => {
            const workbook = workbookWithSheets({
                sheets: [['Daten', [[header, 'Wert'], ['x', 1]]]]
            });

            expect(() => validateWorkbookSafety(workbook)).toThrowError(
                expect.objectContaining({ code: 'spreadsheet_dangerous_header' })
            );
        }
    );

    it('lehnt beschädigte Workbooks kontrolliert ab', () => {
        const bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4]);
        const file = new SyntheticFile('kaputt.xlsx', bytes, 'application/zip');

        expect(() =>
            parseSpreadsheetBytes(file, bytes, () => {
                throw new Error('corrupt zip');
            })
        ).toThrowError(expect.objectContaining({ code: 'spreadsheet_parse_failed' }));
    });

    it('lehnt Endung/Inhalt-Mismatch vor dem Parser ab', () => {
        const file = new SyntheticFile('getarnt.xlsx', 'ID;Name\n1;Demo', 'application/zip');

        expect(() => preflightSpreadsheetBytes(file, file.bytes)).toThrowError(
            expect.objectContaining({ code: 'spreadsheet_xlsx_signature_mismatch' })
        );
    });

    it('prüft die tatsächliche Bytegröße unabhängig von File-Metadaten', () => {
        const file = new SyntheticFile('daten.csv', 'A\n1', 'text/csv');
        file.size = 1;

        expect(() =>
            preflightSpreadsheetBytes(file, new Uint8Array(101), {
                maxFileBytes: 100
            })
        ).toThrowError(expect.objectContaining({ code: 'spreadsheet_file_too_large' }));
    });
});

describe('spreadsheet value safety', () => {
    it('erhält führende Nullen und normalisiert Datumswerte kontrolliert', () => {
        const rows = normalizeSpreadsheetAoa([
            ['ID', 'Datum', 'Leer'],
            ['00007', new Date('2026-01-02T00:00:00.000Z'), '']
        ]);

        expect(rows[1]).toEqual(['00007', '2026-01-02T00:00:00.000Z', '']);
    });

    it('nutzt Cachewerte von Formeln, ohne Formeln auszuwerten', () => {
        const formula = { t: 'n', f: 'UNTRUSTED_FORMULA()', v: 42 };
        expect(safeFormulaCachedValue(formula)).toBe(42);
        expect(safeFormulaCachedValue({ t: 'n', f: '1+2' })).toBe('');
    });

    it('erzeugt Objekte mit Null-Prototyp und abgelehnte Headern', () => {
        const rows = safeObjectRowsFromAoa([
            ['ID', 'Name'],
            ['0001', 'Demo Person']
        ]);

        expect(Object.getPrototypeOf(rows[0])).toBeNull();
        expect(rows[0].ID).toBe('0001');
        expect(() =>
            safeObjectRowsFromAoa([
                ['constructor'],
                ['value']
            ])
        ).toThrow(SpreadsheetSafetyError);
    });

    it('integriert Preflight in den gemeinsamen All-Sheets-Einstieg', async () => {
        globalThis.XLSX = XLSX;
        const wb = workbookWithSheets({
            sheets: [['A', [['Code'], ['001']]], ['B', [['Code'], ['002']]]]
        });
        const bytes = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        const file = new SyntheticFile('daten.xlsx', bytes, 'application/octet-stream');

        const result = await readFilesToAllSheets([file]);
        expect(result).toHaveLength(2);
        expect(result.map((sheet) => sheet.aoa[1][0])).toEqual(['001', '002']);
    });

    it('reicht gefährliche Header aus dem integrierten All-Sheets-Pfad zurück', async () => {
        globalThis.XLSX = XLSX;
        const workbook = workbookWithSheets({
            sheets: [['Daten', [['constructor'], ['value']]]]
        });
        const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
        const file = new SyntheticFile('daten.xlsx', bytes, 'application/octet-stream');

        await expect(readFilesToAllSheets([file])).rejects.toMatchObject({
            code: 'spreadsheet_dangerous_header'
        });
    });
});

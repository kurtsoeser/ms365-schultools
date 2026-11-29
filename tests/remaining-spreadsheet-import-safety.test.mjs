import { createRequire } from 'node:module';
import { afterEach, describe, expect, it } from 'vitest';
import { readFilesToAoaSheets } from '../src/shared/tenant-settings-ui-utils-students-lines.js';
import { readLifecycleSpreadsheetFile } from '../src/tools/schueler-lifecycle/schueler-lifecycle-import.js';
import {
    readAbaPortalFile
} from '../src/tools/srdp-anmeldung/srdp-abschlussarbeiten-parse.js';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx');

class SyntheticFile {
    constructor(name, value, type = '') {
        this.name = name;
        this.type = type;
        this.bytes = typeof value === 'string' ? new TextEncoder().encode(value) : new Uint8Array(value);
        this.size = this.bytes.byteLength;
    }

    async arrayBuffer() {
        return this.bytes.slice().buffer;
    }
}

function workbookFile(name, sheets, type = 'application/octet-stream', bookType = 'xlsx') {
    const wb = XLSX.utils.book_new();
    for (const [sheetName, aoa] of sheets) {
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), sheetName);
    }
    const bytes = XLSX.write(wb, { bookType, type: 'array' });
    return new SyntheticFile(name, bytes, type);
}

afterEach(() => {
    delete globalThis.XLSX;
});

describe('Lifecycle spreadsheet safety', () => {
    it('behält bestehendes Tabellen-Mapping und führende Nullen', async () => {
        globalThis.XLSX = XLSX;
        const file = workbookFile('lifecycle.xlsx', [
            ['Schueler', [
                ['Name', 'E-Mail', 'Klasse'],
                ['Demo Person', 'demo001@example.com', '001']
            ]]
        ]);

        const result = await readLifecycleSpreadsheetFile(file);
        expect(result.aoa).toEqual([
            ['Name', 'E-Mail', 'Klasse'],
            ['Demo Person', 'demo001@example.com', '001']
        ]);
    });

    it('unterstützt gültige CSV inklusive führender Nullen', async () => {
        globalThis.XLSX = XLSX;
        const file = new SyntheticFile(
            'lifecycle.csv',
            'Name;E-Mail;Klasse\r\nDemo Person;demo001@example.com;001\r\n',
            'text/csv'
        );

        const result = await readLifecycleSpreadsheetFile(file);
        expect(result.aoa[1][2]).toBe('001');
        expect(result.text).toContain('demo001@example.com');
    });

    it('stoppt bei Endung/Inhalt-Mismatch', async () => {
        globalThis.XLSX = XLSX;
        const file = new SyntheticFile(
            'lifecycle.xlsx',
            'Name;E-Mail;Klasse\nDemo;demo@example.com;1A',
            'application/zip'
        );

        await expect(readLifecycleSpreadsheetFile(file)).rejects.toMatchObject({
            code: 'spreadsheet_xlsx_signature_mismatch'
        });
    });

    it('stoppt bei gefährlichem Header vor der Lifecycle-Verarbeitung', async () => {
        globalThis.XLSX = XLSX;
        const file = workbookFile('lifecycle.xlsx', [
            ['Schueler', [['__proto__', 'Name'], ['x', 'Demo']]]
        ]);

        await expect(readLifecycleSpreadsheetFile(file)).rejects.toMatchObject({
            code: 'spreadsheet_dangerous_header'
        });
    });

    it('stoppt bei überschrittenem Zeilenlimit', async () => {
        globalThis.XLSX = XLSX;
        const file = workbookFile('lifecycle.xlsx', [
            ['Schueler', [
                ['Name', 'Klasse'],
                ['Demo A', '1A'],
                ['Demo B', '1B']
            ]]
        ]);

        await expect(readLifecycleSpreadsheetFile(file, { maxRows: 2 })).rejects.toMatchObject({
            code: 'spreadsheet_too_many_rows'
        });
    });
});

describe('Elternverteiler shared AOA safety', () => {
    it('liest CSV und XLSX im gemeinsamen Batchpfad', async () => {
        globalThis.XLSX = XLSX;
        const csv = new SyntheticFile(
            'eltern.csv',
            'Name;E-Mail;Klasse\r\nDemo Erziehungsberechtigt;eltern@example.com;001\r\n',
            'text/csv'
        );
        const xlsx = workbookFile('eltern.xlsx', [
            ['Kontakte', [
                ['Name', 'E-Mail', 'Klasse'],
                ['Demo Zwei', 'eltern2@example.com', '002']
            ]]
        ]);

        const sheets = await readFilesToAoaSheets([csv, xlsx]);
        expect(sheets.map((item) => item.aoa[1][2])).toEqual(['001', '002']);
    });

    it('lehnt eine übergroße Datei vor dem fachlichen Diff ab', async () => {
        globalThis.XLSX = XLSX;
        const file = new SyntheticFile('eltern.xlsx', new Uint8Array(1), 'application/octet-stream');
        file.size = 10 * 1024 * 1024 + 1;

        await expect(readFilesToAoaSheets([file])).rejects.toMatchObject({
            code: 'spreadsheet_file_too_large'
        });
    });

    it('lehnt gefährliche Header im Elternimport ab', async () => {
        globalThis.XLSX = XLSX;
        const file = workbookFile('eltern.xlsx', [
            ['Kontakte', [['prototype', 'E-Mail'], ['Demo', 'eltern@example.com']]]
        ]);

        await expect(readFilesToAoaSheets([file])).rejects.toMatchObject({
            code: 'spreadsheet_dangerous_header'
        });
    });
});

describe('sRDP/ABA spreadsheet safety', () => {
    it('behält bestehendes ABA-Mapping und Jahresfilterung', async () => {
        globalThis.XLSX = XLSX;
        const file = workbookFile('aba.xlsx', [
            ['Arbeiten', [
                ['Titel', 'Schüler/in', 'Klasse', 'Betreuer/in', 'Status'],
                ['Synthetische Arbeit', 'Demo Person', '1A - 2026/27', 'Demo Lehrkraft', 'genehmigt']
            ]]
        ]);

        const parsed = await readAbaPortalFile(file, '2027');

        expect(parsed.rows).toHaveLength(1);
        expect(parsed.rows[0]).toMatchObject({
            titel: 'Synthetische Arbeit',
            schuelerName: 'Demo Person',
            klasseCode: '1A',
            genehmigt: true
        });
    });

    it('lehnt beschädigte ABA-Datei vor SharePoint-Schreibaktionen ab', async () => {
        globalThis.XLSX = XLSX;
        const file = new SyntheticFile(
            'aba.xlsx',
            new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4]),
            'application/zip'
        );

        await expect(readAbaPortalFile(file, '2027')).rejects.toMatchObject({
            code: 'spreadsheet_parse_failed'
        });
    });

    it('lehnt gefährliche Header ab', async () => {
        globalThis.XLSX = XLSX;
        const dangerous = workbookFile('dangerous.xlsx', [
            ['Arbeiten', [['constructor', 'Titel'], ['x', 'Demo']]]
        ]);
        await expect(readAbaPortalFile(dangerous, '2027')).rejects.toMatchObject({
            code: 'spreadsheet_dangerous_header'
        });
    });

    it('akzeptiert synthetische Legacy-XLS-Dateien', async () => {
        globalThis.XLSX = XLSX;
        const file = workbookFile(
            'aba.xls',
            [['Arbeiten', [
                ['Titel', 'Schüler/in', 'Klasse', 'Status'],
                ['Legacy Demo', 'Demo Person', '2A - 2026/27', 'genehmigt']
            ]]],
            'application/vnd.ms-excel',
            'biff8'
        );

        const parsed = await readAbaPortalFile(file, '2027');
        expect(parsed.rows[0].titel).toBe('Legacy Demo');
    });

    it('wird am konfigurierten Spaltenlimit abgebrochen', async () => {
        globalThis.XLSX = XLSX;
        const file = workbookFile('columns.xlsx', [
            ['Arbeiten', [
                ['Titel', 'Schüler/in', 'Klasse'],
                ['Demo', 'Person', '1A']
            ]]
        ]);

        await expect(readAbaPortalFile(file, '2027', { maxColumns: 2 })).rejects.toMatchObject({
            code: 'spreadsheet_too_many_columns'
        });
    });
});

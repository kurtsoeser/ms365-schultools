import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { createContext, runInContext } from 'node:vm';
import { fileURLToPath } from 'node:url';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { readFilesToAoaSheets } from '../src/shared/tenant-settings-ui-utils-students-lines.js';
import { readSpreadsheetFile } from '../src/shared/tenant-settings-ui-utils-spreadsheet.js';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx');
const root = join(dirname(fileURLToPath(import.meta.url)), '..');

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

function workbookBytes(sheets, bookType = 'xlsx') {
    const wb = XLSX.utils.book_new();
    for (const [name, aoa] of sheets) {
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), name);
    }
    return XLSX.write(wb, { bookType, type: 'array' });
}

function lessonFile() {
    return new SyntheticFile(
        'lessons.xlsx',
        workbookBytes([
            ['Unterricht', [
                ['U-Nr', 'Lehrer', 'Fach', 'Klasse(n)', 'Schülergruppe'],
                ['0007', '001', 'MAT', '01A', 'G1']
            ]]
        ]),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
}

function teacherFile() {
    return new SyntheticFile(
        'lehrer.xlsx',
        workbookBytes([
            ['Lehrer', [
                ['Kürzel', 'E-Mail'],
                ['001', 'lehrer001@example.com']
            ]]
        ]),
        'application/octet-stream'
    );
}

function memberFile() {
    return new SyntheticFile(
        'schueler.xlsx',
        workbookBytes([
            ['Schueler', [
                ['Klasse', 'Gruppe', 'UPN'],
                ['001', 'G1', 'demo001@example.com']
            ]]
        ]),
        'application/octet-stream'
    );
}

function loadScript(relPath, setup = {}) {
    const sandbox = {
        console,
        XLSX,
        document: {
            readyState: 'complete',
            getElementById: () => null,
            addEventListener: () => {}
        },
        TextDecoder,
        Uint8Array,
        FileReader: undefined,
        ms365ReadKursteamSpreadsheetFile: readSpreadsheetFile,
        ...setup
    };
    sandbox.window = sandbox;
    createContext(sandbox);
    const full = join(root, relPath);
    runInContext(readFileSync(full, 'utf8'), sandbox, { filename: full });
    return sandbox.ms365Kursteam;
}

function importErrorToast(toasts) {
    expect(toasts.some((message) => String(message).includes('Import abgebrochen:'))).toBe(true);
}

afterEach(() => {
    delete globalThis.XLSX;
});

describe('readFilesToAoaSheets safety integration', () => {
    it('liest mehrere synthetische Dateien innerhalb des Batchlimits', async () => {
        globalThis.XLSX = XLSX;
        const first = new SyntheticFile('a.csv', 'Code;Name\n001;Demo A', 'text/csv');
        const second = new SyntheticFile('b.csv', 'Code;Name\n002;Demo B', 'text/csv');

        const sheets = await readFilesToAoaSheets([first, second]);
        expect(sheets).toHaveLength(2);
        expect(sheets.map((sheet) => sheet.aoa[1][0])).toEqual(['001', '002']);
    });

    it('lehnt einen übergroßen Batch vor dem Lesen ab', async () => {
        globalThis.XLSX = XLSX;
        const files = ['a', 'b', 'c'].map(
            (name) => new SyntheticFile(`${name}.csv`, 'A\n1', 'text/csv')
        );
        files.forEach((file) => {
            file.size = 9 * 1024 * 1024;
        });

        await expect(readFilesToAoaSheets(files)).rejects.toMatchObject({
            code: 'spreadsheet_batch_too_large'
        });
    });
});

describe('Kursteams lesson spreadsheet safety', () => {
    it('behält führende Nullen und fachliches Lesson-Mapping bei', async () => {
        globalThis.XLSX = XLSX;
        const toasts = [];
        const ns = loadScript('src/tools/kursteams/kursteam-import.js');
        ns.showToast = (message) => toasts.push(message);
        const processed = vi.fn();
        ns.processImportedData = processed;

        await ns.handleWebuntisLessonFile(lessonFile());

        expect(processed).toHaveBeenCalledOnce();
        expect(processed.mock.calls[0][0][0]).toMatchObject({
            Lehrer: '001',
            Fach: 'MAT',
            'Klasse(n)': '01A'
        });
        expect(toasts).not.toContain(expect.stringContaining('Import abgebrochen'));
    });

    it('stoppt vor dem Mapping bei Endung/Inhalt-Mismatch', async () => {
        globalThis.XLSX = XLSX;
        const toasts = [];
        const ns = loadScript('src/tools/kursteams/kursteam-import.js');
        ns.showToast = (message) => toasts.push(message);
        ns.processImportedData = vi.fn();
        const file = new SyntheticFile(
            'getarnt.xlsx',
            'Lehrer;Fach;Klasse\nLEH;MAT;1A',
            'application/zip'
        );

        await ns.handleWebuntisLessonFile(file);

        expect(ns.processImportedData).not.toHaveBeenCalled();
        importErrorToast(toasts);
    });

    it('stoppt bei zu vielen Sheets, bevor Daten verarbeitet werden', async () => {
        globalThis.XLSX = XLSX;
        const toasts = [];
        const ns = loadScript('src/tools/kursteams/kursteam-import.js', {
            ms365ReadKursteamSpreadsheetFile: (file) =>
                readSpreadsheetFile(file, { maxSheets: 1 })
        });
        ns.showToast = (message) => toasts.push(message);
        ns.processImportedData = vi.fn();
        const file = new SyntheticFile(
            'many.xlsx',
            workbookBytes([['A', [['Lehrer'], ['LEH']]], ['B', [['Fach'], ['MAT']]]]),
            'application/octet-stream'
        );
        await ns.handleWebuntisLessonFile(file);
        expect(ns.processImportedData).not.toHaveBeenCalled();
        expect(toasts.some((message) => message.includes('zu viele Arbeitsblätter'))).toBe(true);
    });

    it('stoppt bei zu vielen Zeilen vor der fachlichen Verarbeitung', async () => {
        globalThis.XLSX = XLSX;
        const toasts = [];
        const ns = loadScript('src/tools/kursteams/kursteam-import.js', {
            ms365ReadKursteamSpreadsheetFile: (file) =>
                readSpreadsheetFile(file, { maxRows: 2 })
        });
        ns.showToast = (message) => toasts.push(message);
        ns.processImportedData = vi.fn();
        const file = new SyntheticFile(
            'long.xlsx',
            workbookBytes([['Unterricht', [
                ['Lehrer', 'Fach', 'Klasse'],
                ['LEH1', 'MAT', '1A'],
                ['LEH2', 'DEU', '1B']
            ]]]),
            'application/octet-stream'
        );

        await ns.handleWebuntisLessonFile(file);

        expect(ns.processImportedData).not.toHaveBeenCalled();
        expect(toasts.some((message) => message.includes('zu viele Zeilen'))).toBe(true);
    });
});

describe('Kursteams teacher spreadsheet safety', () => {
    it('importiert synthetische CSV-Zuordnungen unverändert', async () => {
        globalThis.XLSX = XLSX;
        const ns = loadScript('src/tools/kursteams/kursteam-teacher-mapping.js');
        ns.showToast = vi.fn();
        ns.processTeacherMapping = vi.fn();
        const file = new SyntheticFile(
            'lehrer.csv',
            'Kürzel;E-Mail\r\n001;lehrer001@example.com\r\n',
            'text/csv'
        );

        await ns.handleTeacherMappingFile(file);

        expect(ns.processTeacherMapping).toHaveBeenCalledWith(
            expect.arrayContaining([
                expect.objectContaining({ Kürzel: '001', 'E-Mail': 'lehrer001@example.com' })
            ]),
            { replace: true }
        );
    });

    it('unterbindet Tenant-Schreibaktionen bei beschädigter XLSX-Datei', async () => {
        globalThis.XLSX = XLSX;
        const ns = loadScript('src/tools/kursteams/kursteam-teacher-mapping.js');
        const toasts = [];
        ns.showToast = (message) => toasts.push(message);
        ns.processTeacherMapping = vi.fn();
        const file = new SyntheticFile(
            'kaputt.xlsx',
            new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4]),
            'application/zip'
        );

        await ns.handleTeacherMappingFile(file);

        expect(ns.processTeacherMapping).not.toHaveBeenCalled();
        importErrorToast(toasts);
    });

    it('unterbindet Mapping bei gefährlichem Header', async () => {
        globalThis.XLSX = XLSX;
        const ns = loadScript('src/tools/kursteams/kursteam-teacher-mapping.js');
        ns.showToast = vi.fn();
        ns.processTeacherMapping = vi.fn();
        const file = new SyntheticFile(
            'unsafe.xlsx',
            workbookBytes([['Lehrer', [['constructor', 'E-Mail'], ['X', 'x@example.com']]]]),
            'application/octet-stream'
        );

        await ns.handleTeacherMappingFile(file);

        expect(ns.processTeacherMapping).not.toHaveBeenCalled();
    });

    it('liest gültige XLSX-Zuordnung mit führenden Nullen', async () => {
        globalThis.XLSX = XLSX;
        const ns = loadScript('src/tools/kursteams/kursteam-teacher-mapping.js');
        ns.showToast = vi.fn();
        ns.processTeacherMapping = vi.fn();

        await ns.handleTeacherMappingFile(teacherFile());

        expect(ns.processTeacherMapping.mock.calls[0][0][0].Kürzel).toBe('001');
    });
});

describe('Kursteams member spreadsheet safety', () => {
    it('importiert gültige XLSX-Mitglieder mit führenden Nullen in Klasse', async () => {
        globalThis.XLSX = XLSX;
        const ns = loadScript('src/tools/kursteams/kursteam-members.js');
        ns.showToast = vi.fn();
        ns.refreshStudentRosterUI = vi.fn();

        await ns.handleStudentRosterFile(memberFile());

        expect(ns.studentRoster.byClassGroup['001|G1'].size).toBe(1);
        expect([...ns.studentRoster.byClassGroup['001|G1']]).toEqual(['demo001@example.com']);
        expect(ns.refreshStudentRosterUI).toHaveBeenCalledOnce();
    });

    it('verhindert Roster- und UI-Veränderung bei zu großer Datei', async () => {
        globalThis.XLSX = XLSX;
        const ns = loadScript('src/tools/kursteams/kursteam-members.js');
        const toasts = [];
        ns.showToast = (message) => toasts.push(message);
        ns.refreshStudentRosterUI = vi.fn();
        const original = JSON.stringify({
            byClass: Object.keys(ns.studentRoster.byClass),
            byClassGroup: Object.keys(ns.studentRoster.byClassGroup)
        });
        const file = new SyntheticFile('gross.xlsx', new Uint8Array(1), 'application/octet-stream');
        file.size = 10 * 1024 * 1024 + 1;

        await ns.handleStudentRosterFile(file);

        expect(ns.processImportedData).toBeUndefined();
        expect(JSON.stringify({
            byClass: Object.keys(ns.studentRoster.byClass),
            byClassGroup: Object.keys(ns.studentRoster.byClassGroup)
        })).toBe(original);
        expect(ns.refreshStudentRosterUI).not.toHaveBeenCalled();
        importErrorToast(toasts);
    });
});

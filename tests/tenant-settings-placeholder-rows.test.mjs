/**
 * Platzhalterzeilen nach „+ Lehrkraft / + Schüler:in / + Fach“ dürfen nicht verworfen werden.
 */
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createContext, runInContext } from 'node:vm';
import { describe, it, expect, beforeAll } from 'vitest';
import { studentsToLines } from '../src/shared/tenant-settings-ui-students.js';
import { subjectsToLines } from '../src/shared/tenant-settings-ui-subjects.js';

const root = dirname(fileURLToPath(import.meta.url));
const projectRoot = join(root, '..');

function loadCore() {
    const sandbox = {
        console,
        localStorage: {
            getItem() {
                return null;
            },
            setItem() {},
            removeItem() {}
        }
    };
    sandbox.window = sandbox;
    createContext(sandbox);
    runInContext(
        readFileSync(join(projectRoot, 'src/shared/tenant-settings-core.js'), 'utf8'),
        sandbox,
        { filename: 'tenant-settings-core.js' }
    );
    return sandbox;
}

describe('Stammdaten Platzhalterzeilen', () => {
    /** @type {any} */
    let core;

    beforeAll(() => {
        core = loadCore();
    });

    it('parseLinesToTeachers behält leere Neu-Zeile (;;)', () => {
        const parse = core.ms365TenantSettingsParseTeachersLines;
        expect(parse('SOE;Söser;kurt@x.at\n;;')).toEqual([
            { code: 'SOE', name: 'Söser', email: 'kurt@x.at' },
            { code: '', name: '', email: '' }
        ]);
    });

    it('parseLinesToTeachers behält Zeile mit Name ohne Kürzel', () => {
        const parse = core.ms365TenantSettingsParseTeachersLines;
        expect(parse(';Neue Lehrkraft;')).toEqual([{ code: '', name: 'Neue Lehrkraft', email: '' }]);
    });

    it('parseLinesToStudents behält leere Neu-Zeile (;;)', () => {
        const parse = core.ms365TenantSettingsParseStudentsLines;
        expect(parse('1A;Max;max@x.at\n;;')).toEqual([
            { klasse: '1A', name: 'Max', email: 'max@x.at' },
            { klasse: '', name: '', email: '' }
        ]);
    });

    it('parseLinesToSubjects behält leere Neu-Zeile (;)', () => {
        const parse = core.ms365TenantSettingsParseSubjectsLines;
        expect(parse('MA;Mathematik\n;')).toEqual([
            { code: 'MA', name: 'Mathematik' },
            { code: '', name: '' }
        ]);
    });

    it('Roundtrip Lehrer: leere Zeile überlebt teachersToLines → parse', () => {
        const lines = [
            { code: 'A', name: 'Ada', email: 'a@x.at' },
            { code: '', name: '', email: '' }
        ]
            .map((x) =>
                `${String(x.code || '')
                    .trim()
                    .toUpperCase()};${String(x.name || '').trim()};${String(x.email || '')
                    .trim()
                    .toLowerCase()}`.trim()
            )
            .filter(Boolean)
            .join('\n');
        expect(lines).toContain(';;');
        const rows = core.ms365TenantSettingsParseTeachersLines(lines);
        expect(rows.some((r) => !r.code && !r.name && !r.email)).toBe(true);
    });

    it('Roundtrip Schüler: studentsToLines behält ;;', () => {
        const text = studentsToLines([
            { klasse: '1A', name: 'Max', email: 'max@x.at' },
            { klasse: '', name: '', email: '' }
        ]);
        expect(text.split(/\n/).some((l) => l === ';;')).toBe(true);
        expect(
            core.ms365TenantSettingsParseStudentsLines(text).some((r) => !r.klasse && !r.name && !r.email)
        ).toBe(true);
    });

    it('Roundtrip Fächer: subjectsToLines behält ;', () => {
        const text = subjectsToLines([
            { code: 'MA', name: 'Mathematik' },
            { code: '', name: '' }
        ]);
        expect(text.split(/\n/).some((l) => l === ';')).toBe(true);
        expect(core.ms365TenantSettingsParseSubjectsLines(text).some((r) => !r.code && !r.name)).toBe(
            true
        );
    });
});

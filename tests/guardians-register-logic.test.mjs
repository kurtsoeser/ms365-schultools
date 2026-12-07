import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
    deriveGuardianRegisterRows,
    filterGuardianRegisterRows,
    mergeGuardianImportIntoStudents,
    parseGuardianRegisterImportText,
    patchGuardianOnStudents,
    removeGuardianFromStudents
} from '../src/shared/guardians-register-logic.js';
import { parseRegisterHash, buildRegisterHash } from '../src/shared/stammdaten-register-mode.js';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

describe('guardians-register-logic', () => {
    const students = [
        {
            klasse: '1A',
            name: 'Max Kind',
            email: 'max@schule.at',
            parentPairs: [
                { name: 'Anna Eltern', email: 'anna@mail.at', phone: '0664' },
                { name: 'Bert Eltern', email: 'bert@mail.at' }
            ]
        },
        {
            klasse: '2B',
            name: 'Lisa Kind',
            email: 'lisa@schule.at',
            parentPairs: [{ name: 'Anna Eltern', email: 'anna@mail.at' }]
        }
    ];

    it('leitet deduplizierte Eltern mit Kindern und Klassen ab', () => {
        const rows = deriveGuardianRegisterRows(students);
        expect(rows).toHaveLength(2);
        const anna = rows.find((r) => r.email === 'anna@mail.at');
        expect(anna.name).toBe('Anna Eltern');
        expect(anna.children).toHaveLength(2);
        expect(anna.classCodes.sort()).toEqual(['1A', '2B']);
    });

    it('filtert nach Klasse und Suche', () => {
        const rows = deriveGuardianRegisterRows(students);
        expect(filterGuardianRegisterRows(rows, { klasse: '2B' })).toHaveLength(1);
        expect(filterGuardianRegisterRows(rows, { q: 'bert' })[0].email).toBe('bert@mail.at');
    });

    it('merged Import an Schüler und patcht/entfernt Eltern', () => {
        const parsed = parseGuardianRegisterImportText(
            'Name;E-Mail;Telefon;Klasse;Kind;Kind-E-Mail\nClara;clara@mail.at;;1A;Max Kind;max@schule.at'
        );
        expect(parsed).toHaveLength(1);
        const merged = mergeGuardianImportIntoStudents(students, parsed);
        expect(merged.linked).toBe(1);
        const max = merged.students.find((s) => s.email === 'max@schule.at');
        expect(max.parentPairs.some((p) => p.email === 'clara@mail.at')).toBe(true);

        const patched = patchGuardianOnStudents(merged.students, 'clara@mail.at', {
            name: 'Clara Neu'
        });
        expect(
            patched
                .find((s) => s.email === 'max@schule.at')
                .parentPairs.find((p) => p.email === 'clara@mail.at').name
        ).toBe('Clara Neu');

        const removed = removeGuardianFromStudents(patched, 'clara@mail.at');
        expect(
            removed.find((s) => s.email === 'max@schule.at').parentPairs.some((p) => p.email === 'clara@mail.at')
        ).toBe(false);
    });
});

describe('eltern register wiring', () => {
    it('mappt Hash und hat Tab/Panel', () => {
        expect(parseRegisterHash('#eltern').tabBtnId).toBe('tabMainEltern');
        expect(buildRegisterHash('tabMainEltern')).toBe('eltern');
        const html = readFileSync(join(root, 'tenant.html'), 'utf8');
        expect(html).toContain('id="tabMainEltern"');
        expect(html).toContain('id="panelMainEltern"');
        expect(html).toContain('tools/eltern-verteiler.html');
        const panel = readFileSync(join(root, 'src/shared/tenant-settings-ui-eltern-panel.js'), 'utf8');
        expect(panel).toContain('deriveGuardianRegisterRows');
        expect(panel).toContain('exportElternCsv');
    });
});

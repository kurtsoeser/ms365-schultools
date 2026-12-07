import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
    buildKlassenStructureTree,
    buildLehrerStructureTree,
    buildSchuelerStructureTree,
    buildSgaStructureTree,
    buildSchuelervertretungStructureTree
} from '../src/shared/stammdaten-list-structure.js';
import {
    STAMMDATEN_SCOPE_ORG_ROOTS,
    buildStammdatenScopeCanvasSlice
} from '../src/shared/stammdaten-organigramm-slice.js';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

describe('stammdaten list structure', () => {
    it('gruppiert Klassen nach Abschlussjahr inkl. Klassenvorstand', () => {
        const tree = buildKlassenStructureTree({
            classes: [
                {
                    code: '1A',
                    name: '1A',
                    year: '2030',
                    headName: 'Ada',
                    headEmail: 'ada@schule.at'
                },
                { code: '2B', name: '2B', year: '2029' }
            ]
        });
        expect(tree.scope).toBe('klassen');
        expect(tree.counts.classes).toBe(2);
        expect(tree.roots.length).toBe(2);
        const y2030 = tree.roots.find((r) => r.id === 'year:2030');
        expect(y2030.children[0].children[0].email).toBe('ada@schule.at');
    });

    it('listet Lehrkräfte flach unter einem Root', () => {
        const tree = buildLehrerStructureTree({
            teachers: [
                { name: 'Berta', email: 'berta@schule.at', code: 'BE' },
                { name: 'Adam', email: 'adam@schule.at', code: 'AD' }
            ]
        });
        expect(tree.counts.people).toBe(2);
        expect(tree.roots[0].children[0].label).toMatch(/Adam/);
    });

    it('hängt Schüler an ihre Klasse und behält Klassen ohne Schüler', () => {
        const tree = buildSchuelerStructureTree({
            classes: [
                { code: '1A', name: '1A', year: '2030' },
                { code: '2B', name: '2B', year: '2029' }
            ],
            students: [
                { name: 'Sam', email: 'sam@schule.at', klasse: '1A' },
                { name: 'Sue', email: 'sue@schule.at', klasse: '1A' }
            ]
        });
        expect(tree.counts.people).toBe(2);
        expect(tree.counts.classes).toBe(2);
        const y2030 = tree.roots.find((r) => r.id === 'year:2030');
        const c1a = y2030.children.find((c) => c.code === '1A');
        expect(c1a.children.length).toBe(2);
        const y2029 = tree.roots.find((r) => r.id === 'year:2029');
        expect(y2029.children[0].children.length).toBe(0);
    });
});

describe('stammdaten sga/sv structure', () => {
    it('ordnet SGA nach Lehrer-/Schüler-/Elternvertretung', () => {
        const tree = buildSgaStructureTree({
            sga: [
                { scope: 'teacher', name: 'Tina', email: 'tina@schule.at' },
                { scope: 'student', name: 'Sam', email: 'sam@schule.at' },
                { scope: 'external', name: 'Eva', email: 'eva@eltern.at' }
            ]
        });
        expect(tree.roots.map((r) => r.label)).toEqual([
            'Lehrervertretung',
            'Schülervertretung',
            'Elternvertretung'
        ]);
        expect(tree.roots[0].children[0].role).toMatch(/Lehrervertreter/);
        expect(tree.roots[1].children[0].role).toMatch(/Schülervertreter/);
        expect(tree.roots[2].children[0].role).toMatch(/Elternvertreter/);
    });

    it('zeigt Schülervertretung mit Sitzrollen', () => {
        const tree = buildSchuelervertretungStructureTree({
            studentCouncil: [
                { name: 'Anna', email: 'anna@schule.at', klasse: '5A' },
                { name: 'Ben', email: 'ben@schule.at', klasse: '6B' }
            ]
        });
        expect(tree.counts.people).toBe(2);
        expect(tree.roots[0].children[0].role).toMatch(/Schulsprecher/);
        expect(tree.roots[0].children[1].role).toMatch(/STV/);
    });
});

describe('stammdaten canvas slice roots', () => {
    it('schneidet Klassen/Schüler am Schüler-Ast und Lehrer am Lehrer-Board', () => {
        expect(STAMMDATEN_SCOPE_ORG_ROOTS.klassen).toContain('sec_schueler');
        expect(STAMMDATEN_SCOPE_ORG_ROOTS.schueler).toContain('sec_schueler');
        expect(STAMMDATEN_SCOPE_ORG_ROOTS.lehrer).toContain('sec_lehrer');
        expect(STAMMDATEN_SCOPE_ORG_ROOTS.sga).toContain('sga_board');
        expect(STAMMDATEN_SCOPE_ORG_ROOTS.schuelervertretung).toContain('sga_gruppe_schueler');

        const settings = {
            schulOrganigramm: {
                version: 2,
                nodes: [
                    {
                        id: 'sec_schueler',
                        type: 'section',
                        label: 'Schüler',
                        parentId: '',
                        order: 1
                    },
                    {
                        id: 'sec_jahrgang_2030',
                        type: 'section',
                        label: '2030',
                        parentId: 'sec_schueler',
                        order: 1
                    },
                    {
                        id: 'class_1A',
                        type: 'class',
                        label: '1A',
                        parentId: 'sec_jahrgang_2030',
                        order: 1,
                        refKind: 'class',
                        refKey: '1A'
                    },
                    {
                        id: 'sec_lehrer',
                        type: 'section',
                        label: 'Lehrkräfte',
                        parentId: '',
                        order: 2
                    },
                    {
                        id: 'sec_verwaltung',
                        type: 'section',
                        label: 'Verwaltung',
                        parentId: '',
                        order: 3
                    }
                ]
            }
        };
        const klassen = buildStammdatenScopeCanvasSlice(settings, 'klassen');
        expect(klassen.keepIds.has('sec_schueler')).toBe(true);
        expect(klassen.keepIds.has('class_1A')).toBe(true);
        expect(klassen.keepIds.has('sec_lehrer')).toBe(false);
        expect(klassen.keepIds.has('sec_verwaltung')).toBe(false);

        const lehrer = buildStammdatenScopeCanvasSlice(settings, 'lehrer');
        expect(lehrer.keepIds.has('sec_lehrer')).toBe(true);
        expect(lehrer.keepIds.has('sec_schueler')).toBe(false);
    });
});

describe('stammdaten list dual-view wiring', () => {
    it('verdrahtet Toggle in Bind und Mount-Modul', () => {
        const dual = readFileSync(join(root, 'src/shared/stammdaten-list-dual-view.js'), 'utf8');
        const bind = readFileSync(join(root, 'src/shared/tenant-settings-ui-bind.js'), 'utf8');
        expect(dual).toContain('mountStammdatenListDualView');
        expect(dual).toContain('wireTenantListDualViews');
        expect(dual).toContain("'klassen'");
        expect(dual).toContain("'lehrer'");
        expect(dual).toContain("'schueler'");
        expect(dual).toContain("'sga'");
        expect(dual).toContain("'schuelervertretung'");
        expect(dual).toContain('panelMainKlassen');
        expect(dual).toContain('panelMainLehrer');
        expect(dual).toContain('panelStudentsData');
        expect(dual).toContain('panelMainSga');
        expect(dual).toContain('panelStudentCouncilData');
        expect(bind).toContain('wireTenantListDualViews');
    });
});

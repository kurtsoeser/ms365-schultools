import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
    STAMMDATEN_VIEW_CANVAS,
    STAMMDATEN_VIEW_ORG,
    STAMMDATEN_VIEW_TABLE,
    normalizeStammdatenViewMode
} from '../src/shared/stammdaten-dual-view.js';
import {
    buildVerwaltungCanvasSlice,
    presentVerwaltungTableSections
} from '../src/shared/verwaltung-stammdaten-presenter.js';
import { buildVerwaltungStammdatenTree } from '../src/shared/verwaltung-stammdaten-tree.js';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

describe('stammdaten dual-view contract', () => {
    it('normalisiert table|org|canvas', () => {
        expect(normalizeStammdatenViewMode('org')).toBe(STAMMDATEN_VIEW_ORG);
        expect(normalizeStammdatenViewMode('canvas')).toBe(STAMMDATEN_VIEW_CANVAS);
        expect(normalizeStammdatenViewMode('table')).toBe(STAMMDATEN_VIEW_TABLE);
        expect(normalizeStammdatenViewMode('')).toBe(STAMMDATEN_VIEW_TABLE);
    });
});

describe('verwaltung presenter', () => {
    it('liefert Abschnitte mit Funktionszeilen aus dem Baum', () => {
        const settings = {
            adminRoles: [
                { code: 'DIREKTION', name: 'Direktion', tier: 'schulleitung' },
                { code: 'SEKRETARIAT', name: 'Sekretariat', tier: 'verwaltung' }
            ],
            admin: [
                {
                    name: 'Direktor',
                    email: 'direktor@ms365.schule',
                    role: 'Direktion'
                }
            ],
            schulOrganigramm: {
                version: 2,
                nodes: [
                    {
                        id: 'sec_schulleitung',
                        type: 'section',
                        label: 'Schulleitung',
                        parentId: '',
                        order: 1,
                        refKind: 'audience',
                        refKey: 'aud_schulleitung'
                    },
                    {
                        id: 'sec_verwaltung',
                        type: 'section',
                        label: 'Verwaltung (Personal)',
                        parentId: '',
                        order: 2,
                        refKind: 'audience',
                        refKey: 'aud_verwaltung'
                    },
                    {
                        id: 'role_direktion',
                        type: 'role',
                        label: 'Direktion',
                        parentId: 'sec_schulleitung',
                        order: 1,
                        refKind: 'adminRole',
                        refKey: 'DIREKTION'
                    },
                    {
                        id: 'role_sek',
                        type: 'role',
                        label: 'Sekretariat',
                        parentId: 'sec_verwaltung',
                        order: 1,
                        refKind: 'adminRole',
                        refKey: 'SEKRETARIAT'
                    }
                ]
            }
        };
        const treeSl = buildVerwaltungStammdatenTree(settings, { scope: 'schulleitung' });
        expect(treeSl.roots.some((r) => r.id === 'sec_schulleitung')).toBe(true);
        expect(treeSl.roots.some((r) => r.id === 'sec_verwaltung')).toBe(false);

        const presentedSl = presentVerwaltungTableSections(settings, { scope: 'schulleitung' });
        expect(presentedSl.scope).toBe('schulleitung');
        expect(presentedSl.sections.length).toBeGreaterThan(0);
        const schulleitung = presentedSl.sections.find((s) => /schulleitung/i.test(s.label));
        expect(schulleitung).toBeTruthy();
        expect(schulleitung.rows.some((r) => /direktion/i.test(r.label))).toBe(true);
        const dirRow = schulleitung.rows.find((r) => /direktion/i.test(r.label));
        expect(dirRow.people.some((p) => /direktor/i.test(p.email))).toBe(true);

        const presentedVw = presentVerwaltungTableSections(settings, { scope: 'verwaltung' });
        expect(presentedVw.scope).toBe('verwaltung');
        expect(presentedVw.sections.some((s) => /verwaltung/i.test(s.label))).toBe(true);
        expect(presentedVw.sections.some((s) => /schulleitung/i.test(s.label))).toBe(false);
        expect(
            presentedVw.sections.some((s) => s.rows.some((r) => /sekretariat/i.test(r.label)))
        ).toBe(true);

        const sliceSl = buildVerwaltungCanvasSlice(settings, { scope: 'schulleitung' });
        expect(sliceSl.keepIds.has('sec_schulleitung')).toBe(true);
        expect(sliceSl.keepIds.has('sec_verwaltung')).toBe(false);
        expect(sliceSl.layout.nodes.length).toBeGreaterThan(0);
    });
});

describe('verwaltung ui wiring', () => {
    it('nutzt Multi-View inkl. Canvas und Drawer statt Dauer-Split', () => {
        const src = readFileSync(join(root, 'src/shared/verwaltung-stammdaten-tree-ui.js'), 'utf8');
        expect(src).toContain('buildStammdatenViewToggle');
        expect(src).toContain('presentVerwaltungTableSections');
        expect(src).toContain('openStructureDrawer');
        expect(src).toContain('renderTableView');
        expect(src).toContain('renderCanvasView');
        expect(src).toContain('mountSchulOrganigrammLandkarte');
        expect(src).toContain("normalizeAdminStructureScope");
        expect(src).toContain("scope: structureScope");
        expect(src).not.toContain('split.appendChild(renderDetail');
    });

    it('Stammdaten-Nav und Register kennen Schulleitung getrennt von Verwaltung', () => {
        const nav = readFileSync(join(root, 'src/shared/stammdaten-nav-catalog.js'), 'utf8');
        const reg = readFileSync(join(root, 'src/shared/stammdaten-register-mode.js'), 'utf8');
        const html = readFileSync(join(root, 'tenant.html'), 'utf8');
        expect(nav).toContain("tabBtnId: 'tabMainSchulleitung'");
        expect(reg).toContain("schulleitung: 'tabMainSchulleitung'");
        expect(html).toContain('id="panelMainSchulleitung"');
        expect(html).toContain('id="tenantSchulleitungStructureTree"');
        expect(html).toContain('id="panelMainVerwaltung"');
    });
});

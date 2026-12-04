import { describe, it, expect } from 'vitest';
import {
    navSectionsForRole,
    viewsForRole,
    scopeFromState
} from '../src/tools/foerderkurse-planer/foerderkurse-planer-state.js';

describe('foerderkurse nav / UX roles', () => {
    it('Systemadministration only for admin, not koordinator', () => {
        const adminIds = viewsForRole('admin').map((v) => v.id);
        const koordIds = viewsForRole('koordinator').map((v) => v.id);
        expect(adminIds).toContain('einrichtung');
        expect(koordIds).not.toContain('einrichtung');
        expect(koordIds).toContain('liste');
        expect(koordIds).toContain('meine_kurse');
    });

    it('Meine Kurse available for Lehrkraft-Rollen', () => {
        for (const role of ['einreicher', 'trainingslehrer', 'koordinator', 'admin']) {
            const ids = viewsForRole(role).map((v) => v.id);
            expect(ids).toContain('meine_kurse');
        }
    });

    it('scopeFromState maps meine_kurse to mine_lehrer', () => {
        const scope = scopeFromState({
            view: 'meine_kurse',
            role: 'trainingslehrer',
            accountEmail: 't@schule.at'
        });
        expect(scope.scope).toBe('mine_lehrer');
    });

    it('nav sections keep Arbeit without System for Koordination', () => {
        const sections = navSectionsForRole('koordinator');
        expect(sections.some((s) => s.id === 'system')).toBe(false);
        expect(sections[0].items.some((v) => v.id === 'inbox_koord')).toBe(true);
    });
});

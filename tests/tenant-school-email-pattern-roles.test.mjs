import { beforeEach, describe, expect, it, vi } from 'vitest';

/**
 * Storage-Migration / Rollen-Trennung ohne DOM: Logik aus dem Modul via localStorage-Mock.
 */
describe('tenant school email pattern roles', () => {
    /** @type {Map<string, string>} */
    let store;

    beforeEach(() => {
        vi.resetModules();
        store = new Map();
        globalThis.localStorage = {
            getItem(k) {
                return store.has(k) ? store.get(k) : null;
            },
            setItem(k, v) {
                store.set(String(k), String(v));
            },
            removeItem(k) {
                store.delete(k);
            }
        };
        globalThis.window = globalThis;
        globalThis.document = {
            getElementById() {
                return null;
            }
        };
    });

    it('migriert Legacy schulweit auf teachers+students', async () => {
        store.set(
            'ms365-tenant-school-email-pattern-v1',
            JSON.stringify({ patternId: 'kuerzel.nachname', firstNameMode: 'all' })
        );
        const mod = await import('../src/shared/tenant-teacher-email-pattern-ui.js');
        const all = mod.readStoredEmailPatterns();
        expect(all.teachers.patternId).toBe('kuerzel.nachname');
        expect(all.teachers.firstNameMode).toBe('all');
        expect(all.students.patternId).toBe('kuerzel.nachname');
        expect(all.students.firstNameMode).toBe('all');
    });

    it('schreibt Lehrer und Schüler getrennt', async () => {
        const mod = await import('../src/shared/tenant-teacher-email-pattern-ui.js');
        mod.writeStoredEmailPattern('vorname.nachname', 'first', 'teachers');
        mod.writeStoredEmailPattern('nachname.v3', 'first', 'students');
        const all = mod.readStoredEmailPatterns();
        expect(all.teachers.patternId).toBe('vorname.nachname');
        expect(all.students.patternId).toBe('nachname.v3');
        expect(mod.readStoredEmailPatternForRole('students').patternId).toBe('nachname.v3');
    });
});

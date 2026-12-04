import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import {
    applyFkRoleFromSetup,
    resolveFkRolesForAccount,
    sortFkRoles,
    shellPreferredFkRole,
    fkRoleLabel,
    accountEmailsMatchAudienceUsers
} from '../src/tools/foerderkurse-planer/foerderkurse-planer-entra-role.js';
import {
    FK_PERMS_STORAGE_KEY,
    loadEffectiveFkPermissionsConfig
} from '../src/tools/foerderkurse-planer/foerderkurse-permissions-ui.js';
import { MS365_DEMO_DIREKTOR_EMAIL } from '../src/shared/demo-portal-teacher.js';

function memoryStorage() {
    /** @type {Record<string, string>} */
    const map = {};
    return {
        getItem(k) {
            return Object.prototype.hasOwnProperty.call(map, k) ? map[k] : null;
        },
        setItem(k, v) {
            map[k] = String(v);
        },
        removeItem(k) {
            delete map[k];
        }
    };
}

describe('foerderkurse entra role', () => {
    /** @type {Storage} */
    let store;
    const origLocal = globalThis.localStorage;
    const origWindow = globalThis.window;

    beforeEach(() => {
        store = memoryStorage();
        Object.defineProperty(globalThis, 'localStorage', {
            configurable: true,
            value: store
        });
        globalThis.window = {
            location: { search: '', href: 'https://app.example/foerderkurse-planer.html' },
            __ms365DashboardPersonasLast: null
        };
    });

    afterEach(() => {
        Object.defineProperty(globalThis, 'localStorage', {
            configurable: true,
            value: origLocal
        });
        globalThis.window = origWindow;
        vi.restoreAllMocks();
    });

    it('sortiert Rollen und wählt Preferenzen', () => {
        expect(sortFkRoles(['einreicher', 'admin', 'koordinator'])).toEqual([
            'admin',
            'koordinator',
            'einreicher'
        ]);
        expect(shellPreferredFkRole(['koordinator', 'admin'])).toBe('admin');
        expect(fkRoleLabel('admin')).toMatch(/Direktion/);
    });

    it('ohne E-Mail keine persistierte Direktion / Konto offen', () => {
        const state = { role: 'admin', demoRoleOverride: false };
        applyFkRoleFromSetup(state, '');
        expect(state.role).toBe('einreicher');
        expect(state.planerRoleSources.einreicher).toBe('konto-offen');
        expect(store.getItem('ms365-fk-planer-role-v1')).toBeNull();
    });

    it('Demo-Direktor wird admin', () => {
        const state = { role: 'einreicher', demoRoleOverride: false };
        applyFkRoleFromSetup(state, MS365_DEMO_DIREKTOR_EMAIL);
        expect(state.role).toBe('admin');
        expect(state.planerRoleSources.admin).toBe('demo-direktor');
    });

    it('Setup-Koordinator-Mail setzt koordinator', () => {
        store.setItem(
            'ms365-fk-setup-v1',
            JSON.stringify({ emailKoordinator: 'koord@schule.at' })
        );
        const state = { role: 'einreicher', demoRoleOverride: false };
        applyFkRoleFromSetup(state, 'koord@schule.at');
        expect(state.role).toBe('koordinator');
        expect(state.planerRoleSources.koordinator).toBe('setup-koordinator');
    });

    it('Vollzugriff-Person aus FK-Perms → admin', async () => {
        store.setItem(
            FK_PERMS_STORAGE_KEY,
            JSON.stringify({
                adminUsers: [{ mail: 'direktor@schule.at', displayName: 'Dir' }]
            })
        );
        const state = { accountEmail: 'direktor@schule.at', role: 'einreicher' };
        const resolved = await resolveFkRolesForAccount(state);
        expect(resolved.active).toBe('admin');
        expect(resolved.sources.admin).toBe('fk-admin-user');
    });

    it('Gesamtliste-Person → koordinator (Alle Kurse)', async () => {
        store.setItem(
            FK_PERMS_STORAGE_KEY,
            JSON.stringify({
                leserUsers: [{ mail: 'dave@schule.at', displayName: 'Dave Grohl' }]
            })
        );
        const state = { accountEmail: 'dave@schule.at', role: 'einreicher' };
        const resolved = await resolveFkRolesForAccount(state);
        expect(resolved.active).toBe('koordinator');
        expect(resolved.sources.koordinator).toBe('fk-leser-user');
    });

    it('Setup-Koordinator wird in effektive Vollzugriff-Users gemerged', () => {
        store.setItem(
            'ms365-fk-setup-v1',
            JSON.stringify({ emailKoordinator: 'dave@schule.at' })
        );
        store.setItem(FK_PERMS_STORAGE_KEY, JSON.stringify({ adminUsers: [] }));
        const eff = loadEffectiveFkPermissionsConfig();
        expect(eff.adminUsers.some((u) => u.mail === 'dave@schule.at')).toBe(true);
    });

    it('Setup-Koordinator + Vollzugriff → aktive Rolle koordinator', async () => {
        store.setItem(
            'ms365-fk-setup-v1',
            JSON.stringify({ emailKoordinator: 'dave@schule.at' })
        );
        store.setItem(
            FK_PERMS_STORAGE_KEY,
            JSON.stringify({
                adminUsers: [{ mail: 'dave@schule.at', displayName: 'Dave Grohl' }]
            })
        );
        const state = { accountEmail: 'dave@schule.at', role: 'einreicher' };
        const resolved = await resolveFkRolesForAccount(state);
        expect(resolved.roles).toContain('koordinator');
        expect(resolved.roles).toContain('admin');
        expect(resolved.active).toBe('koordinator');
        expect(resolved.sources.koordinator).toBe('setup-koordinator');
    });

    it('match Audience auch über email/upn Felder', () => {
        expect(
            accountEmailsMatchAudienceUsers(new Set(['dave@schule.at']), [
                { email: 'dave@schule.at', displayName: 'Dave' }
            ])
        ).toBe(true);
        expect(
            accountEmailsMatchAudienceUsers(new Set(['dave@schule.at']), [
                { userPrincipalName: 'dave@schule.at' }
            ])
        ).toBe(true);
    });
});

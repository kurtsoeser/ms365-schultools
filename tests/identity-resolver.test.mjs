import { describe, expect, it } from 'vitest';
import {
    buildIdentity,
    identityCan,
    toolPermissionsForIdentity
} from '../src/shared/identity-resolver.js';
import {
    mobileNavItemsForIdentity,
    mobileNavItemsForRole
} from '../src/shared/app-mobile-nav.js';

const KV_GROUP = '11111111-1111-1111-1111-111111111111';
const DIR_GROUP = '22222222-2222-2222-2222-222222222222';
const VW_GROUP = '33333333-3333-3333-3333-333333333333';

describe('zentraler Identitäts-Resolver', () => {
    it('KV-Gruppe gibt KV-Rechte nur für die eigene Klasse', () => {
        const id = buildIdentity({
            user: { email: 'huber@schule.at' },
            loggedIn: true,
            memberGroupIds: [KV_GROUP],
            groupRoles: { kv: [KV_GROUP] },
            stammdaten: { teacher: true, kvClasses: ['5AHK'] }
        });
        expect(id.roles).toContain('kv');
        expect(id.roles).toContain('lehrer');
        expect(id.kvClasses).toEqual(['5AHK']);
        expect(id.sources.kv).toContain('entra-gruppe');
        expect(identityCan(id, 'freistellungen', 'entscheiden')).toBe(true);
        expect(id.toolPermissions.freistellungen.scope).toBe('eigene-klasse');
        expect(mobileNavItemsForIdentity(id).map((i) => i.label)).toContain('Entscheiden');
    });

    it('Lehrkraft ohne KV bekommt kein Entscheiden', () => {
        const id = buildIdentity({
            user: { email: 'novak@schule.at' },
            loggedIn: true,
            stammdaten: { teacher: true }
        });
        expect(id.roles).toEqual(['lehrer']);
        expect(identityCan(id, 'freistellungen', 'entscheiden')).toBe(false);
        expect(mobileNavItemsForIdentity(id).map((i) => i.label)).not.toContain('Entscheiden');
        expect(mobileNavItemsForRole('lehrer').map((i) => i.label)).not.toContain('Entscheiden');
    });

    it('Schülerin sieht nur Eigenes und entscheidet nichts', () => {
        const id = buildIdentity({
            user: { email: 'lena@schule.at' },
            loggedIn: true,
            stammdaten: { student: true, studentClass: '5AHK' }
        });
        expect(id.roles).toEqual(['schueler']);
        expect(id.studentClass).toBe('5AHK');
        expect(identityCan(id, 'freistellungen', 'entscheiden')).toBe(false);
        expect(id.toolPermissions.freistellungen.scope).toBe('eigene');
        expect(id.toolPermissions.krankmeldungen.scope).toBe('eigene');
        expect(mobileNavItemsForIdentity(id).map((i) => i.label)).toEqual([
            'Start',
            'Kalender',
            'Antrag',
            'Matura',
            'Mehr'
        ]);
    });

    it('Direktion, Verwaltung und IT sind getrennt', () => {
        const direktion = buildIdentity({
            loggedIn: true,
            memberGroupIds: [DIR_GROUP],
            groupRoles: { direktion: [DIR_GROUP] }
        });
        expect(direktion.roles).toEqual(['direktion']);
        expect(identityCan(direktion, 'freistellungen', 'entscheiden')).toBe(true);
        expect(direktion.toolPermissions.krankmeldungen.scope).toBe('anzahl');
        expect(identityCan(direktion, 'krankmeldungen', 'bearbeiten')).toBe(false);

        const verwaltung = buildIdentity({
            loggedIn: true,
            memberGroupIds: [VW_GROUP],
            groupRoles: { verwaltung: [VW_GROUP] }
        });
        expect(verwaltung.roles).toEqual(['verwaltung']);
        expect(identityCan(verwaltung, 'freistellungen', 'entscheiden')).toBe(false);
        expect(identityCan(verwaltung, 'freistellungen', 'sehen')).toBe(false);
        expect(identityCan(verwaltung, 'krankmeldungen', 'bearbeiten')).toBe(true);
        expect(mobileNavItemsForIdentity(verwaltung).map((i) => i.label)).toContain('Eingang');

        const it = buildIdentity({ loggedIn: true, globalAdmin: true });
        expect(it.roles).toEqual(['it']);
        expect(identityCan(it, 'freistellungen', 'entscheiden')).toBe(false);
        expect(identityCan(it, 'it', 'admin')).toBe(true);
    });

    it('Mehrfachrollen bleiben erhalten (KV + Direktion)', () => {
        const id = buildIdentity({
            loggedIn: true,
            memberGroupIds: [KV_GROUP, DIR_GROUP],
            groupRoles: { kv: [KV_GROUP], direktion: [DIR_GROUP] },
            stammdaten: { teacher: true, kvClasses: ['8A'] }
        });
        expect(id.roles).toEqual(expect.arrayContaining(['direktion', 'kv', 'lehrer']));
        expect(id.toolPermissions.freistellungen.scope).toBe('alle');
    });

    it('unbekannt ist fail-closed', () => {
        const id = buildIdentity({ user: { email: 'neu@schule.at' }, loggedIn: true });
        expect(id.unknown).toBe(true);
        expect(id.roles).toEqual([]);
        for (const perms of Object.values(id.toolPermissions)) {
            expect(perms.sehen).toBe(false);
            expect(perms.entscheiden).toBe(false);
            expect(perms.admin).toBe(false);
        }
        expect(mobileNavItemsForIdentity(id).map((i) => i.label)).toEqual([
            'Start',
            'Kalender',
            'Mehr'
        ]);
        expect(mobileNavItemsForRole('admin').map((i) => i.label)).toEqual([
            'Start',
            'Kalender',
            'Mehr'
        ]);
    });

    it('Tool-Einstellung des IT-Admins ändert das Recht', () => {
        const lehrer = buildIdentity({ loggedIn: true, stammdaten: { teacher: true } });
        const granted = toolPermissionsForIdentity(lehrer, {
            freistellungen: { entscheiden: { roles: ['lehrer'] } }
        });
        expect(granted.freistellungen.entscheiden).toBe(true);

        const direktion = buildIdentity({
            loggedIn: true,
            memberGroupIds: [DIR_GROUP],
            groupRoles: { direktion: [DIR_GROUP] }
        });
        const revoked = toolPermissionsForIdentity(direktion, {
            freistellungen: { entscheiden: { roles: [], groups: [] } }
        });
        expect(revoked.freistellungen.entscheiden).toBe(false);

        const byGroup = toolPermissionsForIdentity(
            { roles: [], groups: [KV_GROUP], user: { email: '' } },
            { freistellungen: { entscheiden: { groups: [KV_GROUP] } } }
        );
        expect(byGroup.freistellungen.entscheiden).toBe(true);
    });
});

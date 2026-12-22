import { describe, expect, it } from 'vitest';
import {
    buildPublicDemoAppData,
    buildPublicDemoEinsammlerState,
    buildPublicDemoLfrItems,
    isPublicDemoActive,
    publicDemoIdentitySignals,
    publicDemoPlannerRoles,
    publicDemoPortalPersona,
    readPublicDemoSession
} from '../src/shared/public-demo-session.js';
import { buildIdentity } from '../src/shared/identity-resolver.js';

function memoryStore(initial) {
    const data = { ...(initial || {}) };
    return {
        getItem(key) {
            return Object.prototype.hasOwnProperty.call(data, key) ? data[key] : null;
        },
        setItem(key, value) {
            data[key] = String(value);
        },
        removeItem(key) {
            delete data[key];
        }
    };
}

describe('öffentliche Demo-Sitzung', () => {
    it('aktiviert die echte App nur auf Demo-Host oder lokal mit Sitzung', () => {
        const session = { role: 'lehrkraft', profile: 'bhs', startedAt: 1 };
        expect(isPublicDemoActive({ hostname: 'demo.ms365.schule', session })).toBe(true);
        expect(isPublicDemoActive({ hostname: 'localhost', session })).toBe(true);
        expect(isPublicDemoActive({ hostname: 'app.ms365.schule', session })).toBe(false);
        expect(isPublicDemoActive({ hostname: 'demo.ms365.schule', session: null })).toBe(false);
        expect(isPublicDemoActive({ hostname: 'localhost', session: null })).toBe(false);
    });

    it('liest nur bekannte Rollen aus der Sitzung', () => {
        const store = memoryStore({
            'ms365-public-demo-session-v1': JSON.stringify({ role: 'lehrkraft', profile: 'ahs' })
        });
        expect(readPublicDemoSession(store)).toMatchObject({ role: 'lehrkraft', profile: 'ahs' });
        store.setItem('ms365-public-demo-session-v1', JSON.stringify({ role: 'fremd' }));
        expect(readPublicDemoSession(store)).toBe(null);
    });

    it('ordnet Portal und App-Rolle ohne Microsoft-Konto zu', () => {
        expect(publicDemoPortalPersona('direktion')).toBe('lehrer');
        expect(publicDemoPortalPersona('verwaltung')).toBe('lehrer');
        expect(publicDemoPortalPersona('schueler')).toBe('schueler');
        expect(publicDemoPortalPersona('it')).toBe('it');
        expect(publicDemoPlannerRoles({ role: 'lehrkraft' }).lfr).toBe('lehrer');
        expect(publicDemoPlannerRoles({ role: 'direktion' }).freistellung).toEqual(['direktion']);
        expect(publicDemoPlannerRoles({ role: 'lehrkraft' }).freistellung).toEqual(['kv']);

        const teacher = buildIdentity(publicDemoIdentitySignals({ role: 'lehrkraft', profile: 'bhs' }));
        expect(teacher.loggedIn).toBe(true);
        expect(teacher.roles).toEqual(expect.arrayContaining(['kv', 'lehrer']));
        expect(teacher.user.email).toBe('thomas.huber@ms365-demo-schule.example');

        const direktion = buildIdentity(publicDemoIdentitySignals({ role: 'direktion', profile: 'bhs' }));
        expect(direktion.roles).toContain('direktion');
        expect(direktion.user.name).toContain('Anna Berger');
    });

    it('übersetzt Demo-Daten in die Speicher der echten Werkzeuge', () => {
        const session = { role: 'lehrkraft', profile: 'bhs', startedAt: 1 };
        const stamm = buildPublicDemoAppData(session, new Date(2026, 11, 22));
        expect(stamm.core.schoolName).toBe('MS365 Demo Schule');
        expect(stamm.core.teachers.some((row) => row.email === 'thomas.huber@ms365-demo-schule.example')).toBe(true);
        expect(stamm.setup.intranetSiteUrl).toBe('');

        const lfr = buildPublicDemoLfrItems(session, new Date(2026, 11, 22));
        expect(lfr.length).toBeGreaterThanOrEqual(3);
        expect(lfr.every((item) => item.lehrerEmail.endsWith('@ms365-demo-schule.example'))).toBe(true);
        expect(lfr.some((item) => item.status === 'Ausstehend')).toBe(true);

        const einsammler = buildPublicDemoEinsammlerState(session, new Date(2026, 11, 22));
        expect(einsammler.einsammler.length).toBeGreaterThanOrEqual(3);
        expect(einsammler.einsammler[0].erstellerEmail).toBe('thomas.huber@ms365-demo-schule.example');
        expect(einsammler.antworten.length).toBeGreaterThan(einsammler.einsammler.length);
    });
});

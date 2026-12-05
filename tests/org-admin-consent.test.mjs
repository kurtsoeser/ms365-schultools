import { describe, expect, it } from 'vitest';
import {
    ORG_CONSENT_IT_KEY,
    ORG_CONSENT_PORTAL_KEY,
    ORG_CONSENT_STORAGE_KEY,
    buildOrgAdminConsentUrl,
    consumeOrgAdminConsentReturn,
    encodeOrgConsentState,
    getOrgAdminConsentStatus,
    isAdminConsentRequiredError,
    isOrgAdminConsentComplete,
    markOrgAdminConsentApp,
    markOrgAdminConsentComplete,
    orgConsentScopesForApp,
    parseOrgConsentState,
    resolvePlaybookConsentHref,
    startOrgAdminConsentFlow,
    teacherAdminConsentHint
} from '../src/shared/org-admin-consent.js';

function memoryStorage(seed) {
    const map = new Map(Object.entries(seed || {}));
    return {
        getItem: (key) => (map.has(key) ? map.get(key) : null),
        setItem: (key, value) => map.set(key, String(value)),
        removeItem: (key) => map.delete(key)
    };
}

describe('org-admin-consent', () => {
    const env = {
        MS365_MSAL_CONFIG: {
            clientId: 'portal-client-id',
            itClientId: 'it-client-id',
            redirectUri: 'https://app.example/ms365-schooltool.html?x=1',
            authority: 'https://login.microsoftonline.com/organizations'
        },
        MS365_LICENSE_API: { scope: 'api://license/License.Access' },
        MS365_ELECTION_API: {
            scope: 'api://license/Election.Access',
            fallbackScope: 'api://license/License.Access'
        },
        MS365_KURSTEAMS_API: { scope: 'api://kursteams/Kursteams.Create' }
    };

    it('baut Admin-Consent-URL nur mit Graph /.default (kein Mix mit Custom-APIs)', () => {
        const url = buildOrgAdminConsentUrl({ app: 'portal', env });
        const parsed = new URL(url);
        expect(parsed.pathname).toContain('/organizations/v2.0/adminconsent');
        expect(parsed.searchParams.get('client_id')).toBe('portal-client-id');
        expect(parsed.searchParams.get('redirect_uri')).toBe('https://app.example/ms365-schooltool.html');
        expect(parsed.searchParams.get('state')).toBe(encodeOrgConsentState('portal'));
        expect(parsed.searchParams.get('scope')).toBe('https://graph.microsoft.com/.default');
        expect(orgConsentScopesForApp('portal', env)).toEqual(['https://graph.microsoft.com/.default']);
    });

    it('baut Admin-Consent-URL für IT ebenfalls nur mit Graph /.default', () => {
        expect(orgConsentScopesForApp('it', env)).toEqual(['https://graph.microsoft.com/.default']);
        const url = buildOrgAdminConsentUrl({ app: 'it', env });
        expect(new URL(url).searchParams.get('client_id')).toBe('it-client-id');
        expect(new URL(url).searchParams.get('scope')).toBe('https://graph.microsoft.com/.default');
        expect(parseOrgConsentState(new URL(url).searchParams.get('state'))).toBe('it');
    });

    it('merkt Portal/IT-Flags und Complete erst wenn beide gesetzt sind', () => {
        const storage = memoryStorage();
        expect(isOrgAdminConsentComplete(storage)).toBe(false);
        markOrgAdminConsentApp('portal', storage);
        expect(getOrgAdminConsentStatus(storage)).toEqual({
            portal: true,
            it: false,
            complete: false
        });
        markOrgAdminConsentApp('it', storage);
        expect(storage.getItem(ORG_CONSENT_PORTAL_KEY)).toBe('1');
        expect(storage.getItem(ORG_CONSENT_IT_KEY)).toBe('1');
        expect(storage.getItem(ORG_CONSENT_STORAGE_KEY)).toBe('1');
        expect(isOrgAdminConsentComplete(storage)).toBe(true);
    });

    it('markiert beide Apps auf einmal als freigegeben', () => {
        const storage = memoryStorage();
        markOrgAdminConsentComplete(storage);
        expect(isOrgAdminConsentComplete(storage)).toBe(true);
        expect(getOrgAdminConsentStatus(storage)).toEqual({
            portal: true,
            it: true,
            complete: true
        });
    });

    it('startet IT-only ohne Portal-Kette', () => {
        const session = memoryStorage();
        const assigned = [];
        const url = startOrgAdminConsentFlow({
            env,
            session,
            app: 'it',
            assignUrl: (u) => assigned.push(u),
            returnHref: 'tools/playbook-daten-import-verknuepfen.html#consent'
        });
        expect(assigned[0]).toBe(url);
        expect(assigned[0]).toContain('it-client-id');
        expect(String(session.getItem('ms365-org-consent-chain-v1'))).toBe('0');
    });

    it('verkettet nach Portal-Return zur IT-Consent-URL', () => {
        const storage = memoryStorage();
        const session = memoryStorage({
            'ms365-org-consent-chain-v1': '1',
            'ms365-org-consent-return-v1': 'tools/playbook-daten-import-verknuepfen.html#consent'
        });
        const assigned = [];
        const result = consumeOrgAdminConsentReturn({
            search: '?admin_consent=True&tenant=abc&state=' + encodeOrgConsentState('portal'),
            storage,
            session,
            env,
            assignUrl: (url) => assigned.push(url)
        });
        expect(result.handled).toBe(true);
        expect(result.ok).toBe(true);
        expect(result.app).toBe('portal');
        expect(result.status.portal).toBe(true);
        expect(assigned[0]).toContain('/v2.0/adminconsent');
        expect(assigned[0]).toContain('it-client-id');
    });

    it('kehrt nach IT-Return zur Blaupause zurück', () => {
        const storage = memoryStorage({
            [ORG_CONSENT_PORTAL_KEY]: '1'
        });
        const session = memoryStorage({
            'ms365-org-consent-chain-v1': '1',
            'ms365-org-consent-return-v1': 'tools/playbook-daten-import-verknuepfen.html#consent'
        });
        const assigned = [];
        const result = consumeOrgAdminConsentReturn({
            search: '?admin_consent=True&state=' + encodeOrgConsentState('it'),
            storage,
            session,
            env,
            assignUrl: (url) => assigned.push(url)
        });
        expect(result.ok).toBe(true);
        expect(result.status.complete).toBe(true);
        expect(assigned[0]).toBe('tools/playbook-daten-import-verknuepfen.html#consent');
    });

    it('startet Consent-Navigation im Haupt-Tab (assign callback)', () => {
        const session = memoryStorage();
        const assigned = [];
        const url = startOrgAdminConsentFlow({
            env,
            session,
            assignUrl: (u) => assigned.push(u),
            chainIt: true,
            returnHref: 'tools/playbook-daten-import-verknuepfen.html#consent'
        });
        expect(assigned.length).toBe(1);
        expect(assigned[0]).toBe(url);
        expect(String(session.getItem('ms365-org-consent-chain-v1'))).toBe('1');
    });

    it('erkennt Admin-Consent-Fehler und liefert Lehrer-Hinweis', () => {
        expect(isAdminConsentRequiredError({ errorCode: 'consent_required' })).toBe(true);
        expect(isAdminConsentRequiredError({ message: 'AADSTS65001: consent' })).toBe(true);
        expect(isAdminConsentRequiredError({ message: 'network offline' })).toBe(false);
        expect(resolvePlaybookConsentHref('/tools/freistellung-planer.html')).toContain(
            'playbook-daten-import-verknuepfen.html#consent'
        );
        expect(teacherAdminConsentHint('/index.html').message).toMatch(/Administratorgenehmigung/);
    });
});

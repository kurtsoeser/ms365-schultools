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
    orgConsentScopesForApp,
    parseOrgConsentState,
    resolvePlaybookConsentHref,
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

    it('baut Admin-Consent-URL für Portal inkl. Graph und License/Election', () => {
        const url = buildOrgAdminConsentUrl({ app: 'portal', env });
        const parsed = new URL(url);
        expect(parsed.pathname).toContain('/organizations/v2.0/adminconsent');
        expect(parsed.searchParams.get('client_id')).toBe('portal-client-id');
        expect(parsed.searchParams.get('redirect_uri')).toBe('https://app.example/ms365-schooltool.html');
        expect(parsed.searchParams.get('state')).toBe(encodeOrgConsentState('portal'));
        const scope = parsed.searchParams.get('scope') || '';
        expect(scope).toContain('https://graph.microsoft.com/.default');
        expect(scope).toContain('api://license/License.Access');
        expect(scope).toContain('api://license/Election.Access');
    });

    it('baut Admin-Consent-URL für IT inkl. Kursteams.Create', () => {
        const scopes = orgConsentScopesForApp('it', env);
        expect(scopes).toContain('https://graph.microsoft.com/.default');
        expect(scopes).toContain('api://kursteams/Kursteams.Create');
        const url = buildOrgAdminConsentUrl({ app: 'it', env });
        expect(new URL(url).searchParams.get('client_id')).toBe('it-client-id');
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

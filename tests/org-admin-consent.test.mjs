import { describe, expect, it } from 'vitest';
import {
    ENTRA_ENTERPRISE_APPS_URL,
    ORG_CONSENT_IT_APP_NAME,
    ORG_CONSENT_IT_KEY,
    ORG_CONSENT_PORTAL_APP_NAME,
    ORG_CONSENT_PORTAL_KEY,
    ORG_CONSENT_STORAGE_KEY,
    buildEnterpriseAppPermissionsUrl,
    buildOrgAdminConsentUrl,
    consumeOrgAdminConsentReturn,
    encodeOrgConsentState,
    getOrgAdminConsentStatus,
    getOrgConsentLastFlash,
    getOrgConsentLastReturn,
    rememberOrgConsentFlash,
    resolveOrgConsentReturnHref,
    isAdminConsentRequiredError,
    isOrgAdminConsentComplete,
    markOrgAdminConsentApp,
    markOrgAdminConsentComplete,
    oauth2GrantsSuggestOrgConsent,
    orgConsentScopesForApp,
    orgConsentStartUserHint,
    parseOrgConsentState,
    probeOrgAdminConsentFromGraph,
    resolveOrgConsentAppMeta,
    resolvePlaybookConsentHref,
    scopesSuggestOrgConsent,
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

    it('erkennt ausreichende Grant-Scopes für Portal und IT', () => {
        expect(scopesSuggestOrgConsent('Sites.ReadWrite.All Group.Read.All', 'portal')).toBe(true);
        expect(scopesSuggestOrgConsent('User.Read', 'portal')).toBe(false);
        expect(scopesSuggestOrgConsent('Group.ReadWrite.All Directory.ReadWrite.All', 'it')).toBe(true);
        expect(scopesSuggestOrgConsent('User.Read offline_access', 'it')).toBe(false);
        expect(
            oauth2GrantsSuggestOrgConsent([{ scope: 'Sites.ReadWrite.All offline_access' }], 'portal')
        ).toBe(true);
    });

    it('probeOrgAdminConsentFromGraph setzt Flags bei vorhandenen Grants', async () => {
        const storage = memoryStorage();
        const probe = await probeOrgAdminConsentFromGraph({
            env,
            storage,
            applyLocalFlags: true,
            getGraphToken: async () => 'tok',
            graphJson: async (_method, path) => {
                const p = decodeURIComponent(String(path || ''));
                if (p.includes('servicePrincipals') && p.includes('portal-client-id')) {
                    return { value: [{ id: 'sp-portal', appId: 'portal-client-id' }] };
                }
                if (p.includes('servicePrincipals') && p.includes('it-client-id')) {
                    return { value: [{ id: 'sp-it', appId: 'it-client-id' }] };
                }
                if (p.includes('oauth2PermissionGrants') && p.includes('sp-portal')) {
                    return { value: [{ scope: 'Sites.ReadWrite.All Group.Read.All' }] };
                }
                if (p.includes('oauth2PermissionGrants') && p.includes('sp-it')) {
                    return { value: [{ scope: 'Group.ReadWrite.All Directory.ReadWrite.All' }] };
                }
                return { value: [] };
            }
        });
        expect(probe.complete).toBe(true);
        expect(probe.portal).toBe(true);
        expect(probe.it).toBe(true);
        expect(isOrgAdminConsentComplete(storage)).toBe(true);
        expect(probe.message).toMatch(/Portal- und IT-App/i);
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
        expect(assigned[0]).toContain('tools/playbook-daten-import-verknuepfen.html#consent');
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

    it('liefert Unternehmensanwendungs-Übersicht ohne ManagedApp-objectId', () => {
        expect(buildEnterpriseAppPermissionsUrl('')).toBe(ENTRA_ENTERPRISE_APPS_URL);
        expect(buildEnterpriseAppPermissionsUrl('it-client-id')).toBe(ENTRA_ENTERPRISE_APPS_URL);
        expect(buildEnterpriseAppPermissionsUrl('it-client-id')).toContain('StartboardApplicationsMenuBlade');
        expect(buildEnterpriseAppPermissionsUrl('it-client-id')).not.toContain('ManagedAppMenuBlade');
        expect(buildEnterpriseAppPermissionsUrl('it-client-id')).not.toContain('RegisteredApps');
        expect(buildEnterpriseAppPermissionsUrl('it-client-id', 'sp-object-id')).toContain(
            'ManagedAppMenuBlade'
        );
        expect(buildEnterpriseAppPermissionsUrl('it-client-id', 'sp-object-id')).toContain(
            'objectId/sp-object-id'
        );
        const meta = resolveOrgConsentAppMeta('it', env);
        expect(meta.displayName).toBe(ORG_CONSENT_IT_APP_NAME);
        expect(meta.clientId).toBe('it-client-id');
        expect(meta.enterpriseAppsUrl).toBe(ENTRA_ENTERPRISE_APPS_URL);
        expect(meta.permissionsUrl).toBe(ENTRA_ENTERPRISE_APPS_URL);
        expect(resolveOrgConsentAppMeta('portal', env).displayName).toBe(ORG_CONSENT_PORTAL_APP_NAME);
        expect(orgConsentStartUserHint('portal')).toMatch(/Flash|Rechte-Liste/i);
        expect(orgConsentStartUserHint('it')).toMatch(/Berechtigungen/);
    });

    it('merkt Tenant und App nach erfolgreicher Consent-Rückkehr', () => {
        const storage = memoryStorage();
        const session = memoryStorage({
            'ms365-org-consent-chain-v1': '0',
            'ms365-org-consent-return-v1': 'tools/playbook-daten-import-verknuepfen.html#consent'
        });
        const result = consumeOrgAdminConsentReturn({
            search:
                '?admin_consent=True&tenant=tenant-guid-123&state=' + encodeOrgConsentState('it'),
            storage,
            session,
            env
        });
        expect(result.ok).toBe(true);
        expect(result.tenant).toBe('tenant-guid-123');
        expect(getOrgConsentLastReturn(storage)).toEqual({
            tenant: 'tenant-guid-123',
            app: 'it'
        });
        expect(getOrgConsentLastFlash(storage)).toMatch(/admin_consent=True/i);
    });

    it('baut absolute Rückkehr-URL und speichert Flash-Query', () => {
        const abs = resolveOrgConsentReturnHref('tools/playbook-daten-import-verknuepfen.html#consent', {
            MS365_MSAL_CONFIG: { redirectUri: 'https://app.example/ms365-schooltool.html' },
            location: { origin: 'https://app.example', href: 'https://app.example/tools/x.html' }
        });
        expect(abs).toBe('https://app.example/tools/playbook-daten-import-verknuepfen.html#consent');
        const storage = memoryStorage();
        rememberOrgConsentFlash('?admin_consent=True&state=' + encodeOrgConsentState('portal'), storage);
        expect(getOrgConsentLastFlash(storage)).toMatch(/admin_consent=True/);
    });
});

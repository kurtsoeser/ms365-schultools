/**
 * Organisations-Admin-Consent für Portal- und IT-App.
 * Einmal bewusst für die ganze Schule – nicht nur persönliche Admin-Zustimmung.
 */

export const ORG_CONSENT_STORAGE_KEY = 'ms365-onboarding-org-consent-verified-v1';
export const ORG_CONSENT_PORTAL_KEY = 'ms365-org-consent-portal-v1';
export const ORG_CONSENT_IT_KEY = 'ms365-org-consent-it-v1';
export const ORG_CONSENT_CHAIN_KEY = 'ms365-org-consent-chain-v1';
export const ORG_CONSENT_RETURN_KEY = 'ms365-org-consent-return-v1';
export const ORG_CONSENT_LAST_TENANT_KEY = 'ms365-org-consent-last-tenant-v1';
export const ORG_CONSENT_LAST_APP_KEY = 'ms365-org-consent-last-app-v1';
export const ORG_CONSENT_PENDING_KEY = 'ms365-org-consent-pending-v1';
export const ORG_CONSENT_LAST_FLASH_KEY = 'ms365-org-consent-last-flash-v1';
export const ORG_CONSENT_STATE_PREFIX = 'ms365_org_consent:';

export const PLAYBOOK_CONSENT_HREF = 'tools/playbook-daten-import-verknuepfen.html#consent';

/** Anzeigenamen der Multi-Tenant-Apps (Suche in Unternehmensanwendungen). */
export const ORG_CONSENT_PORTAL_APP_NAME = 'ms365-schooltool';
export const ORG_CONSENT_IT_APP_NAME = 'ms365-schultools-it';

/** Entra: Unternehmensanwendungen (nicht App-Registrierungen des Herausgebers). */
export const ENTRA_ENTERPRISE_APPS_URL =
    'https://entra.microsoft.com/#view/Microsoft_AAD_IAM/StartboardApplicationsMenuBlade/~/AppAppsPreview';

/**
 * @param {Storage|null|undefined} [storage]
 */
function storeOf(storage) {
    if (storage) return storage;
    try {
        return typeof localStorage !== 'undefined' ? localStorage : null;
    } catch {
        return null;
    }
}

/**
 * @param {Storage|null|undefined} [session]
 */
function sessionOf(session) {
    if (session) return session;
    try {
        return typeof sessionStorage !== 'undefined' ? sessionStorage : null;
    } catch {
        return null;
    }
}

/**
 * @param {string} key
 * @param {Storage|null|undefined} [storage]
 */
function readFlag(key, storage) {
    const store = storeOf(storage);
    if (!store || typeof store.getItem !== 'function') return false;
    try {
        return String(store.getItem(key) || '') === '1';
    } catch {
        return false;
    }
}

/**
 * @param {string} key
 * @param {boolean} on
 * @param {Storage|null|undefined} [storage]
 */
function writeFlag(key, on, storage) {
    const store = storeOf(storage);
    if (!store) return;
    try {
        if (on) store.setItem(key, '1');
        else store.removeItem(key);
    } catch {
        /* ignore */
    }
}

/**
 * @param {{ MS365_MSAL_CONFIG?: { clientId?: string, itClientId?: string, redirectUri?: string, authority?: string }, document?: Document, location?: Location }} [env]
 */
export function resolvePortalClientId(env) {
    const e = env || (typeof window !== 'undefined' ? window : {});
    const cfg = e.MS365_MSAL_CONFIG || {};
    let id = String(cfg.clientId || '').trim();
    if (!id && e.document && typeof e.document.querySelector === 'function') {
        const meta = e.document.querySelector('meta[name="ms365-graph-client-id"]');
        const fromMeta = meta && meta.getAttribute('content') ? meta.getAttribute('content').trim() : '';
        if (fromMeta) id = fromMeta;
    }
    return id;
}

/**
 * @param {{ MS365_MSAL_CONFIG?: { itClientId?: string }, document?: Document }} [env]
 */
export function resolveItClientIdForConsent(env) {
    const e = env || (typeof window !== 'undefined' ? window : {});
    const cfg = e.MS365_MSAL_CONFIG || {};
    let id = String(cfg.itClientId || '').trim();
    if (!id && e.document && typeof e.document.querySelector === 'function') {
        const meta = e.document.querySelector('meta[name="ms365-graph-it-client-id"]');
        const fromMeta = meta && meta.getAttribute('content') ? meta.getAttribute('content').trim() : '';
        if (fromMeta) id = fromMeta;
    }
    return id;
}

/**
 * Stabile Redirect-URI (wie MSAL): ms365-schooltool.html ohne Query.
 * @param {{ MS365_MSAL_CONFIG?: { redirectUri?: string }, location?: Location }} [env]
 */
export function resolveOrgConsentRedirectUri(env) {
    const e = env || (typeof window !== 'undefined' ? window : {});
    const cfg = e.MS365_MSAL_CONFIG || {};
    let uri = String(cfg.redirectUri || '').trim();
    if (uri) {
        try {
            const u = new URL(uri, e.location && e.location.href ? e.location.href : undefined);
            u.search = '';
            u.hash = '';
            return u.toString();
        } catch {
            return uri.split('?')[0].split('#')[0];
        }
    }
    if (e.location && e.location.origin) {
        return String(e.location.origin).replace(/\/$/, '') + '/ms365-schooltool.html';
    }
    return '';
}

/**
 * Admin-Consent-Scopes: nur Graph `/.default`.
 * Entra verbietet AADSTS70011: `.default` darf nicht mit resource-spezifischen
 * Scopes (License.Access, Election.Access, Kursteams.Create, …) gemischt werden.
 * Mit `/.default` stimmt der Admin allen in der App-Registrierung hinterlegten
 * Berechtigungen zu (wie v1 Admin-Consent) – inkl. konfigurierter Custom-APIs.
 *
 * @param {'portal'|'it'} _app
 * @param {unknown} [_env]
 * @returns {string[]}
 */
export function orgConsentScopesForApp(_app, _env) {
    return ['https://graph.microsoft.com/.default'];
}

/**
 * @param {'portal'|'it'} app
 */
export function encodeOrgConsentState(app) {
    const which = app === 'it' ? 'it' : 'portal';
    return ORG_CONSENT_STATE_PREFIX + which;
}

/**
 * @param {string} state
 * @returns {'portal'|'it'|null}
 */
export function parseOrgConsentState(state) {
    const raw = String(state || '').trim();
    if (!raw.startsWith(ORG_CONSENT_STATE_PREFIX)) return null;
    const which = raw.slice(ORG_CONSENT_STATE_PREFIX.length).toLowerCase();
    if (which === 'it') return 'it';
    if (which === 'portal') return 'portal';
    return null;
}

/**
 * Entra-Link zu Unternehmensanwendungen / Berechtigungen im Schul-Tenant.
 * ManagedAppMenuBlade braucht objectId (Service Principal) – ohne objectId nur Übersicht.
 * @param {string} [appId]
 * @param {string} [objectId] Objekt-ID der Unternehmensanwendung im Schul-Tenant
 */
export function buildEnterpriseAppPermissionsUrl(appId, objectId) {
    const oid = String(objectId || '').trim();
    const aid = String(appId || '').trim();
    if (oid) {
        let url =
            'https://entra.microsoft.com/#view/Microsoft_AAD_IAM/ManagedAppMenuBlade/~/Permissions/objectId/' +
            encodeURIComponent(oid);
        if (aid) url += '/appId/' + encodeURIComponent(aid);
        return url;
    }
    return ENTRA_ENTERPRISE_APPS_URL;
}

/**
 * Absolute Rückkehr-URL zur Blaupause (stabil auch nach Redirect von ms365-schooltool.html).
 * @param {string} [href]
 * @param {{ MS365_MSAL_CONFIG?: { redirectUri?: string }, location?: Location }} [env]
 */
export function resolveOrgConsentReturnHref(href, env) {
    const raw = String(href || PLAYBOOK_CONSENT_HREF).trim() || PLAYBOOK_CONSENT_HREF;
    if (/^https?:\/\//i.test(raw)) return raw;
    const e = env || (typeof window !== 'undefined' ? window : {});
    try {
        const redirect = resolveOrgConsentRedirectUri(e);
        const base = new URL(redirect || (e.location && e.location.href) || 'https://localhost/');
        const rootPath = String(base.pathname || '/').replace(/\/[^/]*$/, '') || '';
        const rel = raw.replace(/^\//, '');
        return base.origin + rootPath + '/' + rel;
    } catch {
        return raw;
    }
}

/**
 * Roh-Query der letzten Admin-Consent-Rückkehr speichern (auch bei Flash ohne UI).
 * @param {string} search
 * @param {Storage|null|undefined} [storage]
 */
export function rememberOrgConsentFlash(search, storage) {
    const store = storeOf(storage);
    if (!store) return;
    const raw = String(search || '').trim();
    if (!raw) return;
    if (!/admin_consent=/i.test(raw) && !/ms365_org_consent:/i.test(raw) && !/[?&]error=/i.test(raw)) {
        return;
    }
    try {
        store.setItem(ORG_CONSENT_LAST_FLASH_KEY, raw.startsWith('?') ? raw : '?' + raw.replace(/^\?/, ''));
    } catch {
        /* ignore */
    }
}

/**
 * @param {Storage|null|undefined} [storage]
 */
export function getOrgConsentLastFlash(storage) {
    const store = storeOf(storage);
    if (!store) return '';
    try {
        return String(store.getItem(ORG_CONSENT_LAST_FLASH_KEY) || '').trim();
    } catch {
        return '';
    }
}

/**
 * Hinweis wenn Microsoft nur kurz „flasht“ (typisch: Consent schon da oder Rückkehr verloren).
 */
export function orgConsentFlashHint() {
    return (
        'Kurzer Flash ohne Rechte-Liste heißt oft: Die Unternehmensanwendung existiert schon und Entra ' +
        'leitet sofort zurück. Dann in Entra unter Unternehmensanwendung → Sicherheit → Berechtigungen ' +
        '„Administratorzustimmung für die Organisation erteilen“ prüfen (Portal + IT). ' +
        'Wenn die Rückkehr-URL admin_consent=True enthält, Status prüfen oder hier als erledigt markieren.'
    );
}

/**
 * @param {'portal'|'it'} app
 * @param {{ MS365_MSAL_CONFIG?: { clientId?: string, itClientId?: string }, document?: Document }} [env]
 */
export function resolveOrgConsentAppMeta(app, env) {
    const which = app === 'it' ? 'it' : 'portal';
    const clientId =
        which === 'it' ? resolveItClientIdForConsent(env) : resolvePortalClientId(env);
    const displayName = which === 'it' ? ORG_CONSENT_IT_APP_NAME : ORG_CONSENT_PORTAL_APP_NAME;
    const enterpriseAppsUrl = ENTRA_ENTERPRISE_APPS_URL;
    return {
        app: which,
        clientId,
        displayName,
        enterpriseAppsUrl,
        /** @deprecated Alias – immer Übersicht, nie ManagedApp ohne objectId */
        permissionsUrl: enterpriseAppsUrl
    };
}

/**
 * Kurzer Hinweis vor dem Microsoft-Dialog.
 * @param {'portal'|'it'} [app]
 */
export function orgConsentStartUserHint(app) {
    const which = app === 'it' ? 'IT-App' : 'Portal- und IT-App';
    return (
        'Als Global Admin (oder Application Admin) anmelden. Ideal: lange Rechte-Liste ' +
        '(„Für Ihre Organisation überprüfen“) und /adminconsent in der Adresszeile. ' +
        'Nur kurzer Flash? Oft ist die App schon im Tenant – dann Entra → Unternehmensanwendung → ' +
        'Sicherheit → Berechtigungen → Administratorzustimmung prüfen (' +
        which +
        ').'
    );
}

/**
 * @param {Storage|null|undefined} [storage]
 */
export function getOrgConsentLastReturn(storage) {
    const store = storeOf(storage);
    if (!store) return { tenant: '', app: null };
    try {
        const tenant = String(store.getItem(ORG_CONSENT_LAST_TENANT_KEY) || '').trim();
        const raw = String(store.getItem(ORG_CONSENT_LAST_APP_KEY) || '').trim().toLowerCase();
        const app = raw === 'it' || raw === 'portal' ? raw : null;
        return { tenant, app };
    } catch {
        return { tenant: '', app: null };
    }
}

/**
 * @param {{ tenant?: string, app?: 'portal'|'it'|null }} info
 * @param {Storage|null|undefined} [storage]
 */
function writeOrgConsentLastReturn(info, storage) {
    const store = storeOf(storage);
    if (!store) return;
    try {
        const tenant = String((info && info.tenant) || '').trim();
        const app = info && (info.app === 'it' || info.app === 'portal') ? info.app : '';
        if (tenant) store.setItem(ORG_CONSENT_LAST_TENANT_KEY, tenant);
        else store.removeItem(ORG_CONSENT_LAST_TENANT_KEY);
        if (app) store.setItem(ORG_CONSENT_LAST_APP_KEY, app);
        else store.removeItem(ORG_CONSENT_LAST_APP_KEY);
    } catch {
        /* ignore */
    }
}

/**
 * @param {{ app: 'portal'|'it', env?: object }} opts
 */
export function buildOrgAdminConsentUrl(opts) {
    const app = opts && opts.app === 'it' ? 'it' : 'portal';
    const env = (opts && opts.env) || (typeof window !== 'undefined' ? window : {});
    const clientId =
        app === 'it' ? resolveItClientIdForConsent(env) : resolvePortalClientId(env);
    if (!clientId) {
        throw new Error(
            app === 'it'
                ? 'IT-App-Client-ID fehlt (itClientId / meta ms365-graph-it-client-id).'
                : 'Portal-Client-ID fehlt (clientId / meta ms365-graph-client-id).'
        );
    }
    const redirectUri = resolveOrgConsentRedirectUri(env);
    if (!redirectUri) throw new Error('Redirect-URI für Admin-Consent fehlt.');
    const authority =
        String((env.MS365_MSAL_CONFIG && env.MS365_MSAL_CONFIG.authority) || '').trim() ||
        'https://login.microsoftonline.com/organizations';
    let tenantBase = authority.replace(/\/$/, '').replace(/\/v2\.0$/i, '');
    // Bekannter Schul-Tenant: gezielter Admin-Consent (weniger Account-Picker-Chaos).
    const tenantHint = String((opts && opts.tenant) || getOrgConsentLastReturn().tenant || '').trim();
    if (tenantHint && /organizations$/i.test(tenantBase)) {
        tenantBase = tenantBase.replace(/\/organizations$/i, '/' + encodeURIComponent(tenantHint));
    }
    const scopes = orgConsentScopesForApp(app, env);
    const url = new URL(tenantBase + '/v2.0/adminconsent');
    url.searchParams.set('client_id', clientId);
    url.searchParams.set('redirect_uri', redirectUri);
    url.searchParams.set('scope', scopes.join(' '));
    url.searchParams.set('state', encodeOrgConsentState(app));
    return url.toString();
}

/**
 * @param {Storage|null|undefined} [storage]
 */
export function getOrgAdminConsentStatus(storage) {
    const portal = readFlag(ORG_CONSENT_PORTAL_KEY, storage);
    const it = readFlag(ORG_CONSENT_IT_KEY, storage);
    const complete = readFlag(ORG_CONSENT_STORAGE_KEY, storage) || (portal && it);
    return { portal, it, complete: !!(complete && portal && it) };
}

/**
 * @param {Storage|null|undefined} [storage]
 */
export function isOrgAdminConsentComplete(storage) {
    return getOrgAdminConsentStatus(storage).complete;
}

/**
 * @param {'portal'|'it'} app
 * @param {Storage|null|undefined} [storage]
 */
export function markOrgAdminConsentApp(app, storage) {
    if (app === 'it') writeFlag(ORG_CONSENT_IT_KEY, true, storage);
    else writeFlag(ORG_CONSENT_PORTAL_KEY, true, storage);
    const status = getOrgAdminConsentStatus(storage);
    writeFlag(ORG_CONSENT_STORAGE_KEY, status.portal && status.it, storage);
    return getOrgAdminConsentStatus(storage);
}

/**
 * Beide Apps als freigegeben markieren (z. B. wenn Lehrkräfte schon ohne Admin-Dialog
 * arbeiten, die Rückkehr-Flags aber fehlen – Entra-Seite ist dann schon erledigt).
 * @param {Storage|null|undefined} [storage]
 */
export function markOrgAdminConsentComplete(storage) {
    writeFlag(ORG_CONSENT_PORTAL_KEY, true, storage);
    writeFlag(ORG_CONSENT_IT_KEY, true, storage);
    writeFlag(ORG_CONSENT_STORAGE_KEY, true, storage);
    return getOrgAdminConsentStatus(storage);
}

/**
 * Scope-String eines oauth2PermissionGrant → reicht das für Portal bzw. IT?
 * @param {string} scopeString
 * @param {'portal'|'it'} which
 */
export function scopesSuggestOrgConsent(scopeString, which) {
    const s = String(scopeString || '').toLowerCase();
    if (!s.trim()) return false;
    if (which === 'it') {
        return (
            /group\.readwrite\.all/.test(s) ||
            /directory\.readwrite\.all/.test(s) ||
            /user\.readwrite\.all/.test(s) ||
            /sites\.manage\.all/.test(s) ||
            /sites\.readwrite\.all/.test(s)
        );
    }
    return (
        /sites\.readwrite\.all/.test(s) ||
        /group\.read\.all/.test(s) ||
        /calendars\.readwrite/.test(s) ||
        /groupmember\.read\.all/.test(s)
    );
}

/**
 * @param {unknown} grants
 * @param {'portal'|'it'} which
 */
export function oauth2GrantsSuggestOrgConsent(grants, which) {
    const list = Array.isArray(grants) ? grants : [];
    for (let i = 0; i < list.length; i++) {
        const row = list[i];
        if (scopesSuggestOrgConsent(row && row.scope, which)) return true;
    }
    return false;
}

/**
 * Live-Check in Entra: Service Principals + oauth2PermissionGrants.
 * Bei Erfolg optional lokale Flags setzen.
 *
 * @param {{
 *   getGraphToken?: (scopes: string[]) => Promise<string>,
 *   graphJson?: (method: string, path: string, token: string, body?: unknown, version?: string) => Promise<any>,
 *   env?: object,
 *   storage?: Storage,
 *   applyLocalFlags?: boolean
 * }} [opts]
 * @returns {Promise<{
 *   portal: boolean,
 *   it: boolean,
 *   complete: boolean,
 *   portalSp: boolean,
 *   itSp: boolean,
 *   message: string,
 *   status: ReturnType<typeof getOrgAdminConsentStatus>
 * }>}
 */
export async function probeOrgAdminConsentFromGraph(opts) {
    const options = opts && typeof opts === 'object' ? opts : {};
    const env = options.env || (typeof window !== 'undefined' ? window : {});
    const portalAppId = resolvePortalClientId(env);
    const itAppId = resolveItClientIdForConsent(env);
    const getGraphToken =
        typeof options.getGraphToken === 'function' ? options.getGraphToken : null;
    const graphJson = typeof options.graphJson === 'function' ? options.graphJson : null;
    const applyLocalFlags = options.applyLocalFlags !== false;

    if (!getGraphToken || !graphJson) {
        throw new Error('Graph-Probe braucht getGraphToken und graphJson.');
    }
    if (!portalAppId && !itAppId) {
        throw new Error('Keine Portal-/IT-Client-ID konfiguriert.');
    }

    const token = await getGraphToken([
        'https://graph.microsoft.com/User.Read',
        'https://graph.microsoft.com/Directory.Read.All'
    ]);

    async function loadSp(appId) {
        const id = String(appId || '').trim();
        if (!id) return null;
        const data = await graphJson(
            'GET',
            '/servicePrincipals?$filter=' +
                encodeURIComponent("appId eq '" + id.replace(/'/g, "''") + "'") +
                '&$select=id,appId,displayName&$top=1',
            token
        );
        const row = data && Array.isArray(data.value) ? data.value[0] : null;
        return row && row.id ? row : null;
    }

    async function loadGrants(spObjectId) {
        const id = String(spObjectId || '').trim();
        if (!id) return [];
        const data = await graphJson(
            'GET',
            '/oauth2PermissionGrants?$filter=' +
                encodeURIComponent("clientId eq '" + id.replace(/'/g, "''") + "'") +
                '&$top=40',
            token
        );
        return data && Array.isArray(data.value) ? data.value : [];
    }

    const portalSp = await loadSp(portalAppId);
    const itSp = await loadSp(itAppId);
    const portalGrants = portalSp ? await loadGrants(portalSp.id) : [];
    const itGrants = itSp ? await loadGrants(itSp.id) : [];
    const portal = !!(portalSp && oauth2GrantsSuggestOrgConsent(portalGrants, 'portal'));
    const it = !!(itSp && oauth2GrantsSuggestOrgConsent(itGrants, 'it'));

    if (applyLocalFlags) {
        if (portal) markOrgAdminConsentApp('portal', options.storage);
        if (it) markOrgAdminConsentApp('it', options.storage);
    }

    const status = getOrgAdminConsentStatus(options.storage);
    const complete = !!(portal && it);
    let message;
    if (complete) {
        message = 'Entra: Portal- und IT-App haben Organisations-Zustimmung.';
    } else if (portal && !it) {
        message = itSp
            ? 'Entra: Portal ok – IT-App ohne ausreichende Admin-Zustimmung.'
            : 'Entra: Portal ok – IT-Unternehmensanwendung fehlt noch.';
    } else if (it && !portal) {
        message = portalSp
            ? 'Entra: IT ok – Portal-App ohne ausreichende Admin-Zustimmung.'
            : 'Entra: IT ok – Portal-Unternehmensanwendung fehlt noch.';
    } else if (!portalSp && !itSp) {
        message = 'Entra: Weder Portal- noch IT-Unternehmensanwendung gefunden.';
    } else {
        message =
            'Entra: Apps gefunden, aber noch keine ausreichende Admin-Zustimmung (Berechtigungen).';
    }

    return {
        portal,
        it,
        complete,
        portalSp: !!portalSp,
        itSp: !!itSp,
        message,
        status
    };
}

/**
 * Relativer Pfad zur Blaupause-Consent-Stelle (aus Root oder /tools/).
 * @param {string} [pathname]
 */
export function resolvePlaybookConsentHref(pathname) {
    const path = String(pathname || (typeof location !== 'undefined' ? location.pathname : '') || '');
    if (/\/tools\//i.test(path)) return 'playbook-daten-import-verknuepfen.html#consent';
    return PLAYBOOK_CONSENT_HREF;
}

/**
 * @param {unknown} error
 */
export function isAdminConsentRequiredError(error) {
    if (!error) return false;
    const code = String(error.errorCode || error.code || '').toLowerCase();
    const msg = String(error.message || error.errorMessage || error || '').toLowerCase();
    if (code === 'consent_required') return true;
    if (msg.indexOf('consent_required') !== -1) return true;
    if (msg.indexOf('aadsts65001') !== -1) return true;
    if (msg.indexOf('administratorgenehmigung') !== -1) return true;
    if (msg.indexOf('admin consent') !== -1) return true;
    if (msg.indexOf('approval required') !== -1) return true;
    if (msg.indexOf('need admin') !== -1) return true;
    return false;
}

/**
 * Kurzer Hinweis inkl. Link-Ziel für Lehrer.
 * @param {string} [pathname]
 */
export function teacherAdminConsentHint(pathname) {
    const href = resolvePlaybookConsentHref(pathname);
    return {
        message:
            'Administratorgenehmigung erforderlich: Die Schul-IT muss die App einmal für die ganze Schule freigeben (nicht nur persönlich zustimmen).',
        href,
        actionLabel: 'Zur Freigabe (Blaupause)'
    };
}

/**
 * Navigiert zur Admin-Consent-URL im Haupt-Tab (kein iframe).
 * @param {string} url
 * @param {{ assignUrl?: (url: string) => void }} [opts]
 */
function assignConsentUrl(url, opts) {
    const options = opts && typeof opts === 'object' ? opts : {};
    if (typeof options.assignUrl === 'function') {
        options.assignUrl(url);
        return url;
    }
    if (typeof window !== 'undefined') {
        try {
            if (window.top && window.top.location && typeof window.top.location.assign === 'function') {
                window.top.location.assign(url);
            } else if (window.location && typeof window.location.assign === 'function') {
                window.location.assign(url);
            }
        } catch {
            if (window.location && typeof window.location.assign === 'function') {
                window.location.assign(url);
            }
        }
    }
    return url;
}

/**
 * Startet Portal-Consent und merkt sich Ketten-Flow + Rückkehrziel.
 * Öffnet immer im Haupt-Tab (top), damit der Microsoft-Login nicht in
 * eingebetteten Frames (IT-Workspace / iframe) blockiert wird.
 * @param {{ chainIt?: boolean, returnHref?: string, env?: object, session?: Storage, assignUrl?: (url: string) => void, app?: 'portal'|'it' }} [opts]
 */
export function startOrgAdminConsentFlow(opts) {
    const options = opts && typeof opts === 'object' ? opts : {};
    const session = sessionOf(options.session);
    const storage = storeOf(options.storage);
    const env = options.env || (typeof window !== 'undefined' ? window : {});
    const app = options.app === 'it' ? 'it' : 'portal';
    const retAbs = resolveOrgConsentReturnHref(
        options.returnHref || PLAYBOOK_CONSENT_HREF,
        env
    );
    if (session) {
        try {
            // IT-only: keine weitere Kette; Portal-Start verkettet standardmäßig zur IT-App.
            const chain =
                app === 'it' ? false : options.chainIt !== false;
            session.setItem(ORG_CONSENT_CHAIN_KEY, chain ? '1' : '0');
            if (retAbs) session.setItem(ORG_CONSENT_RETURN_KEY, retAbs);
        } catch {
            /* ignore */
        }
    }
    if (storage) {
        try {
            storage.setItem(
                ORG_CONSENT_PENDING_KEY,
                JSON.stringify({ app: app, at: Date.now(), returnHref: retAbs })
            );
        } catch {
            /* ignore */
        }
    }
    const url = buildOrgAdminConsentUrl({ app, env, tenant: options.tenant });
    return assignConsentUrl(url, options);
}

/**
 * @param {{ search?: string, href?: string, storage?: Storage, session?: Storage, env?: object, assignUrl?: (url: string) => void }} [opts]
 * @returns {{ handled: boolean, app: 'portal'|'it'|null, ok: boolean, nextUrl: string, status: ReturnType<typeof getOrgAdminConsentStatus>, error: string }}
 */
export function consumeOrgAdminConsentReturn(opts) {
    const options = opts && typeof opts === 'object' ? opts : {};
    const storage = options.storage;
    const session = sessionOf(options.session);
    const env = options.env || (typeof window !== 'undefined' ? window : {});
    let search = String(options.search || '');
    if (!search && typeof window !== 'undefined' && window.location) {
        search = String(window.location.search || '');
    }
    rememberOrgConsentFlash(search, storage);
    const params = new URLSearchParams(search.startsWith('?') ? search.slice(1) : search);
    const stateApp = parseOrgConsentState(params.get('state') || '');
    const adminConsent = String(params.get('admin_consent') || '').toLowerCase();
    const tenant = String(params.get('tenant') || '').trim();
    const error = String(params.get('error') || '').trim();
    const errorDescription = String(params.get('error_description') || '').trim();

    const looksLikeConsentReturn =
        !!stateApp || adminConsent === 'true' || adminConsent === 'false' || !!error;
    if (!looksLikeConsentReturn) {
        return {
            handled: false,
            app: null,
            ok: false,
            nextUrl: '',
            tenant: '',
            status: getOrgAdminConsentStatus(storage),
            error: ''
        };
    }

    const app = stateApp || 'portal';
    const ok = !error && adminConsent !== 'false';
    let status = getOrgAdminConsentStatus(storage);
    if (ok) status = markOrgAdminConsentApp(app, storage);
    if (ok || tenant) writeOrgConsentLastReturn({ tenant, app }, storage);
    try {
        const store = storeOf(storage);
        if (store) store.removeItem(ORG_CONSENT_PENDING_KEY);
    } catch {
        /* ignore */
    }

    let chain = true;
    let returnHref = resolveOrgConsentReturnHref(PLAYBOOK_CONSENT_HREF, env);
    if (session) {
        try {
            chain = String(session.getItem(ORG_CONSENT_CHAIN_KEY) || '1') !== '0';
            returnHref =
                String(session.getItem(ORG_CONSENT_RETURN_KEY) || '').trim() || returnHref;
        } catch {
            /* ignore */
        }
    }
    returnHref = resolveOrgConsentReturnHref(returnHref, env);

    let nextUrl = '';
    if (ok && app === 'portal' && chain && !status.it) {
        try {
            nextUrl = buildOrgAdminConsentUrl({ app: 'it', env });
        } catch (e) {
            nextUrl = returnHref;
            return {
                handled: true,
                app,
                ok: false,
                nextUrl,
                tenant,
                status,
                error: e && e.message ? String(e.message) : String(e || 'IT-Consent-URL fehlgeschlagen')
            };
        }
    } else {
        nextUrl = returnHref;
        if (session) {
            try {
                session.removeItem(ORG_CONSENT_CHAIN_KEY);
                session.removeItem(ORG_CONSENT_RETURN_KEY);
            } catch {
                /* ignore */
            }
        }
    }

    if (!ok) {
        nextUrl = returnHref;
        if (session) {
            try {
                session.removeItem(ORG_CONSENT_CHAIN_KEY);
                session.removeItem(ORG_CONSENT_RETURN_KEY);
            } catch {
                /* ignore */
            }
        }
    }

    const assign = typeof options.assignUrl === 'function' ? options.assignUrl : null;
    if (assign && nextUrl) assign(nextUrl);

    return {
        handled: true,
        app,
        ok,
        nextUrl,
        tenant,
        status: getOrgAdminConsentStatus(storage),
        error: ok ? '' : errorDescription || error || 'Zustimmung abgebrochen oder verweigert'
    };
}

/**
 * Boot auf Redirect-Seite: Admin-Consent-Return verarbeiten.
 * @param {{ search?: string, storage?: Storage, session?: Storage, env?: object, assignUrl?: (url: string) => void }} [opts]
 */
export function bootOrgAdminConsentReturn(opts) {
    return consumeOrgAdminConsentReturn(opts);
}

if (typeof window !== 'undefined') {
    window.ms365OrgAdminConsent = {
        buildOrgAdminConsentUrl,
        buildEnterpriseAppPermissionsUrl,
        resolveOrgConsentAppMeta,
        resolveOrgConsentReturnHref,
        orgConsentStartUserHint,
        orgConsentFlashHint,
        rememberOrgConsentFlash,
        getOrgConsentLastFlash,
        startOrgAdminConsentFlow,
        consumeOrgAdminConsentReturn,
        getOrgAdminConsentStatus,
        getOrgConsentLastReturn,
        isOrgAdminConsentComplete,
        markOrgAdminConsentApp,
        markOrgAdminConsentComplete,
        scopesSuggestOrgConsent,
        oauth2GrantsSuggestOrgConsent,
        probeOrgAdminConsentFromGraph,
        isAdminConsentRequiredError,
        teacherAdminConsentHint,
        resolvePlaybookConsentHref,
        PLAYBOOK_CONSENT_HREF,
        ENTRA_ENTERPRISE_APPS_URL,
        ORG_CONSENT_PORTAL_APP_NAME,
        ORG_CONSENT_IT_APP_NAME
    };
}

// Statischer Import: wird von Vite mitgebündelt und funktioniert ebenso, wenn
// diese Datei ungebündelt aus src/shared/ geladen wird (immer als type="module").
import { loadMsalBrowser } from './msal-loader.js';
import { pinAuthReturnToThisPage } from './auth-return-url.js';
import { isCurrentItStorageAdmin } from './stammdaten-it-admin-policy.js';
import {
    isAdminConsentRequiredError,
    teacherAdminConsentHint
} from './org-admin-consent.js';
import {
    clearPublicDemoSession,
    isPublicDemoActive,
    publicDemoChooserHref,
    publicDemoMsalAccount
} from './public-demo-session.js';

try {
    pinAuthReturnToThisPage();
} catch {
    /* Rückkehr-URL darf den Start nicht blockieren */
}

(function () {
    'use strict';

    const DEFAULT_SCOPES = ['https://graph.microsoft.com/User.Read'];

    /**
     * Erster Consent: nur Seiten-/Portal-Scopes (a4).
     * Nie das IT-Admin-Bundle aus graph-unified-groups.js – das würde Lehrkräfte
     * beim Anmelden mit User.ReadWrite.All / Group.ReadWrite.All konfrontieren.
     */
    function resolvePreferredLoginScopes() {
        try {
            const pageScopes = window.MS365_AUTH_LOGIN_SCOPES;
            if (Array.isArray(pageScopes) && pageScopes.length) {
                return pageScopes.slice();
            }
        } catch {
            /* ignore */
        }
        try {
            const mod = window.__ms365AuthLoginScopesMod;
            if (mod && typeof mod.resolveLoginScopesForPath === 'function') {
                return mod.resolveLoginScopesForPath(
                    (window.location && window.location.pathname) || ''
                );
            }
        } catch {
            /* ignore */
        }
        return DEFAULT_SCOPES.slice();
    }
    const POST_LOGIN_KEY = 'ms365-post-login-url';

    function rememberPostLoginReturnUrl(url) {
        const here = String((window.location && window.location.href) || '').trim();
        const target = String(url || here).trim();
        if (!target) return;
        if (!url || target === here) {
            pinAuthReturnToThisPage();
            return;
        }
        try {
            sessionStorage.setItem(POST_LOGIN_KEY, target);
        } catch {
            // ignore
        }
    }

    let msalMod = null;
    let pca = null;
    let initPromise = null;

    function $(sel, root) {
        return (root || document).querySelector(sel);
    }

    function resolveMsalConfig() {
        let cfg = window.MS365_MSAL_CONFIG;
        if (!cfg) cfg = {};
        let id = String(cfg.clientId || '').trim();
        if (!id) {
            const meta = document.querySelector('meta[name="ms365-graph-client-id"]');
            const fromMeta = meta && meta.getAttribute('content') ? meta.getAttribute('content').trim() : '';
            if (fromMeta) id = fromMeta;
        }
        if (!id) throw new Error('Keine clientId: ms365-config.js fehlt/leer oder blockiert.');
        return {
            clientId: id,
            authority: cfg.authority || 'https://login.microsoftonline.com/organizations',
            redirectUri: (cfg.redirectUri || window.location.href.split('#')[0]).trim()
        };
    }

    /**
     * IT-Scopes über die zweite App. `null` = Portal-App.
     * Fehlt die IT-Client-ID, wirft der Helfer – kein Rückfall auf diese PCA.
     * @param {string[]} scopes
     * @param {'interactive'|'popup'|'silent'|'fresh'} mode
     * @returns {Promise<string|null>}
     */
    async function tokenFromItAppIfNeeded(scopes, mode) {
        const list = Array.isArray(scopes) ? scopes.filter(Boolean) : [];
        if (!list.length) return null;
        const mod = await import('./it-app-auth.js');
        if (!mod.scopesRequireItApp(list)) return null;
        return mod.acquireItAppToken(list, { mode: mode || 'interactive' });
    }

    async function loadMsal() {
        if (msalMod) return msalMod;
        msalMod = await loadMsalBrowser();
        return msalMod;
    }

    function isInteractionRequired(e) {
        if (!e) return false;
        if (e.name === 'InteractionRequiredAuthError') return true;
        const code = String(e.errorCode || '').toLowerCase();
        if (
            code === 'interaction_required' ||
            code === 'consent_required' ||
            code === 'login_required' ||
            code === 'invalid_grant' ||
            code === 'no_account_in_silent_request' ||
            code === 'no_tokens_found' ||
            code === 'monitor_window_timeout' ||
            code === 'native_account_unavailable'
        ) {
            return true;
        }
        const msg = String((e && e.message) || '').toLowerCase();
        return (
            msg.indexOf('interaction_required') !== -1 ||
            msg.indexOf('consent_required') !== -1 ||
            msg.indexOf('login_required') !== -1 ||
            msg.indexOf('invalid_grant') !== -1 ||
            msg.indexOf('aadsts65001') !== -1 || // Consent fehlt
            msg.indexOf('aadsts50058') !== -1 || // Sitzung verloren
            msg.indexOf('aadsts70008') !== -1 || // Refresh-Token abgelaufen
            msg.indexOf('aadsts50173') !== -1 || // Refresh-Token widerrufen
            msg.indexOf('aadsts50076') !== -1 || // MFA nötig
            msg.indexOf('aadsts50079') !== -1 || // MFA registration nötig
            msg.indexOf('aadsts700084') !== -1 || // Cookie hash mismatch
            msg.indexOf('token contains an invalid signature') !== -1
        );
    }

    async function ensurePca() {
        if (publicDemoBlocked()) {
            throw new Error('Öffentliche Demo ohne Microsoft-Anmeldung.');
        }
        if (pca) return pca;
        if (initPromise) return initPromise;
        initPromise = (async () => {
            try {
                const m = await loadMsal();
                const PublicClientApplication =
                    m.PublicClientApplication || (m.default && m.default.PublicClientApplication);
                if (!PublicClientApplication) throw new Error('MSAL: PublicClientApplication nicht gefunden.');
                const cfg = resolveMsalConfig();
                const instance = new PublicClientApplication({
                    auth: {
                        clientId: cfg.clientId,
                        authority: cfg.authority,
                        redirectUri: cfg.redirectUri,
                        // Auf der Redirect-Seite entscheidet ms365-schooltool-redirect.js,
                        // sonst schickt MSAL auf eine ältere request.origin (anderes Werkzeug).
                        navigateToLoginRequestUrl: !/\/ms365-schooltool\.html$/i.test(
                            String((window.location && window.location.pathname) || '')
                        )
                    },
                    // localStorage statt sessionStorage: ermöglicht Single-Sign-On zwischen Browser-Tabs
                    // (Microsoft 365 Anmeldung wird übernommen, wenn der Benutzer bereits in einem
                    // anderen Tab/Modul angemeldet ist).
                    cache: { cacheLocation: 'localStorage', storeAuthStateInCookie: true }
                });
                await withTimeout(instance.initialize(), 8000);
                try {
                    const itMod = await import('./it-app-auth.js');
                    const itId = itMod.resolveItClientId();
                    if (itId && itMod.redirectStateMatchesClient(itId)) {
                        await withTimeout(itMod.ensureItPca(), 8000);
                    }
                } catch {
                    // IT-Redirect ist optional; Portal-Login bleibt nutzbar
                }
                try {
                    await withTimeout(instance.handleRedirectPromise(), 8000);
                } catch {
                    // Redirect-Handling darf Login nicht dauerhaft blockieren
                }

                const accounts = instance.getAllAccounts();
                if (accounts && accounts[0] && typeof instance.setActiveAccount === 'function') {
                    instance.setActiveAccount(accounts[0]);
                }
                pca = instance;
                return pca;
            } catch (e) {
                initPromise = null;
                throw e;
            }
        })();
        return initPromise;
    }

    /**
     * Versucht eine unsichtbare Single-Sign-On-Anmeldung über die bestehende
     * Microsoft-365-Browser-Sitzung (Hidden Iframe an login.microsoftonline.com).
     * Funktioniert, wenn der Benutzer in einem anderen Tab/Fenster bereits angemeldet ist
     * und Third-Party-Cookies für Microsoft erlaubt sind.
     * Wirft NICHT bei Fehlschlag (z. B. wenn kein Account vorhanden / Cookies blockiert).
     */
    function withTimeout(promise, ms) {
        return new Promise(function (resolve, reject) {
            var settled = false;
            var t = setTimeout(function () {
                if (settled) return;
                settled = true;
                reject(new Error('timeout'));
            }, ms);
            Promise.resolve(promise).then(
                function (v) {
                    if (settled) return;
                    settled = true;
                    clearTimeout(t);
                    resolve(v);
                },
                function (e) {
                    if (settled) return;
                    settled = true;
                    clearTimeout(t);
                    reject(e);
                }
            );
        });
    }

    async function trySsoSilent(scopes) {
        if (!pca) return null;
        try {
            const req = {
                scopes: Array.isArray(scopes) && scopes.length ? scopes : DEFAULT_SCOPES
            };
            // ssoSilent kann bei blockierten 3rd-Party-Cookies lange hängen –
            // dann wäre der Anmelden-Button ohne Handler „tot“.
            const result = await withTimeout(pca.ssoSilent(req), 4000);
            if (result && result.account && typeof pca.setActiveAccount === 'function') {
                pca.setActiveAccount(result.account);
            }
            return result;
        } catch {
            return null;
        }
    }

    function publicDemoBlocked() {
        try {
            return isPublicDemoActive();
        } catch {
            return false;
        }
    }

    function getAccount() {
        if (publicDemoBlocked()) return publicDemoMsalAccount();
        if (!pca) return null;
        const a = typeof pca.getActiveAccount === 'function' ? pca.getActiveAccount() : null;
        if (a) return a;
        const all = pca.getAllAccounts();
        return all && all[0] ? all[0] : null;
    }

    function accountLabel(a) {
        if (!a) return '';
        const u = a.username ? String(a.username) : '';
        const n = a.name ? String(a.name) : '';
        if (n && u && n !== u) return n + ' (' + u + ')';
        return n || u || '';
    }

    function accountDisplayName(a) {
        if (!a) return '';
        const n = a.name ? String(a.name).trim() : '';
        const u = a.username ? String(a.username).trim() : '';
        return n || u || '';
    }

    function closeAuthMenu() {
        const menu = document.getElementById('ms365AuthMenu');
        const trigger = document.getElementById('ms365AuthBadge');
        const drop = document.getElementById('ms365AuthDropdown');
        if (menu) menu.classList.remove('is-open');
        if (trigger) trigger.setAttribute('aria-expanded', 'false');
        if (drop) drop.hidden = true;
    }

    function closeBackupPanel() {
        const wrap = document.getElementById('ms365BackupHeader');
        const trigger = document.getElementById('ms365BackupHeaderBtn');
        const panel = document.getElementById('ms365BackupPanel');
        if (wrap) wrap.classList.remove('is-open');
        if (trigger) trigger.setAttribute('aria-expanded', 'false');
        if (panel) panel.hidden = true;
    }

    function toggleAuthMenu() {
        const menu = document.getElementById('ms365AuthMenu');
        const trigger = document.getElementById('ms365AuthBadge');
        const drop = document.getElementById('ms365AuthDropdown');
        if (!menu || !trigger || !drop || menu.hidden) return;
        const open = !menu.classList.contains('is-open');
        if (open) closeBackupPanel();
        menu.classList.toggle('is-open', open);
        trigger.setAttribute('aria-expanded', open ? 'true' : 'false');
        drop.hidden = !open;
        if (
            open &&
            window.ms365OperatorAccess &&
            typeof window.ms365OperatorAccess.refreshOperatorStatus === 'function'
        ) {
            window.ms365OperatorAccess.refreshOperatorStatus({ force: false }).then(function () {
                const adminLink = document.getElementById('ms365AuthAdminLink');
                if (!adminLink) return;
                const show =
                    typeof window.ms365OperatorAccess.shouldShowAdminMenuLink === 'function'
                        ? window.ms365OperatorAccess.shouldShowAdminMenuLink()
                        : window.ms365OperatorAccess.isCurrentUserOperator();
                adminLink.hidden = !show;
            });
        }
    }

    function toggleBackupPanel() {
        const wrap = document.getElementById('ms365BackupHeader');
        const trigger = document.getElementById('ms365BackupHeaderBtn');
        const panel = document.getElementById('ms365BackupPanel');
        if (!wrap || !trigger || !panel) return;
        const open = !wrap.classList.contains('is-open');
        if (open) closeAuthMenu();
        wrap.classList.toggle('is-open', open);
        trigger.setAttribute('aria-expanded', open ? 'true' : 'false');
        panel.hidden = !open;
        if (open) {
            applyLocalFirstBackupPanel(wrap);
            refreshBackupHeaderStatus();
            try {
                window.dispatchEvent(
                    new CustomEvent('ms365-backup-header-opened', {
                        detail: { source: 'ms365BackupHeaderBtn' }
                    })
                );
            } catch {
                /* ignore */
            }
        }
    }

    /** Eine Signatur: nur Teal. Alte Marken-IDs werden auf teal normalisiert. */
    const MENU_BRANDS = ['teal'];

    function normalizeMenuBrand(_brand) {
        return 'teal';
    }

    /** Früher Marken-Kachel; Teal-only → leer (nur Hell/Dunkel-Toggle). */
    function brandGridHtml() {
        return '';
    }

    function applyMenuBrandChoice(brand) {
        const next = normalizeMenuBrand(brand);
        if (window.ms365Theme && typeof window.ms365Theme.setBrand === 'function') {
            window.ms365Theme.setBrand(next);
            return;
        }
        document.documentElement.setAttribute('data-brand', next);
        try {
            localStorage.setItem('ms365-brand-v1', next);
        } catch (_) {
            /* ignore */
        }
        document.querySelectorAll('[data-ms365-brand]').forEach(function (el) {
            const on = el.getAttribute('data-ms365-brand') === next;
            el.setAttribute('aria-checked', on ? 'true' : 'false');
            el.classList.toggle('is-active', on);
        });
    }

    function bindAuthMenuDismiss() {
        if (bindAuthMenuDismiss.bound) return;
        bindAuthMenuDismiss.bound = true;
        document.addEventListener('click', function (e) {
            const menu = document.getElementById('ms365AuthMenu');
            if (menu && menu.classList.contains('is-open') && !menu.contains(e.target)) {
                closeAuthMenu();
            }
            const backup = document.getElementById('ms365BackupHeader');
            if (backup && backup.classList.contains('is-open') && !backup.contains(e.target)) {
                closeBackupPanel();
            }
        });
        document.addEventListener('keydown', function (e) {
            if (e.key === 'Escape') {
                closeAuthMenu();
                closeBackupPanel();
            }
        });
    }

    /**
     * Anmeldung. Lokal bevorzugt Popup (zuverlässiger mit Vite-Ports),
     * sonst Redirect. Fehler werden sichtbar gemeldet.
     */
    async function login(scopes, opts) {
        if (publicDemoBlocked()) {
            throw new Error('Öffentliche Demo ohne Microsoft-Anmeldung.');
        }
        const instance = await ensurePca();
        rememberPostLoginReturnUrl();
        // Ohne Argument: Seiten-/Portal-Scopes (MS365_AUTH_LOGIN_SCOPES / auth-login-scopes),
        // nicht stillschweigend nur User.Read und nicht das IT-Admin-Bundle.
        const scopeList =
            Array.isArray(scopes) && scopes.length ? scopes : resolvePreferredLoginScopes();
        const itToken = await tokenFromItAppIfNeeded(scopeList, 'interactive');
        if (itToken) return { accessToken: itToken };
        const req = {
            scopes: scopeList
        };
        if (opts && typeof opts.prompt === 'string' && opts.prompt) {
            req.prompt = opts.prompt;
        }
        const host = String((window.location && window.location.hostname) || '').toLowerCase();
        const isLocal =
            host === 'localhost' || host === '127.0.0.1' || host === '::1' || host.endsWith('.localhost');
        const forcePopup = !!(opts && opts.popup) || isLocal;
        if (forcePopup && typeof instance.loginPopup === 'function') {
            try {
                const result = await instance.loginPopup(req);
                if (result && result.account && typeof instance.setActiveAccount === 'function') {
                    instance.setActiveAccount(result.account);
                }
                setWidgetState();
                return result;
            } catch (e) {
                if (isPopupWindowError(e) && !isUserCancelledAuth(e)) {
                    req.redirectStartPage = window.location.href;
                    await instance.loginRedirect(req);
                    throw new Error('Weiterleitung zur Anmeldung …');
                }
                throw e;
            }
        }
        req.redirectStartPage = window.location.href;
        await instance.loginRedirect(req);
        // redirect -> no further code
    }

    async function switchAccount(scopes) {
        return login(scopes, { prompt: 'select_account' });
    }

    async function logout() {
        if (publicDemoBlocked()) {
            clearPublicDemoSession();
            window.location.href = publicDemoChooserHref();
            return;
        }
        const instance = await ensurePca();
        const a = getAccount();
        try {
            sessionStorage.setItem(POST_LOGIN_KEY, window.location.href);
        } catch {
            // ignore
        }
        try {
            if (window.ms365LicenseGateCore && typeof window.ms365LicenseGateCore.clearCache === 'function') {
                window.ms365LicenseGateCore.clearCache();
            } else {
                sessionStorage.removeItem('ms365-license-me-v1');
            }
        } catch {
            // ignore
        }
        await instance.logoutRedirect({ account: a || undefined, postLogoutRedirectUri: window.location.href.split('#')[0] });
    }

    function looksLikeBrokenCache(e) {
        if (!e) return false;
        const msg = String((e && e.message) || '').toLowerCase();
        return (
            msg.indexOf('token contains an invalid signature') !== -1 ||
            msg.indexOf('invalid_grant') !== -1 ||
            msg.indexOf('aadsts70008') !== -1 ||
            msg.indexOf('aadsts50173') !== -1 ||
            msg.indexOf('aadsts700084') !== -1
        );
    }

    function isUserCancelledAuth(e) {
        if (!e) return false;
        const msg = String((e && e.message) || e || '');
        const code = String((e && (e.errorCode || e.code)) || '');
        return (
            /abgebrochen|cancelled|canceled|user_cancelled/i.test(msg) ||
            /user_cancelled/i.test(code)
        );
    }

    function isPopupWindowError(e) {
        if (!e) return false;
        const code = String((e.errorCode || e.code) || '');
        const msg = String((e && e.message) || e || '');
        return (
            code === 'popup_window_error' ||
            /popup_window_error/i.test(msg) ||
            /error opening popup/i.test(msg)
        );
    }

    async function clearMsalCache(instance) {
        try {
            const accounts = instance && typeof instance.getAllAccounts === 'function' ? instance.getAllAccounts() : [];
            if (typeof instance.clearCache === 'function') {
                try {
                    await instance.clearCache();
                } catch {
                    // ignore – wir versuchen es danach noch manuell
                }
            }
            (accounts || []).forEach((acc) => {
                if (acc && typeof instance.logoutSilent === 'function') {
                    instance.logoutSilent({ account: acc }).catch(() => {});
                }
            });
        } catch {
            // ignore
        }
        try {
            const removeIf = (store, predicate) => {
                const keys = [];
                for (let i = 0; i < store.length; i++) {
                    const k = store.key(i);
                    if (k && predicate(k)) keys.push(k);
                }
                keys.forEach((k) => {
                    try {
                        store.removeItem(k);
                    } catch {
                        // ignore
                    }
                });
            };
            const isMsalKey = (k) =>
                k.indexOf('msal.') === 0 ||
                k.indexOf('msal-') === 0 ||
                k.indexOf('login.microsoftonline.com') !== -1 ||
                k.indexOf('login.windows.net') !== -1 ||
                /[-.]?msal[-.]/i.test(k);
            removeIf(localStorage, isMsalKey);
            removeIf(sessionStorage, isMsalKey);
        } catch {
            // ignore
        }
    }

    async function acquireToken(scopes) {
        if (publicDemoBlocked()) {
            throw new Error('Öffentliche Demo ohne Microsoft-Verbindung.');
        }
        const scopeList = Array.isArray(scopes) && scopes.length ? scopes : DEFAULT_SCOPES;
        const itToken = await tokenFromItAppIfNeeded(scopeList, 'interactive');
        if (itToken) return itToken;
        const instance = await ensurePca();
        let accounts = instance.getAllAccounts();
        if (!accounts.length) {
            await login(scopeList);
            throw new Error('Weiterleitung zur Anmeldung …');
        }
        const a = getAccount() || accounts[0];
        const req = { scopes: scopeList, account: a };
        try {
            return (await instance.acquireTokenSilent(req)).accessToken;
        } catch (e) {
            // Bei kaputtem/abgelaufenem MSAL-Cache („Token contains an invalid signature",
            // invalid_grant, AADSTS70008/50173/700084 etc.) den lokalen Cache leeren,
            // damit der frische Login-Redirect tatsächlich frische Tokens holt.
            if (looksLikeBrokenCache(e)) {
                try {
                    await clearMsalCache(instance);
                } catch {
                    // ignore
                }
            }
            if (isInteractionRequired(e) || looksLikeBrokenCache(e)) {
                rememberPostLoginReturnUrl();
                const redirectReq = { ...req, redirectStartPage: window.location.href };
                // Beim "Cache broken" zusätzlich Consent erzwingen, damit der Tenant
                // den User korrekt neu authentifiziert.
                if (looksLikeBrokenCache(e)) {
                    redirectReq.prompt = 'select_account';
                }
                await instance.acquireTokenRedirect(redirectReq);
                throw new Error('Weiterleitung zur Anmeldung …');
            }
            throw e;
        }
    }

    /**
     * Nur Silent – kein Redirect/Popup. Für Hintergrundprüfungen (z. B. Admin-Menü).
     * @param {string[]} [scopes]
     * @returns {Promise<string>}
     */
    async function acquireTokenSilentOnly(scopes) {
        if (publicDemoBlocked()) {
            throw new Error('Öffentliche Demo ohne Microsoft-Verbindung.');
        }
        const scopeList = Array.isArray(scopes) && scopes.length ? scopes : DEFAULT_SCOPES;
        const itToken = await tokenFromItAppIfNeeded(scopeList, 'silent');
        if (itToken) return itToken;
        const instance = await ensurePca();
        const accounts = instance.getAllAccounts();
        if (!accounts.length) {
            throw new Error('Nicht angemeldet.');
        }
        const a = getAccount() || accounts[0];
        const req = {
            scopes: scopeList,
            account: a
        };
        return (await instance.acquireTokenSilent(req)).accessToken;
    }

    /**
     * Neues Access-Token ohne Abmelden. Nötig, damit eine frische Gruppenmitgliedschaft
     * (z. B. Klasse 5A) beim nächsten Laden der App gilt.
     * @param {string[]} [scopes]
     */
    async function acquireTokenFresh(scopes) {
        if (publicDemoBlocked()) {
            throw new Error('Öffentliche Demo ohne Microsoft-Verbindung.');
        }
        const scopeList = Array.isArray(scopes) && scopes.length ? scopes : DEFAULT_SCOPES;
        const itToken = await tokenFromItAppIfNeeded(scopeList, 'fresh');
        if (itToken) return itToken;
        const instance = await ensurePca();
        const accounts = instance.getAllAccounts();
        if (!accounts.length) throw new Error('Nicht angemeldet.');
        const a = getAccount() || accounts[0];
        const req = {
            scopes: scopeList,
            account: a,
            forceRefresh: true
        };
        return (await instance.acquireTokenSilent(req)).accessToken;
    }

    /** Popup-Anmeldung (ohne Seiten-Redirect) – für Einrichtung und Werkzeuge mit lokalen Formularen. */
    async function acquireTokenPopup(scopes) {
        if (publicDemoBlocked()) {
            throw new Error('Öffentliche Demo ohne Microsoft-Verbindung.');
        }
        const scopeList = Array.isArray(scopes) && scopes.length ? scopes : DEFAULT_SCOPES;
        const itToken = await tokenFromItAppIfNeeded(scopeList, 'popup');
        if (itToken) return itToken;
        const instance = await ensurePca();
        let accounts = instance.getAllAccounts();
        if (!accounts.length) {
            try {
                await instance.loginPopup({ scopes: scopeList, prompt: 'select_account' });
            } catch (e) {
                if (isPopupWindowError(e) && !isUserCancelledAuth(e)) {
                    return acquireToken(scopeList);
                }
                throw e;
            }
            accounts = instance.getAllAccounts();
        }
        if (!accounts.length) {
            throw new Error('Anmeldung abgebrochen.');
        }
        const a = getAccount() || accounts[0];
        if (a && typeof instance.setActiveAccount === 'function') {
            instance.setActiveAccount(a);
        }
        const req = { scopes: scopeList, account: a };
        try {
            const result = await instance.acquireTokenSilent(req);
            setWidgetState({ silent: true });
            return result.accessToken;
        } catch (e) {
            if (looksLikeBrokenCache(e)) {
                try {
                    await clearMsalCache(instance);
                } catch {
                    // ignore
                }
            }
            if (isInteractionRequired(e) || looksLikeBrokenCache(e)) {
                try {
                    const result = await instance.acquireTokenPopup(req);
                    setWidgetState({ silent: true });
                    return result.accessToken;
                } catch (pe) {
                    if (isPopupWindowError(pe) && !isUserCancelledAuth(pe)) {
                        return acquireToken(scopeList);
                    }
                    throw pe;
                }
            }
            throw e;
        }
    }

    /**
     * ID-Token still (für License-API). Fallback: Access Token.
     * @param {string[]} [scopes]
     */
    async function acquireIdToken(scopes) {
        if (publicDemoBlocked()) {
            throw new Error('Öffentliche Demo ohne Microsoft-Verbindung.');
        }
        const instance = await ensurePca();
        let accounts = instance.getAllAccounts();
        if (!accounts.length) {
            await login(scopes);
            throw new Error('Weiterleitung zur Anmeldung …');
        }
        const a = getAccount() || accounts[0];
        const req = {
            scopes: Array.isArray(scopes) && scopes.length ? scopes : DEFAULT_SCOPES,
            account: a
        };
        try {
            const result = await instance.acquireTokenSilent(req);
            return result.idToken || result.accessToken;
        } catch (e) {
            if (looksLikeBrokenCache(e)) {
                try {
                    await clearMsalCache(instance);
                } catch {
                    // ignore
                }
            }
            if (isInteractionRequired(e) || looksLikeBrokenCache(e)) {
                rememberPostLoginReturnUrl();
                const redirectReq = { ...req, redirectStartPage: window.location.href };
                if (looksLikeBrokenCache(e)) {
                    redirectReq.prompt = 'select_account';
                }
                await instance.acquireTokenRedirect(redirectReq);
                throw new Error('Weiterleitung zur Anmeldung …');
            }
            throw e;
        }
    }

    /**
     * ID-Token für eigene Backends (z. B. License-API). Fallback: Access Token.
     * @param {string[]} [scopes]
     */
    async function acquireIdTokenPopup(scopes) {
        if (publicDemoBlocked()) {
            throw new Error('Öffentliche Demo ohne Microsoft-Verbindung.');
        }
        const instance = await ensurePca();
        const scopeList = Array.isArray(scopes) && scopes.length ? scopes : DEFAULT_SCOPES;
        let accounts = instance.getAllAccounts();
        if (!accounts.length) {
            await instance.loginPopup({ scopes: scopeList, prompt: 'select_account' });
            accounts = instance.getAllAccounts();
        }
        if (!accounts.length) {
            throw new Error('Anmeldung abgebrochen.');
        }
        const a = getAccount() || accounts[0];
        if (a && typeof instance.setActiveAccount === 'function') {
            instance.setActiveAccount(a);
        }
        const req = { scopes: scopeList, account: a };
        try {
            const result = await instance.acquireTokenSilent(req);
            setWidgetState({ silent: true });
            return result.idToken || result.accessToken;
        } catch (e) {
            if (looksLikeBrokenCache(e)) {
                try {
                    await clearMsalCache(instance);
                } catch {
                    // ignore
                }
            }
            if (isInteractionRequired(e) || looksLikeBrokenCache(e)) {
                const result = await instance.acquireTokenPopup(req);
                setWidgetState({ silent: true });
                return result.idToken || result.accessToken;
            }
            throw e;
        }
    }

    function createAuthWidget() {
        const wrap = document.createElement('div');
        wrap.id = 'ms365AuthWidget';
        wrap.className = 'ms365-auth-widget';

        const actions = document.createElement('div');
        actions.id = 'ms365AuthActions';
        actions.className = 'ms365-auth-actions';

        const btn = document.createElement('button');
        btn.id = 'ms365AuthBtn';
        btn.type = 'button';
        btn.className = 'btn';
        btn.innerHTML = '<i class="bi bi-box-arrow-in-right"></i>Anmelden';

        const menu = document.createElement('div');
        menu.id = 'ms365AuthMenu';
        menu.className = 'ms365-auth-menu';
        menu.hidden = true;

        const trigger = document.createElement('button');
        trigger.id = 'ms365AuthBadge';
        trigger.type = 'button';
        trigger.className = 'ms365-auth-menu__trigger';
        trigger.setAttribute('aria-haspopup', 'menu');
        trigger.setAttribute('aria-expanded', 'false');
        trigger.setAttribute('aria-controls', 'ms365AuthDropdown');
        trigger.setAttribute('aria-label', 'Konto');
        /* Geschlossen: Chevron nach oben (Panel öffnet darüber). Offen: rotiert nach unten. */
        trigger.innerHTML =
            '<span class="ms365-auth-menu__avatar" data-ms365-auth-avatar="1">' +
            '<img alt="" hidden>' +
            '<span class="ms365-auth-menu__avatar-fallback" aria-hidden="true"></span></span>' +
            '<span id="ms365AuthBadgeText">–</span>' +
            '<i class="bi bi-chevron-up ms365-auth-menu__chevron" aria-hidden="true"></i>';

        const drop = document.createElement('div');
        drop.id = 'ms365AuthDropdown';
        drop.className = 'ms365-auth-menu__panel';
        drop.setAttribute('role', 'menu');
        drop.hidden = true;
        drop.setAttribute('data-ms365-auth-menu-v', '14');
        drop.innerHTML =
            '<div class="ms365-auth-menu__meta">' +
            '<span class="ms365-auth-menu__avatar ms365-auth-menu__avatar--lg" data-ms365-auth-avatar="1">' +
            '<img alt="" hidden>' +
            '<span class="ms365-auth-menu__avatar-fallback" aria-hidden="true"></span></span>' +
            '<div class="ms365-auth-menu__meta-copy">' +
            '<div class="ms365-auth-menu__meta-name" id="ms365AuthMenuName"></div>' +
            '<div class="ms365-auth-menu__meta-mail" id="ms365AuthMenuMail"></div>' +
            '<div class="ms365-auth-menu__meta-account">Microsoft 365</div>' +
            '</div></div>' +
            '<div class="ms365-auth-menu__body">' +
            '<div class="ms365-auth-menu__section ms365-auth-menu__section--ctx" aria-label="Kontext">' +
            '<div class="ms365-auth-menu__section-label">Kontext</div>' +
            '<div class="ms365-auth-menu__ctx">' +
            '<div class="ms365-auth-menu__ctx-row ms365-auth-menu__ctx-row--year">' +
            '<span class="ms365-auth-menu__ctx-k">Schuljahr</span>' +
            '<div class="ms365-auth-menu__year-wrap">' +
            '<select class="ms365-auth-menu__year-select" id="schoolYearSelect" aria-label="Aktives Schuljahr"></select>' +
            '</div></div>' +
            '<div class="ms365-auth-menu__ctx-row"><span class="ms365-auth-menu__ctx-k">Domain</span>' +
            '<span class="ms365-auth-menu__ctx-v" id="ms365AuthCtxDomain">–</span></div>' +
            '<div class="ms365-auth-menu__ctx-row" id="ms365AuthPersonaSection" hidden>' +
            '<span class="ms365-auth-menu__ctx-k">App-Rolle</span>' +
            '<span class="ms365-auth-menu__persona-value" id="ms365AuthPersonaValue">–</span>' +
            '<p class="ms365-auth-menu__dash-hint" id="ms365AuthPersonaHint" hidden></p>' +
            '</div>' +
            '<div class="ms365-auth-menu__ctx-row" id="ms365AuthItAccessSection" hidden>' +
            '<span class="ms365-auth-menu__ctx-k">IT-Zugriff</span>' +
            '<span class="ms365-auth-menu__ctx-v" id="ms365AuthItAccessValue">–</span>' +
            '</div>' +
            '<div class="ms365-auth-menu__ctx-row" id="ms365AuthPreviewStateSection" hidden>' +
            '<span class="ms365-auth-menu__ctx-k">Vorschau</span>' +
            '<span class="ms365-auth-menu__ctx-v">Schüler/in</span>' +
            '<button type="button" class="ms365-auth-menu__preview-exit" id="ms365AuthPreviewExitBtn">Beenden</button>' +
            '</div>' +
            '</div></div>' +
            '<div class="ms365-auth-menu__section" id="ms365AuthDashViewSection" role="group" aria-label="Bereich" hidden>' +
            '<div class="ms365-auth-menu__section-label" id="ms365AuthDashViewLabel">Bereich</div>' +
            '<div class="ms365-auth-menu__dash-seg" role="group" aria-labelledby="ms365AuthDashViewLabel">' +
            '<button type="button" class="ms365-auth-menu__dash-seg-btn" role="menuitemradio" data-dash-layout="preview-lehrer" aria-checked="false" title="Portal" aria-label="Portal">' +
            '<i class="bi bi-grid" aria-hidden="true"></i><span class="ms365-auth-menu__dash-seg-k">Portal</span></button>' +
            '<button type="button" class="ms365-auth-menu__dash-seg-btn" role="menuitemradio" data-dash-layout="full" aria-checked="false" title="IT-Backend" aria-label="IT-Backend">' +
            '<i class="bi bi-grid-3x3-gap-fill" aria-hidden="true"></i><span class="ms365-auth-menu__dash-seg-k">IT</span></button>' +
            '<button type="button" class="ms365-auth-menu__dash-seg-btn" role="menuitemradio" data-dash-layout="preview-schueler" aria-checked="false" title="Vorschau Schüler/in" aria-label="Vorschau Schüler/in">' +
            '<i class="bi bi-mortarboard" aria-hidden="true"></i><span class="ms365-auth-menu__dash-seg-k">Schüler</span></button>' +
            '</div>' +
            '<p class="ms365-auth-menu__dash-hint" id="ms365AuthDashViewHint" hidden></p>' +
            '</div>' +
            '<div class="ms365-auth-menu__section ms365-auth-menu__section--design" role="group" aria-label="Darstellung">' +
            '<div class="ms365-auth-menu__design-head">' +
            '<span class="ms365-auth-menu__theme-label" id="ms365AuthThemeLabel">Dunkles Design</span>' +
            '<div class="ms365-auth-menu__design-actions">' +
            '<button type="button" class="ms365-auth-menu__theme-switch" role="switch" data-ms365-auth-theme-toggle="1" aria-checked="false" title="Dunkles Design ein- oder ausschalten" aria-label="Dunkles Design" aria-labelledby="ms365AuthThemeLabel">' +
            '<span class="ms365-auth-menu__theme-switch-track" aria-hidden="true">' +
            '<span class="ms365-auth-menu__theme-switch-thumb"></span></span>' +
            '</button></div></div>' +
            brandGridHtml() +
            '</div>' +
            '<div class="ms365-auth-menu__section ms365-auth-menu__section--actions" role="group" aria-label="Konto">' +
            '<div class="ms365-auth-menu__section-label">Konto</div>' +
            '<div class="ms365-auth-menu__actions">' +
            '<a class="ms365-auth-menu__item" role="menuitem" id="ms365AuthAdminLink" href="admin.html" hidden>' +
            '<i class="bi bi-shield-lock" aria-hidden="true"></i><span>Admin-Bereich</span></a>' +
            '<a class="ms365-auth-menu__item" role="menuitem" id="ms365AuthActionLogLink" href="action-log.html">' +
            '<i class="bi bi-journal-text" aria-hidden="true"></i><span>Aktionsprotokoll</span></a>' +
            '<button type="button" class="ms365-auth-menu__item" role="menuitem" id="ms365AuthItTourBtn" hidden title="First-Run-Tour für Schul-IT von vorn starten">' +
            '<i class="bi bi-compass" aria-hidden="true"></i><span>IT-Tour erneut</span></button>' +
            '<button type="button" class="ms365-auth-menu__item" role="menuitem" id="ms365AuthLehrerTourBtn" hidden title="First-Run-Tour für das Lehrer-Portal von vorn starten">' +
            '<i class="bi bi-mortarboard" aria-hidden="true"></i><span>Lehrer-Tour erneut</span></button>' +
            '<button type="button" class="ms365-auth-menu__item" role="menuitem" id="ms365AuthSwitchBtn" title="Konto wechseln / Anmeldung zurücksetzen">' +
            '<i class="bi bi-arrow-repeat" aria-hidden="true"></i><span>Konto wechseln</span></button>' +
            '<button type="button" class="ms365-auth-menu__item ms365-auth-menu__item--danger" role="menuitem" id="ms365AuthLogoutBtn">' +
            '<i class="bi bi-box-arrow-right" aria-hidden="true"></i><span>Abmelden</span></button>' +
            '</div></div>' +
            '</div>';

        menu.appendChild(trigger);
        menu.appendChild(drop);
        wrap.appendChild(actions);
        wrap.appendChild(btn);
        wrap.appendChild(menu);
        return wrap;
    }

    function ensureAuthMenuBindings() {
        const trigger = document.getElementById('ms365AuthBadge');
        const actionLogLink = document.getElementById('ms365AuthActionLogLink');
        const adminLink = document.getElementById('ms365AuthAdminLink');
        const switchBtn = document.getElementById('ms365AuthSwitchBtn');
        const logoutBtn = document.getElementById('ms365AuthLogoutBtn');
        if (trigger && !trigger.dataset.bound) {
            trigger.dataset.bound = '1';
            trigger.addEventListener('click', function (e) {
                e.stopPropagation();
                toggleAuthMenu();
            });
        }
        if (adminLink && !adminLink.dataset.bound) {
            adminLink.dataset.bound = '1';
            adminLink.addEventListener('click', function (e) {
                e.preventDefault();
                closeAuthMenu();
                if (window.ms365OperatorAccess && typeof window.ms365OperatorAccess.openAdminArea === 'function') {
                    window.ms365OperatorAccess.openAdminArea();
                } else {
                    location.href = 'admin.html';
                }
            });
        }
        if (switchBtn && !switchBtn.dataset.bound) {
            switchBtn.dataset.bound = '1';
            switchBtn.addEventListener('click', function () {
                closeAuthMenu();
                forceFreshLogin().catch(function () {});
            });
        }
        if (actionLogLink && !actionLogLink.dataset.bound) {
            actionLogLink.dataset.bound = '1';
            actionLogLink.addEventListener('click', function () {
                closeAuthMenu();
            });
        }
        if (logoutBtn && !logoutBtn.dataset.bound) {
            logoutBtn.dataset.bound = '1';
            logoutBtn.addEventListener('click', function () {
                closeAuthMenu();
                logout().catch(function () {});
            });
        }
        const themeBtn = document.querySelector('#ms365AuthDropdown [data-ms365-auth-theme-toggle]');
        if (themeBtn && !themeBtn.dataset.bound) {
            themeBtn.dataset.bound = '1';
            themeBtn.addEventListener('click', function (e) {
                e.preventDefault();
                e.stopPropagation();
                if (window.ms365Theme && typeof window.ms365Theme.toggle === 'function') {
                    window.ms365Theme.toggle();
                }
            });
        }
        applyMenuBrandChoice('teal');
        if (window.ms365Theme && typeof window.ms365Theme.syncAuthMenuTheme === 'function') {
            window.ms365Theme.syncAuthMenuTheme();
        }

        bindAuthMenuDismiss();
    }

    function resolveAppRootHref(file) {
        try {
            if (
                window.ms365OperatorAccess &&
                typeof window.ms365OperatorAccess.resolveAppRootHref === 'function'
            ) {
                return window.ms365OperatorAccess.resolveAppRootHref(file);
            }
        } catch {
            /* ignore */
        }
        try {
            const p = String(window.location.pathname || '/').split('?')[0].split('#')[0];
            const norm = p.replace(/\\/g, '/');
            const iTools = norm.toLowerCase().indexOf('/tools/');
            if (iTools !== -1) return norm.slice(0, iTools) + '/' + String(file || '').replace(/^\//, '');
            const slash = norm.lastIndexOf('/');
            const dir = slash >= 0 ? norm.slice(0, slash + 1) : '/';
            return dir + String(file || '').replace(/^\//, '');
        } catch {
            return String(file || '');
        }
    }

    function formatBackupWhenDe(iso) {
        const ts = Date.parse(iso);
        if (!iso || isNaN(ts)) return '';
        const d = new Date(ts);
        const now = new Date();
        const sameDay =
            d.getFullYear() === now.getFullYear() &&
            d.getMonth() === now.getMonth() &&
            d.getDate() === now.getDate();
        const hh = String(d.getHours()).padStart(2, '0');
        const mm = String(d.getMinutes()).padStart(2, '0');
        const time = hh + ':' + mm;
        if (sameDay) return 'heute ' + time;
        const yday = new Date(now);
        yday.setDate(yday.getDate() - 1);
        const isYday =
            d.getFullYear() === yday.getFullYear() &&
            d.getMonth() === yday.getMonth() &&
            d.getDate() === yday.getDate();
        if (isYday) return 'gestern ' + time;
        const dd = String(d.getDate()).padStart(2, '0');
        const mo = String(d.getMonth() + 1).padStart(2, '0');
        return dd + '.' + mo + '.' + d.getFullYear() + ' ' + time;
    }

    function readSpoSyncAtTenantAware() {
        try {
            if (
                window.ms365StammdatenSpoAutoSync &&
                typeof window.ms365StammdatenSpoAutoSync.getStatus === 'function'
            ) {
                const st = window.ms365StammdatenSpoAutoSync.getStatus();
                if (st && st.lastAt) return String(st.lastAt);
            }
        } catch {
            /* ignore */
        }
        try {
            let tid = '';
            if (typeof window.ms365AuthGetAccountInfo === 'function') {
                const info = window.ms365AuthGetAccountInfo();
                tid = info && info.tenantId ? String(info.tenantId).trim() : '';
            }
            if (tid) {
                const map = JSON.parse(
                    localStorage.getItem('ms365-stammdaten-spo-sync-by-tenant-v2') || '{}'
                );
                if (map && map[tid] && map[tid].at) return String(map[tid].at);
            }
        } catch {
            /* ignore */
        }
        try {
            const m = JSON.parse(localStorage.getItem('ms365-stammdaten-spo-sync-v1') || '{}') || {};
            return m.at ? String(m.at) : '';
        } catch {
            return '';
        }
    }

    function readLastBackupAt() {
        let browserAt = '';
        let spoAt = '';
        try {
            browserAt = localStorage.getItem('ms365-last-backup-export-at') || '';
        } catch {
            /* ignore */
        }
        spoAt = readSpoSyncAtTenantAware();
        const bTs = Date.parse(browserAt);
        const sTs = Date.parse(spoAt);
        if (!isNaN(bTs) && !isNaN(sTs)) return bTs >= sTs ? browserAt : spoAt;
        if (!isNaN(bTs)) return browserAt;
        if (!isNaN(sTs)) return spoAt;
        return '';
    }

    function isStammdatenLocalFirstRebuild() {
        try {
            const lf = window.ms365StammdatenLocalFirst;
            if (lf && typeof lf.isStammdatenLocalFirst === 'function') {
                return !!lf.isStammdatenLocalFirst();
            }
        } catch {
            /* ignore */
        }
        return false;
    }

    function isSpoManualBackupAllowedUi() {
        try {
            const lf = window.ms365StammdatenLocalFirst;
            if (lf && typeof lf.isSpoManualBackupAllowed === 'function') {
                return !!lf.isSpoManualBackupAllowed();
            }
        } catch {
            /* ignore */
        }
        return !isStammdatenLocalFirstRebuild();
    }

    function localFirstBackupHint() {
        try {
            const lf = window.ms365StammdatenLocalFirst;
            if (lf && typeof lf.localFirstStatusMessage === 'function') {
                return lf.localFirstStatusMessage();
            }
        } catch {
            /* ignore */
        }
        return 'Lokal gespeichert: Browser-Backup und IT-Synchronisierung.';
    }

    /**
     * Lokal-First: Abgleich ausblenden. Manuelle IT-Bib (Phase 4) wieder zeigen.
     * @param {HTMLElement|null|undefined} wrap
     */
    function applyLocalFirstBackupPanel(wrap) {
        if (!wrap || !isStammdatenLocalFirstRebuild()) return;
        const manualOk = isSpoManualBackupAllowedUi();
        wrap.querySelectorAll('[data-local-first-hide="spo-block"]').forEach(function (el) {
            const label = el.querySelector('.ms365-backup-panel__label');
            const t = label ? String(label.textContent || '') : '';
            if (/Abgleich/i.test(t) || el.getAttribute('data-local-first-hide') === 'spo-compare') {
                el.hidden = true;
                el.setAttribute('aria-hidden', 'true');
                return;
            }
            if (manualOk) {
                el.hidden = false;
                el.removeAttribute('aria-hidden');
            } else {
                el.hidden = true;
                el.setAttribute('aria-hidden', 'true');
            }
        });
        wrap.querySelectorAll('[data-local-first-hide="spo-compare"]').forEach(function (el) {
            el.hidden = true;
            el.setAttribute('aria-hidden', 'true');
        });
        const setup = wrap.querySelector('[data-ms365-spo-sync="setup"]');
        if (setup) {
            if (manualOk) {
                setup.hidden = false;
                setup.removeAttribute('aria-hidden');
            } else {
                setup.hidden = true;
                setup.setAttribute('aria-hidden', 'true');
            }
        }
        try {
            const lf = window.ms365StammdatenLocalFirst;
            if (lf && typeof lf.applyLocalFirstSpoUi === 'function') lf.applyLocalFirstSpoUi(wrap);
            if (lf && typeof lf.applyLocalFirstCompareUi === 'function') lf.applyLocalFirstCompareUi(wrap);
        } catch {
            /* ignore */
        }
        const note = wrap.querySelector('[data-local-first-backup-note]');
        if (note) {
            if (manualOk) {
                note.hidden = true;
                note.textContent = '';
            } else {
                note.hidden = false;
                note.textContent = localFirstBackupHint();
            }
        }
    }

    function refreshBackupHeaderStatus() {
        const statusEl = document.getElementById('ms365BackupPanelStatus');
        const trigger = document.getElementById('ms365BackupHeaderBtn');
        const last = readLastBackupAt();
        const ts = Date.parse(last);
        const ageHours = !isNaN(ts) ? (Date.now() - ts) / (1000 * 3600) : Infinity;
        const fresh = ageHours < 24;
        const aging = ageHours >= 24 && ageHours < 72;
        const localFirst = isStammdatenLocalFirstRebuild();
        let statusText = '';
        let statusClass = 'ms365-backup-panel__status';
        if (localFirst) {
            const when = last && !isNaN(ts) ? formatBackupWhenDe(last) : '';
            const manual = isSpoManualBackupAllowedUi();
            statusText = when
                ? (manual ? 'Zuletzt gesichert: ' : 'Lokal-First · Backup zuletzt: ') + when
                : manual
                  ? 'Noch nicht gesichert – Browser oder IT-Bibliothek'
                  : 'Lokal-First · bitte Browser-Backup exportieren';
            statusClass += fresh ? ' ms365-backup-panel__status--ok' : ' ms365-backup-panel__status--warn';
        } else if (!last || isNaN(ts)) {
            statusText = 'Noch nicht gesichert';
            statusClass += ' ms365-backup-panel__status--warn';
        } else {
            const when = formatBackupWhenDe(last);
            statusText = 'Zuletzt gesichert: ' + when + (fresh ? ' ✅' : ' – bitte erneuern');
            statusClass += fresh ? ' ms365-backup-panel__status--ok' : ' ms365-backup-panel__status--warn';
        }
        const tone = fresh ? 'ok' : aging ? 'warn' : 'stale';
        const title = fresh
            ? 'Datensicherung – zuletzt: ' + formatBackupWhenDe(last)
            : 'Datensicherung – bitte sichern';
        const aria = fresh ? 'Datensicherung (aktuell)' : 'Datensicherung (nicht aktuell)';
        const sig = [tone, statusText, title, localFirst ? '1' : '0'].join('|');
        if (trigger && trigger.dataset.ms365BackupUiSig === sig) {
            if (statusEl && statusEl.textContent === statusText && statusEl.className === statusClass) {
                return;
            }
        }
        if (statusEl) {
            if (statusEl.textContent !== statusText) statusEl.textContent = statusText;
            if (statusEl.className !== statusClass) statusEl.className = statusClass;
        }
        const dot = trigger ? trigger.querySelector('.ms365-backup-header__dot') : null;
        if (dot) {
            const wantOk = tone === 'ok';
            const wantWarn = tone === 'warn';
            const wantStale = tone === 'stale';
            if (dot.classList.contains('ms365-backup-header__dot--ok') !== wantOk) {
                dot.classList.toggle('ms365-backup-header__dot--ok', wantOk);
            }
            if (dot.classList.contains('ms365-backup-header__dot--warn') !== wantWarn) {
                dot.classList.toggle('ms365-backup-header__dot--warn', wantWarn);
            }
            if (dot.classList.contains('ms365-backup-header__dot--stale') !== wantStale) {
                dot.classList.toggle('ms365-backup-header__dot--stale', wantStale);
            }
        }
        if (trigger) {
            trigger.classList.toggle('ms365-backup-header__btn--ok', !!fresh);
            trigger.classList.toggle('ms365-backup-header__btn--stale', !fresh && !aging);
            trigger.classList.toggle('ms365-backup-header__btn--aging', !!aging);
            if (trigger.title !== title) trigger.title = title;
            if (trigger.getAttribute('aria-label') !== aria) trigger.setAttribute('aria-label', aria);
            trigger.dataset.ms365BackupUiSig = sig;
        }
    }

    function bindBackupPanelActions() {
        try {
            if (window.ms365BrowserBackup && typeof window.ms365BrowserBackup.bindUi === 'function') {
                window.ms365BrowserBackup.bindUi();
            }
        } catch {
            /* ignore */
        }
        try {
            if (window.ms365StammdatenSpoSyncUi && typeof window.ms365StammdatenSpoSyncUi.bind === 'function') {
                window.ms365StammdatenSpoSyncUi.bind();
            }
        } catch {
            /* ignore */
        }
        refreshBackupHeaderStatus();
    }

    function ensureBackupHeaderControl(container) {
        if (!container) return null;
        if (!isCurrentItStorageAdmin()) {
            const existing = document.getElementById('ms365BackupHeader');
            if (existing) existing.remove();
            return null;
        }
        let wrap = document.getElementById('ms365BackupHeader');
        if (!wrap) {
            wrap = document.createElement('div');
            wrap.id = 'ms365BackupHeader';
            wrap.className = 'ms365-backup-header';
            wrap.innerHTML =
                '<button type="button" class="ms365-backup-header__btn" id="ms365BackupHeaderBtn" ' +
                'aria-haspopup="dialog" aria-expanded="false" aria-controls="ms365BackupPanel" ' +
                'title="Datensicherung" aria-label="Datensicherung">' +
                '<i class="bi bi-floppy" aria-hidden="true"></i>' +
                '<span class="ms365-backup-header__dot" aria-hidden="true"></span>' +
                '</button>' +
                '<div class="ms365-backup-panel" id="ms365BackupPanel" role="dialog" aria-label="Datensicherung" hidden>' +
                '<div class="ms365-backup-panel__head">' +
                '<i class="bi bi-floppy" aria-hidden="true"></i>' +
                '<strong>Datensicherung</strong>' +
                '</div>' +
                '<div class="ms365-backup-panel__block">' +
                '<div class="ms365-backup-panel__label">Browser-Backup</div>' +
                '<div class="ms365-backup-panel__actions">' +
                '<button type="button" class="ms365-backup-panel__btn" data-ms365-backup="export">' +
                '<i class="bi bi-upload" aria-hidden="true"></i>Exportieren</button>' +
                '<button type="button" class="ms365-backup-panel__btn" data-ms365-backup="import">' +
                '<i class="bi bi-download" aria-hidden="true"></i>Importieren</button>' +
                '<input type="file" id="ms365BackupPanelImportFile" class="ms365-backup-panel__file" ' +
                'data-ms365-backup="import-file" accept="application/json,.json" hidden>' +
                '</div></div>' +
                '<p class="ms365-backup-panel__note muted" data-local-first-backup-note hidden></p>' +
                '<div class="ms365-backup-panel__block" data-local-first-hide="spo-block">' +
                '<div class="ms365-backup-panel__label">SharePoint (IT)</div>' +
                '<div class="ms365-backup-panel__actions">' +
                '<button type="button" class="ms365-backup-panel__btn" data-ms365-spo-sync="upload">' +
                '<i class="bi bi-cloud-arrow-up" aria-hidden="true"></i>Sichern</button>' +
                '<button type="button" class="ms365-backup-panel__btn" data-ms365-spo-sync="load">' +
                '<i class="bi bi-cloud-arrow-down" aria-hidden="true"></i>Laden</button>' +
                '</div></div>' +
                '<div class="ms365-backup-panel__block" data-local-first-hide="spo-compare" hidden>' +
                '<div class="ms365-backup-panel__label">Abgleich</div>' +
                '<div class="ms365-backup-panel__actions">' +
                '<a class="ms365-backup-panel__btn" href="' +
                resolveAppRootHref('tools/stammdaten-backup-abgleich.html?run=1') +
                '">' +
                '<i class="bi bi-columns-gap" aria-hidden="true"></i>Lokal vs. IT prüfen</a>' +
                '</div></div>' +
                '<div class="ms365-backup-panel__foot">' +
                '<a class="ms365-backup-panel__setup" href="' +
                resolveAppRootHref('tools/stammdaten-uebergabe.html#setup') +
                '" data-ms365-spo-sync="setup">' +
                '<i class="bi bi-gear" aria-hidden="true"></i>IT-Sicherungsbibliothek einrichten</a>' +
                '<p class="ms365-backup-panel__status" id="ms365BackupPanelStatus" role="status"></p>' +
                '</div></div>';
        } else {
            const setup = wrap.querySelector('[data-ms365-spo-sync="setup"]');
            if (setup) setup.setAttribute('href', resolveAppRootHref('tools/stammdaten-uebergabe.html#setup'));
            const compare = wrap.querySelector('a[href*="stammdaten-backup-abgleich"]');
            if (compare) {
                compare.setAttribute('href', resolveAppRootHref('tools/stammdaten-backup-abgleich.html?run=1'));
            }
            // Bestehende Panels ohne data-Attribute nachrüsten (Lokal-First-Hide)
            wrap.querySelectorAll('.ms365-backup-panel__block').forEach(function (block) {
                const label = block.querySelector('.ms365-backup-panel__label');
                const t = label ? String(label.textContent || '') : '';
                if (/Abgleich/i.test(t)) {
                    block.setAttribute('data-local-first-hide', 'spo-compare');
                    block.hidden = true;
                } else if (/SharePoint/i.test(t)) {
                    block.setAttribute('data-local-first-hide', 'spo-block');
                }
            });
            if (!wrap.querySelector('[data-local-first-backup-note]')) {
                const note = document.createElement('p');
                note.className = 'ms365-backup-panel__note muted';
                note.setAttribute('data-local-first-backup-note', '');
                note.hidden = true;
                const firstBlock = wrap.querySelector('.ms365-backup-panel__block');
                if (firstBlock && firstBlock.parentNode) {
                    firstBlock.parentNode.insertBefore(note, firstBlock.nextSibling);
                }
            }
            // Älteres Markup: Import war <label for=…> – auf Button umstellen
            const legacyImport = wrap.querySelector('label.ms365-backup-panel__btn[for="ms365BackupPanelImportFile"]');
            if (legacyImport && !wrap.querySelector('[data-ms365-backup="import"]')) {
                const btn = document.createElement('button');
                btn.type = 'button';
                btn.className = 'ms365-backup-panel__btn';
                btn.setAttribute('data-ms365-backup', 'import');
                btn.innerHTML = legacyImport.innerHTML;
                legacyImport.replaceWith(btn);
            }
        }

        if (
            document.body &&
            (document.body.classList.contains('page-dashboard') ||
                document.body.classList.contains('app-shell-chrome'))
        ) {
            wrap.classList.add('ms365-backup-header--dash');
        }

        const schulregister = document.getElementById('ms365HeaderSchulregister');
        const widget = document.getElementById('ms365AuthWidget');
        const before =
            schulregister && schulregister.parentElement === container
                ? schulregister
                : widget && widget.parentElement === container
                  ? widget
                  : null;
        if (before) {
            if (wrap.parentElement !== container || wrap.nextElementSibling !== before) {
                container.insertBefore(wrap, before);
            }
        } else if (wrap.parentElement !== container) {
            container.appendChild(wrap);
        }

        const btn = document.getElementById('ms365BackupHeaderBtn');
        if (btn && !btn.dataset.bound) {
            btn.dataset.bound = '1';
            btn.addEventListener('click', function (e) {
                e.stopPropagation();
                toggleBackupPanel();
            });
        }
        bindAuthMenuDismiss();
        applyLocalFirstBackupPanel(wrap);
        bindBackupPanelActions();
        return wrap;
    }

    function resolveTenantPageHref() {
        try {
            const p = String(window.location.pathname || '/').split('?')[0].split('#')[0];
            const norm = p.replace(/\\/g, '/');
            const iTools = norm.toLowerCase().indexOf('/tools/');
            if (iTools !== -1) return norm.slice(0, iTools) + '/tenant.html';
            const slash = norm.lastIndexOf('/');
            const dir = slash >= 0 ? norm.slice(0, slash + 1) : '/';
            return dir + 'tenant.html';
        } catch {
            return 'tenant.html';
        }
    }

    function resolveSchulOrganigrammHref() {
        try {
            const base = resolveTenantPageHref().replace(/#.*$/, '');
            return base + '#organigramm';
        } catch {
            return 'tenant.html#organigramm';
        }
    }

    function isOnTenantRegisterPage() {
        return /\/tenant\.html(?:\?|#|$)/i.test(String(window.location.pathname || '').replace(/\\/g, '/'));
    }

    function isOrganigrammHash() {
        const raw = String(window.location.hash || '')
            .replace(/^#/, '')
            .trim()
            .toLowerCase();
        return (
            raw === 'organigramm' ||
            raw === 'schul-organigramm' ||
            raw === 'schulorganigramm' ||
            raw === 'org'
        );
    }

    function isOnSchulOrganigrammPage() {
        const path = String(window.location.pathname || '').replace(/\\/g, '/');
        if (/\/schul-organigramm\.html(?:\?|#|$)/i.test(path)) return true;
        return isOnTenantRegisterPage() && isOrganigrammHash();
    }

    function isOnStammdatenListsView() {
        return isOnTenantRegisterPage() && !isOrganigrammHash();
    }

    function syncSchoolContextHeaderActive() {
        const stammdaten = document.getElementById('ms365HeaderSchulregister');
        const organigramm = document.getElementById('ms365HeaderSchulOrganigramm');
        const onOrg = isOnSchulOrganigrammPage();
        const onLists = isOnStammdatenListsView();
        if (stammdaten) {
            if (stammdaten.classList.contains('is-active') !== onLists) {
                stammdaten.classList.toggle('is-active', onLists);
            }
            if (onLists) {
                if (stammdaten.getAttribute('aria-current') !== 'page') {
                    stammdaten.setAttribute('aria-current', 'page');
                }
            } else if (stammdaten.hasAttribute('aria-current')) {
                stammdaten.removeAttribute('aria-current');
            }
            if (stammdaten.hidden) stammdaten.hidden = false;
            const listsHref = resolveTenantPageHref().replace(/#.*$/, '');
            if (stammdaten.getAttribute('href') !== listsHref) stammdaten.href = listsHref;
        }
        if (organigramm) {
            if (organigramm.classList.contains('is-active') !== onOrg) {
                organigramm.classList.toggle('is-active', onOrg);
            }
            if (onOrg) {
                if (organigramm.getAttribute('aria-current') !== 'page') {
                    organigramm.setAttribute('aria-current', 'page');
                }
            } else if (organigramm.hasAttribute('aria-current')) {
                organigramm.removeAttribute('aria-current');
            }
            if (organigramm.hidden) organigramm.hidden = false;
            const orgHref = resolveSchulOrganigrammHref();
            if (organigramm.getAttribute('href') !== orgHref) organigramm.href = orgHref;
        }
    }

    function ensureHeaderNavLink(container, opts) {
        if (!container || !opts || !opts.id) return null;
        let link = document.getElementById(opts.id);
        const hide = !!opts.hide;
        if (!link) {
            link = document.createElement('a');
            link.id = opts.id;
            link.className = opts.className || 'ms365-header-schulregister';
            link.innerHTML = opts.innerHTML || '';
        }
        link.href = opts.href || '#';
        link.title = opts.title || '';
        link.hidden = hide;
        if (hide) return null;
        if (
            document.body &&
            (document.body.classList.contains('page-dashboard') ||
                document.body.classList.contains('app-shell-chrome'))
        ) {
            link.classList.add('ms365-header-schulregister--dash');
        }
        return link;
    }

    function placeHeaderLinkBeforeAuth(container, link) {
        if (!container || !link) return;
        const widget = document.getElementById('ms365AuthWidget');
        const before = widget && widget.parentElement === container ? widget : null;
        if (before) {
            if (link.parentElement !== container || link.nextElementSibling !== before) {
                container.insertBefore(link, before);
            }
        } else if (link.parentElement !== container) {
            container.appendChild(link);
        }
    }

    function ensureSchoolContextSwitch(container) {
        if (!container) return null;
        let switcher = document.getElementById('ms365HeaderSchoolSwitch');
        if (!switcher) {
            switcher = document.createElement('div');
            switcher.id = 'ms365HeaderSchoolSwitch';
            switcher.className = 'ms365-header-school-switch';
            switcher.setAttribute('role', 'navigation');
            switcher.setAttribute('aria-label', 'Schule: Stammdaten oder Organigramm');
        }
        placeHeaderLinkBeforeAuth(container, switcher);

        const orgLink = ensureHeaderNavLink(switcher, {
            id: 'ms365HeaderSchulOrganigramm',
            className: 'ms365-header-schulregister ms365-header-schul-organigramm',
            href: resolveSchulOrganigrammHref(),
            title: 'Schul-Organigramm',
            hide: false,
            innerHTML:
                '<i class="bi bi-diagram-3" aria-hidden="true"></i>' +
                '<span class="ms365-header-schulregister__label">Organigramm</span>'
        });
        const stammdatenLink = ensureHeaderNavLink(switcher, {
            id: 'ms365HeaderSchulregister',
            className: 'ms365-header-schulregister',
            href: resolveTenantPageHref().replace(/#.*$/, ''),
            title: 'Stammdaten pflegen',
            hide: false,
            innerHTML:
                '<i class="bi bi-journal-bookmark" aria-hidden="true"></i>' +
                '<span class="ms365-header-schulregister__label">Stammdaten</span>'
        });
        if (orgLink && orgLink.parentElement !== switcher) switcher.appendChild(orgLink);
        if (stammdatenLink && stammdatenLink.parentElement !== switcher) switcher.appendChild(stammdatenLink);
        // Reihenfolge: Stammdaten | Organigramm
        if (stammdatenLink && orgLink && stammdatenLink.nextElementSibling !== orgLink) {
            switcher.insertBefore(stammdatenLink, orgLink);
        }
        wireSchoolContextSwitchClicks(stammdatenLink, orgLink);
        if (typeof window.ms365SyncFrontendPlannerHeaderChrome === 'function') {
            window.ms365SyncFrontendPlannerHeaderChrome();
        }
        syncSchoolContextHeaderActive();
        return switcher;
    }

    /**
     * Auf tenant.html: Umschalten ohne Navigation/Reload (sonst wirkt der Wechsel „ewig“).
     * Von anderen Seiten bleiben die Links normale Navigation.
     */
    function wireSchoolContextSwitchClicks(stammdatenLink, orgLink) {
        function lastNonOrganigrammTabId() {
            try {
                const stored = localStorage.getItem('ms365-tenant-main-active-tab-v1') || '';
                if (stored && stored !== 'tabMainOrganigramm') return stored;
            } catch {
                /* ignore */
            }
            return 'tabMainStammdaten';
        }

        function activateTenantTab(tabId) {
            if (typeof window.ms365TenantTabActivate === 'function') {
                window.ms365TenantTabActivate(tabId);
                return;
            }
            try {
                window.dispatchEvent(
                    new CustomEvent('ms365-register-tab-request', {
                        detail: { tabBtnId: tabId }
                    })
                );
            } catch {
                /* ignore */
            }
        }

        if (orgLink && !orgLink.dataset.schoolSwitchBound) {
            orgLink.dataset.schoolSwitchBound = '1';
            orgLink.addEventListener('click', function (ev) {
                if (!isOnTenantRegisterPage()) return;
                ev.preventDefault();
                activateTenantTab('tabMainOrganigramm');
                syncSchoolContextHeaderActive();
            });
        }
        if (stammdatenLink && !stammdatenLink.dataset.schoolSwitchBound) {
            stammdatenLink.dataset.schoolSwitchBound = '1';
            stammdatenLink.addEventListener('click', function (ev) {
                if (!isOnTenantRegisterPage()) return;
                ev.preventDefault();
                activateTenantTab(lastNonOrganigrammTabId());
                syncSchoolContextHeaderActive();
            });
        }
    }

    function ensureSchulregisterHeaderLink(container) {
        return ensureSchoolContextSwitch(container);
    }

    function ensureSchulOrganigrammHeaderLink(container) {
        return ensureSchoolContextSwitch(container);
    }

    function placeAuthWidgetInMenuHeader() {
        const adminSlot = document.getElementById('adminAppTopActions');
        const header = adminSlot || $('.header') || $('header');
        if (!header) return false;
        let wrap = $('#ms365AuthWidget');
        const menuV =
            wrap &&
            wrap.querySelector('#ms365AuthDropdown') &&
            wrap.querySelector('#ms365AuthDropdown').getAttribute('data-ms365-auth-menu-v');
        if (!wrap || !wrap.querySelector('#ms365AuthMenu') || menuV !== '14') {
            if (wrap && wrap.parentElement) wrap.parentElement.removeChild(wrap);
            wrap = createAuthWidget();
        }
        if (adminSlot) {
            adminSlot.hidden = false;
            wrap.style.position = '';
            wrap.style.top = '';
            wrap.style.right = '';
            wrap.style.zIndex = '';
            wrap.style.marginLeft = '0';
            wrap.style.flexWrap = 'nowrap';
            if (wrap.parentElement !== adminSlot) adminSlot.appendChild(wrap);
            /* Betreiber-Admin: nur Konto – keine Schul-Stammdaten-/Backup-Chrome */
            const isOperatorAdminPortal =
                !!(document.body && document.body.classList.contains('admin-app-page'));
            if (isOperatorAdminPortal) {
                [
                    'ms365BackupHeader',
                    'ms365HeaderSchulOrganigramm',
                    'ms365HeaderSchulregister'
                ].forEach(function (id) {
                    const el = document.getElementById(id);
                    if (el && el.parentElement === adminSlot) el.remove();
                });
            } else {
                ensureSchulregisterHeaderLink(adminSlot);
                ensureSchulOrganigrammHeaderLink(adminSlot);
                ensureBackupHeaderControl(adminSlot);
                /* Portal / Tool ohne IT-Shell: Organigramm & Stammdaten ausblenden */
                try {
                    var hideItHeader = false;
                    if (document.documentElement.hasAttribute('data-dash-app-only')) {
                        hideItHeader = true;
                    } else if (
                        document.body &&
                        document.body.classList.contains('page-dashboard') &&
                        window.ms365DashboardAudience &&
                        typeof window.ms365DashboardAudience.getLayoutMode === 'function' &&
                        /^(apps|preview)-/.test(
                            String(window.ms365DashboardAudience.getLayoutMode() || '')
                        )
                    ) {
                        hideItHeader = true;
                    } else if (
                        typeof window.ms365SyncFrontendPlannerHeaderChrome === 'function'
                    ) {
                        window.ms365SyncFrontendPlannerHeaderChrome();
                    }
                    if (hideItHeader) {
                        [
                            'ms365BackupHeader',
                            'ms365HeaderSchoolSwitch',
                            'ms365HeaderSchulOrganigramm',
                            'ms365HeaderSchulregister',
                            'dashHeaderSearchSlot'
                        ].forEach(function (id) {
                            const el = document.getElementById(id);
                            if (el) {
                                el.hidden = true;
                                el.setAttribute('aria-hidden', 'true');
                            }
                        });
                    }
                } catch (e) {
                    /* ignore */
                }
            }
        } else {
            try {
                header.style.position = header.style.position || 'relative';
            } catch {
                /* ignore */
            }
            let cluster = document.getElementById('ms365HeaderRightCluster');
            if (!cluster) {
                cluster = document.createElement('div');
                cluster.id = 'ms365HeaderRightCluster';
                cluster.className = 'ms365-header-right-cluster';
                header.appendChild(cluster);
            }
            wrap.style.position = '';
            wrap.style.top = '';
            wrap.style.right = '';
            wrap.style.zIndex = '';
            wrap.style.marginLeft = '0';
            wrap.style.flexWrap = 'nowrap';
            if (wrap.parentElement !== cluster) cluster.appendChild(wrap);
            ensureSchulregisterHeaderLink(cluster);
            ensureSchulOrganigrammHeaderLink(cluster);
            ensureBackupHeaderControl(cluster);
        }
        ensureAuthMenuBindings();
        import('./dashboard-auth-menu-policy.js')
            .then(function (m) {
                if (m && typeof m.ensureHeaderShellSwitch === 'function') {
                    m.ensureHeaderShellSwitch(document.getElementById('adminAppTopActions'));
                }
                if (m && typeof m.refreshAuthMenuAudiencePolicy === 'function') {
                    return m.refreshAuthMenuAudiencePolicy();
                }
            })
            .catch(function () {
                /* ignore */
            });
        import('./ms365-data-tables-boot.js')
            .then(function (m) {
                if (m && typeof m.bootMs365DataTables === 'function') m.bootMs365DataTables();
            })
            .catch(function () {
                /* ignore */
            });
        import('./app-header-chrome.js')
            .then(function (m) {
                if (m && typeof m.normalizeAppHeaderActionsOrder === 'function') {
                    m.normalizeAppHeaderActionsOrder(document.getElementById('adminAppTopActions'));
                }
            })
            .catch(function () {
                /* ignore */
            });
        // UI sofort, ohne Auth-Event-Sturm beim Platzieren
        setWidgetState({ silent: true });
        try {
            if (typeof window.ms365RefreshContextBar === 'function') window.ms365RefreshContextBar();
        } catch {
            /* ignore */
        }
        if (typeof window.ms365SyncFrontendPlannerHeaderChrome === 'function') {
            window.ms365SyncFrontendPlannerHeaderChrome();
        }
        return true;
    }

    function ensureHeaderWidget() {
        const header = document.getElementById('adminAppTopActions') || $('.header') || $('header');
        if (!header) return;
        const wrap = document.getElementById('ms365AuthWidget');
        const alreadyPlaced =
            !!(wrap && wrap.querySelector('#ms365AuthMenu') && wrap.parentElement && header.contains(wrap));
        if (alreadyPlaced) {
            // Kein erneutes place/auth-widget-ready – sonst Header-Flackern (Persona/Autosave-Kette)
            syncSchoolContextHeaderActive();
            refreshBackupHeaderStatus();
            return;
        }
        placeAuthWidgetInMenuHeader();
        try {
            window.dispatchEvent(new CustomEvent('ms365-auth-widget-ready'));
        } catch {
            /* ignore */
        }
    }

    async function forceFreshLogin() {
        try {
            const instance = await ensurePca();
            await clearMsalCache(instance);
        } catch {
            // ignore – wir versuchen den Redirect trotzdem
        }
        try {
            return await login(DEFAULT_SCOPES, { prompt: 'select_account' });
        } catch {
            // bei Redirect ohnehin kein weiterer Code mehr
        }
    }

    /** @type {{ key: string, url: string, settled: boolean, inflight: boolean }} */
    let signedInPhoto = { key: '', url: '', settled: false, inflight: false };

    function accountInitials(name) {
        const parts = String(name || '')
            .trim()
            .split(/\s+/)
            .filter(Boolean);
        if (parts.length >= 2) {
            return (parts[0].charAt(0) + parts[parts.length - 1].charAt(0)).toUpperCase();
        }
        if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
        return '';
    }

    function paintAuthAvatars(name, url) {
        if (typeof document === 'undefined' || typeof document.querySelectorAll !== 'function') return;
        const initials = accountInitials(name);
        document.querySelectorAll('[data-ms365-auth-avatar]').forEach(function (el) {
            const img = el.querySelector('img');
            const fallback = el.querySelector('.ms365-auth-menu__avatar-fallback');
            if (url && img) {
                img.src = url;
                img.hidden = false;
                el.classList.add('has-photo');
                if (fallback) fallback.hidden = true;
                return;
            }
            if (img) {
                img.hidden = true;
                img.removeAttribute('src');
            }
            el.classList.remove('has-photo');
            if (fallback) {
                fallback.hidden = false;
                fallback.textContent = initials;
            }
        });
    }

    function clearSignedInPhoto() {
        if (signedInPhoto.url) {
            try {
                URL.revokeObjectURL(signedInPhoto.url);
            } catch {
                /* ignore */
            }
        }
        signedInPhoto = { key: '', url: '', settled: false, inflight: false };
        paintAuthAvatars('', '');
    }

    /**
     * Profilbild des angemeldeten Kontos (Graph /me/photo, User.Read).
     * Ohne Foto bleiben die Initialen.
     * @param {object|null} account
     */
    function syncSignedInPhoto(account) {
        if (!account) {
            clearSignedInPhoto();
            return;
        }
        const key = String(account.username || account.homeAccountId || account.localAccountId || '')
            .trim()
            .toLowerCase();
        const name = accountDisplayName(account);
        if (!key) {
            paintAuthAvatars(name, '');
            return;
        }
        if (signedInPhoto.key === key && (signedInPhoto.settled || signedInPhoto.inflight)) {
            paintAuthAvatars(name, signedInPhoto.url);
            return;
        }
        if (signedInPhoto.key !== key && signedInPhoto.url) {
            try {
                URL.revokeObjectURL(signedInPhoto.url);
            } catch {
                /* ignore */
            }
            signedInPhoto.url = '';
        }
        signedInPhoto.key = key;
        signedInPhoto.settled = false;
        signedInPhoto.inflight = true;
        paintAuthAvatars(name, '');
        acquireTokenSilentOnly(DEFAULT_SCOPES)
            .then(function (token) {
                return fetch('https://graph.microsoft.com/v1.0/me/photos/96x96/$value', {
                    headers: { Authorization: 'Bearer ' + token }
                });
            })
            .then(function (res) {
                if (signedInPhoto.key !== key) return null;
                if (!res || !res.ok) {
                    signedInPhoto.inflight = false;
                    signedInPhoto.settled = !!(
                        res &&
                        (res.status === 404 || res.status === 400 || res.status === 403)
                    );
                    return null;
                }
                return res.blob();
            })
            .then(function (blob) {
                if (signedInPhoto.key !== key) return;
                if (!blob) return;
                signedInPhoto.inflight = false;
                const type = String(blob.type || '');
                if (!blob.size || (type && type.indexOf('image/') !== 0)) {
                    signedInPhoto.settled = true;
                    paintAuthAvatars(name, '');
                    return;
                }
                const url = URL.createObjectURL(blob);
                signedInPhoto.url = url;
                signedInPhoto.settled = true;
                const current = getAccount();
                paintAuthAvatars(current ? accountDisplayName(current) : name, url);
            })
            .catch(function () {
                if (signedInPhoto.key === key) signedInPhoto.inflight = false;
            });
    }

    function setWidgetState(opts) {
        if (setWidgetState._busy) return;
        setWidgetState._busy = true;
        try {
            setWidgetStateImpl(opts || {});
        } finally {
            setWidgetState._busy = false;
        }
    }

    function setWidgetStateImpl(opts) {
        const silent = !!(opts && opts.silent);
        const badgeText = document.getElementById('ms365AuthBadgeText');
        const btn = document.getElementById('ms365AuthBtn');
        const menu = document.getElementById('ms365AuthMenu');
        const trigger = document.getElementById('ms365AuthBadge');
        const menuName = document.getElementById('ms365AuthMenuName');
        const menuMail = document.getElementById('ms365AuthMenuMail');
        const menuMeta = menu && menu.querySelector('.ms365-auth-menu__meta');
        const switchBtn = document.getElementById('ms365AuthSwitchBtn');
        const logoutBtn = document.getElementById('ms365AuthLogoutBtn');
        const a = getAccount();
        const name = accountDisplayName(a);
        const mail = a && a.username ? String(a.username) : '';
        const loggedIn = !!a;
        const prevLoggedIn = setWidgetState._lastLoggedIn;
        const prevLabel = setWidgetState._lastLabel || '';
        const label = a ? accountLabel(a) : '';
        closeAuthMenu();
        ensureAuthMenuBindings();
        if (badgeText) badgeText.textContent = a ? name : 'Konto';
        if (menuName) menuName.textContent = name;
        if (menuMail) {
            menuMail.textContent = mail && mail !== name ? mail : '';
            menuMail.hidden = !(mail && mail !== name);
        }
        if (menuMeta) menuMeta.hidden = !a;
        if (switchBtn) switchBtn.hidden = !a;
        if (logoutBtn) logoutBtn.hidden = !a;
        const adminLink = document.getElementById('ms365AuthAdminLink');
        const applyAdminLink = function () {
            if (!adminLink) return;
            var show = false;
            if (
                a &&
                window.ms365OperatorAccess &&
                typeof window.ms365OperatorAccess.shouldShowAdminMenuLink === 'function'
            ) {
                show = !!window.ms365OperatorAccess.shouldShowAdminMenuLink();
            } else if (
                a &&
                window.ms365OperatorAccess &&
                typeof window.ms365OperatorAccess.isCurrentUserOperator === 'function'
            ) {
                show = !!window.ms365OperatorAccess.isCurrentUserOperator();
            }
            adminLink.hidden = !show;
            if (
                show &&
                window.ms365OperatorAccess &&
                window.ms365OperatorAccess.resolveAppRootHref
            ) {
                adminLink.href = window.ms365OperatorAccess.resolveAppRootHref('admin.html');
            }
        };
        const operatorReady =
            !!(
                window.ms365OperatorAccess &&
                typeof window.ms365OperatorAccess.refreshOperatorStatus === 'function' &&
                window.ms365LicenseApi &&
                typeof window.ms365LicenseApi.fetchAdminMe === 'function'
            );
        applyAdminLink();
        var skipOperator =
            !!(window.MS365_LICENSE_API && window.MS365_LICENSE_API.skipOperatorCheck === true);
        if (a && operatorReady && !skipOperator) {
            var gen = (setWidgetState._operatorRefreshGen || 0) + 1;
            setWidgetState._operatorRefreshGen = gen;
            window.ms365OperatorAccess.refreshOperatorStatus().then(function () {
                if (setWidgetState._operatorRefreshGen !== gen) return;
                applyAdminLink();
            });
        } else if (a && skipOperator) {
            applyAdminLink();
            if (adminLink) adminLink.hidden = true;
        } else if (a && !operatorReady) {
            /* pin-gate lädt operator-access/license-api deferred – kurz nachziehen */
            if (!setWidgetState._operatorRetryTimers) setWidgetState._operatorRetryTimers = 0;
            if (setWidgetState._operatorRetryTimers < 12) {
                setWidgetState._operatorRetryTimers += 1;
                setTimeout(function () {
                    setWidgetState({ silent: true });
                }, 250);
            }
        } else if (!a && window.ms365OperatorAccess && window.ms365OperatorAccess.clearOperatorCache) {
            window.ms365OperatorAccess.clearOperatorCache();
            applyAdminLink();
            setWidgetState._operatorRetryTimers = 0;
        }
        const actionLogLink = document.getElementById('ms365AuthActionLogLink');
        if (
            actionLogLink &&
            window.ms365OperatorAccess &&
            typeof window.ms365OperatorAccess.resolveAppRootHref === 'function'
        ) {
            actionLogLink.href = window.ms365OperatorAccess.resolveAppRootHref('action-log.html');
        }
        if (window.ms365SchoolYearUi && typeof window.ms365SchoolYearUi.bindSchoolYearControls === 'function') {
            window.ms365SchoolYearUi.bindSchoolYearControls();
        }
        refreshBackupHeaderStatus();
        if (trigger) {
            trigger.setAttribute('aria-label', a ? 'Konto: ' + accountLabel(a) : 'Konto');
            trigger.title = a ? accountLabel(a) : 'Konto';
        }
        if (menu) menu.hidden = !a;
        if (btn) {
            if (a) {
                btn.hidden = true;
                btn.onclick = null;
            } else {
                btn.hidden = false;
                btn.setAttribute('aria-label', 'Anmelden');
                btn.title = 'Anmelden';
                btn.innerHTML = '<i class="bi bi-box-arrow-in-right"></i>Anmelden';
                btn.onclick = function () {
                    btn.disabled = true;
                    const prev = btn.innerHTML;
                    btn.innerHTML = '<i class="bi bi-hourglass-split"></i>Anmelden …';
                    login(resolvePreferredLoginScopes())
                        .catch(function (e) {
                            let msg = (e && e.message) || String(e || 'Anmeldung fehlgeschlagen');
                            if (isAdminConsentRequiredError(e) || isAdminConsentRequiredError({ message: msg })) {
                                const hint = teacherAdminConsentHint(
                                    typeof location !== 'undefined' ? location.pathname : ''
                                );
                                msg =
                                    hint.message +
                                    ' Schul-IT: Blaupause öffnen → „App für die ganze Schule freigeben“ (' +
                                    hint.href +
                                    ').';
                            }
                            if (typeof window.ms365ToastOrAlert === 'function') {
                                window.ms365ToastOrAlert(msg, {
                                    kind: 'error',
                                    forceDialog: isAdminConsentRequiredError(e) || /Administratorgenehmigung/i.test(msg)
                                });
                            } else {
                                window.alert(msg);
                            }
                        })
                        .finally(function () {
                            btn.disabled = false;
                            if (!getAccount()) {
                                btn.innerHTML = prev || '<i class="bi bi-box-arrow-in-right"></i>Anmelden';
                            }
                        });
                };
            }
        }
        setWidgetState._lastLoggedIn = loggedIn;
        setWidgetState._lastLabel = label;
        syncSignedInPhoto(a);
        if (typeof window.ms365SyncFrontendPlannerHeaderChrome === 'function') {
            window.ms365SyncFrontendPlannerHeaderChrome();
        }
        if (loggedIn && label && label !== prevLabel) {
            try {
                window.dispatchEvent(new CustomEvent('ms365-auth-account-ready'));
            } catch {
                /* ignore */
            }
        }
        // Kein Event-Sturm: nur bei echtem Login-/Logout-Wechsel benachrichtigen
        if (silent) return;
        if (prevLoggedIn === loggedIn && prevLabel === label && prevLoggedIn !== undefined) return;
        try {
            window.dispatchEvent(
                new CustomEvent('ms365-auth-state-changed', {
                    detail: { loggedIn: loggedIn, accountLabel: label }
                })
            );
        } catch {
            /* ignore */
        }
    }

    let authBootSettled = false;
    let resolveAuthBoot = null;
    const authBootPromise = new Promise(function (resolve) {
        resolveAuthBoot = resolve;
    });
    function markAuthBootSettled() {
        if (authBootSettled) return;
        authBootSettled = true;
        if (typeof resolveAuthBoot === 'function') resolveAuthBoot();
        try {
            window.dispatchEvent(
                new CustomEvent('ms365-auth-boot-settled', {
                    detail: { loggedIn: !!getAccount() }
                })
            );
        } catch {
            /* ignore */
        }
    }

    async function init() {
        if (typeof document === 'undefined') return;
        try {
            try {
                const headerMod = await import('./app-global-header.js');
                if (headerMod && typeof headerMod.ensureAppHeaderChrome === 'function') {
                    headerMod.ensureAppHeaderChrome();
                } else if (headerMod && typeof headerMod.mountAppGlobalHeader === 'function') {
                    headerMod.mountAppGlobalHeader();
                }
            } catch {
                /* ignore */
            }
            try {
                const chromePol = await import('./frontend-planner-chrome-policy.js');
                if (chromePol && typeof chromePol.bootFrontendPlannerChromePolicy === 'function') {
                    chromePol.bootFrontendPlannerChromePolicy();
                }
            } catch {
                /* ignore */
            }
            ensureHeaderWidget();
            try {
                const scopeMod = await import('./auth-login-scopes.js');
                window.__ms365AuthLoginScopesMod = scopeMod;
                if (typeof scopeMod.applyPreferredLoginScopes === 'function') {
                    scopeMod.applyPreferredLoginScopes();
                }
            } catch {
                /* ignore – Fallback User.Read */
            }
            try {
                window.dispatchEvent(new CustomEvent('ms365-auth-widget-ready'));
            } catch {
                // ignore
            }
            if (!publicDemoBlocked()) {
                try {
                    await withTimeout(ensurePca(), 8000);
                } catch {
                    // ignore (widget still renders; Anmelden bleibt nutzbar)
                }
            }
            setWidgetState();
            import('./dashboard-auth-menu-policy.js')
                .then(function (m) {
                    if (m && typeof m.bootAuthMenuAudiencePolicy === 'function') {
                        m.bootAuthMenuAudiencePolicy();
                    }
                })
                .catch(function () {
                    /* ignore */
                });
            // Admin: kein SSO-Silent (vermeidet Hänger/Freezes auf localhost)
            const path = String((window.location && window.location.pathname) || '');
            const isAdmin = /\/admin\.html(?:\?|#|$)/i.test(path);
            if (!isAdmin && !publicDemoBlocked()) {
                try {
                    if (pca && !getAccount()) {
                        await trySsoSilent(DEFAULT_SCOPES);
                    }
                } catch {
                    // ignore
                }
                setWidgetState();
            }
        } finally {
            markAuthBootSettled();
        }
    }

    // Public API for tools
    window.ms365AuthEnsureInitialized = ensurePca;
    window.ms365AuthEnsureBootSettled = function () {
        return authBootPromise;
    };
    window.ms365AuthIsBootSettled = function () {
        return authBootSettled;
    };
    window.ms365AuthGetActionSlot = function () {
        try {
            return document.getElementById('ms365AuthActions');
        } catch {
            return null;
        }
    };
    window.ms365AuthGetAccountLabel = function () {
        try {
            return accountLabel(getAccount());
        } catch {
            return '';
        }
    };
    window.ms365AuthIsLoggedIn = function () {
        try {
            return !!getAccount();
        } catch {
            return false;
        }
    };
    window.ms365AuthLogin = login;
    window.ms365AuthSwitchAccount = switchAccount;
    window.ms365AuthLogout = logout;
    window.ms365AuthRememberReturnUrl = rememberPostLoginReturnUrl;
    window.ms365AuthPinReturnUrl = pinAuthReturnToThisPage;
    window.ms365AuthAcquireToken = acquireToken;
    window.ms365AuthAcquireTokenSilent = acquireTokenSilentOnly;
    window.ms365AuthAcquireTokenFresh = acquireTokenFresh;
    window.ms365AuthAcquireTokenPopup = acquireTokenPopup;
    window.ms365AuthAcquireIdToken = acquireIdToken;
    window.ms365AuthAcquireIdTokenPopup = acquireIdTokenPopup;
    window.ms365AuthGetAccountInfo = function () {
        try {
            const a = getAccount();
            if (!a) return null;
            const claims = a.idTokenClaims || {};
            return {
                username: a.username ? String(a.username) : '',
                name: a.name ? String(a.name) : '',
                tenantId: String(a.tenantId || claims.tid || '').trim(),
                oid: String(claims.oid || '').trim(),
                upn: String(claims.preferred_username || claims.upn || a.username || '').trim()
            };
        } catch {
            return null;
        }
    };
    window.ms365AuthRefreshWidget = setWidgetState;
    window.ms365AuthGetTenantId = async function ms365AuthGetTenantId() {
        try {
            await ensurePca();
            const a = getAccount();
            if (!a) return '';
            return String(a.tenantId || (a.idTokenClaims && a.idTokenClaims.tid) || '').trim();
        } catch {
            return '';
        }
    };
    window.ms365AuthGetUserPrincipalName = function ms365AuthGetUserPrincipalName() {
        try {
            const a = getAccount();
            return a && a.username ? String(a.username).trim() : '';
        } catch {
            return '';
        }
    };
    window.ms365SyncSchoolContextHeader = syncSchoolContextHeaderActive;

    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
    else init();
    // Daten-Tabellen unabhängig vom Auth-Widget booten
    import('./ms365-data-tables-boot.js')
        .then(function (m) {
            if (m && typeof m.bootMs365DataTables === 'function') m.bootMs365DataTables();
        })
        .catch(function () {
            /* ignore */
        });
    try {
        window.addEventListener('hashchange', function () {
            syncSchoolContextHeaderActive();
        });
    } catch {
        /* ignore */
    }
    try {
        window.addEventListener('ms365-menu-header-ready', function () {
            // Nur platzieren, nicht erneut voll initialisieren (vermeidet Event-Schleifen)
            const header = document.getElementById('adminAppTopActions') || document.querySelector('.header') || document.querySelector('header');
            if (!header) return;
            if (document.getElementById('ms365AuthWidget')) return;
            placeAuthWidgetInMenuHeader();
        });
    } catch {
        /* ignore */
    }
    try {
        window.addEventListener('ms365-spo-sync-status', function () {
            refreshBackupHeaderStatus();
        });
        window.addEventListener('ms365-browser-backup-status', function () {
            refreshBackupHeaderStatus();
        });
        window.addEventListener('ms365-auth-state-changed', function () {
            refreshBackupHeaderStatus();
        });
        window.addEventListener('ms365-dashboard-persona-ready', function () {
            ensureHeaderWidget();
        });
    } catch {
        /* ignore */
    }
})();


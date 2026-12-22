(function () {
    'use strict';

    var script = document.currentScript;
    var SESSION_KEY = 'ms365-access-granted-v1';
    var ACCESS_OVERRIDE_KEY = 'ms365-schooltool-access-override-v1';

    function safeLoadJson(key) {
        try {
            var raw = localStorage.getItem(key);
            if (!raw) return null;
            return JSON.parse(String(raw));
        } catch (e) {
            return null;
        }
    }

    function effectiveUserAccessConfig(config) {
        var override = safeLoadJson(ACCESS_OVERRIDE_KEY);
        /* Repo-Config enabled:false schlägt lokales Override (PIN bewusst abgeschaltet). */
        var enabled =
            config && config.enabled === false
                ? false
                : override && typeof override.enabled === 'boolean'
                  ? override.enabled
                  : !!(config && config.enabled !== false);

        var pinsFromOverride = override && Array.isArray(override.pins) ? override.pins : null;
        var pins =
            pinsFromOverride && pinsFromOverride.length
                ? pinsFromOverride
                : config && Array.isArray(config.pins)
                  ? config.pins
                  : [];

        return { enabled: enabled, pins: pins };
    }

    function injectScript(fileName, marker, asModule) {
        try {
            if (!script || !script.src) return;
            if (document.querySelector('script[' + marker + '="1"]')) return;
            var s = document.createElement('script');
            s.src = new URL(fileName, script.src).href;
            if (asModule) s.type = 'module';
            else s.defer = true;
            s.setAttribute(marker, '1');
            (document.head || document.documentElement).appendChild(s);
        } catch (e) {
            /* ignore */
        }
    }

    injectScript('public-demo-boot.js', 'data-ms365-public-demo-boot', true);

    function injectContextBar() {
        if (/\/welcome\.html(?:\?|#|$)/i.test(location.pathname)) return;
        if (/\/ms365-schooltool\.html(?:\?|#|$)/i.test(location.pathname)) return;
        injectScript('school-year-ui.js', 'data-ms365-school-year-ui', true);
        injectScript('context-bar.js', 'data-ms365-context-bar', false);
    }

    function injectPublishedStamp() {
        if (/\/welcome\.html(?:\?|#|$)/i.test(location.pathname)) return;
        injectScript('app-published-stamp.js', 'data-ms365-published-stamp', true);
    }

    function hasScriptEnding(name) {
        var scripts = document.getElementsByTagName('script');
        for (var i = 0; i < scripts.length; i++) {
            var src = String(scripts[i].src || '').split('?')[0].split('#')[0];
            if (src.toLowerCase().endsWith('/' + name.toLowerCase())) return true;
        }
        return false;
    }

    function injectAuthUiIfMissing() {
        if (hasScriptEnding('msal-auth-ui.js') || document.getElementById('ms365AuthWidget')) return;
        injectScript('msal-auth-ui.js', 'data-ms365-auth-ui-fallback', true);
    }

    function ensureGlobalAuthShell() {
        var path = String(location.pathname || '');
        if (
            /\/welcome\.html(?:\?|#|$)/i.test(path) ||
            /\/ms365-schooltool\.html(?:\?|#|$)/i.test(path)
        ) {
            return;
        }
        if (window.MS365_MSAL_CONFIG || hasScriptEnding('ms365-config.js')) {
            injectAuthUiIfMissing();
            return;
        }
        try {
            if (!script || !script.src) return;
            var config = document.createElement('script');
            config.src = new URL('../../ms365-config.js', script.src).href;
            config.async = false;
            config.setAttribute('data-ms365-config-fallback', '1');
            config.addEventListener('load', injectAuthUiIfMissing);
            config.addEventListener('error', function () {
                /* Auth bleibt bewusst optional, wenn die Konfiguration nicht verfügbar ist. */
            });
            (document.head || document.documentElement).appendChild(config);
        } catch (e) {
            /* ignore */
        }
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', ensureGlobalAuthShell, { once: true });
    } else {
        ensureGlobalAuthShell();
    }

    if (/\/welcome\.html(?:\?|#|$)/i.test(location.pathname)) return;
    /* Hilfe/Datenschutz ohne erneute PIN – auch in einem neuen Tab lesbar. */
    var isHelpPage = /\/hilfe\.html(?:\?|#|$)/i.test(location.pathname);

    var config = typeof window !== 'undefined' ? window.MS365_ACCESS_CONFIG : null;

    var isAdminPage =
        /\/admin\.html(?:\?|#|$)/i.test(location.pathname) ||
        /\/tools\/license-backend-setup\.html(?:\?|#|$)/i.test(location.pathname);
    if (isAdminPage) {
        /* Admin: MSAL + License-API /admin/me (Betreiber in Azure), kein Session-Flag allein. */
        injectScript('operator-access.js', 'data-ms365-operator-access', false);
        injectScript('license-api-client.js', 'data-ms365-license-api', false);
        injectScript('operator-admin-boot.js', 'data-ms365-operator-admin-boot', false);
        injectScript('feedback-ui.js', 'data-ms365-feedback-ui', false);
        injectContextBar();
        injectPublishedStamp();
        injectScript('app-shell-boot.js', 'data-ms365-app-shell-boot', true);
        injectScript('app-paths.js', 'data-ms365-app-paths', true);
        injectScript('app-paths-boot.js', 'data-ms365-app-paths-boot', true);
        return;
    }

    var userAccess = effectiveUserAccessConfig(config);
    var needsPin = !!(userAccess && userAccess.enabled !== false && Array.isArray(userAccess.pins) && userAccess.pins.length);
    var hasAdminSession = false;
    try {
        hasAdminSession =
            window.ms365OperatorAccess &&
            typeof window.ms365OperatorAccess.isCurrentUserOperator === 'function' &&
            window.ms365OperatorAccess.isCurrentUserOperator();
    } catch (e) {
        hasAdminSession = false;
    }
    if (!isAdminPage && !isHelpPage && needsPin && sessionStorage.getItem(SESSION_KEY) !== '1' && !hasAdminSession) {
        var welcome = 'welcome.html';
        if (script && script.src) {
            try {
                welcome = new URL('../../welcome.html', script.src).href;
            } catch (e) {
                /* keep relative fallback */
            }
        }
        var ret = location.pathname + location.search + location.hash;
        var sep = welcome.indexOf('?') >= 0 ? '&' : '?';
        location.replace(welcome + sep + 'return=' + encodeURIComponent(ret));
        return;
    }

    injectContextBar();
    injectPublishedStamp();
    injectScript('app-shell-boot.js', 'data-ms365-app-shell-boot', true);
    injectScript('app-paths.js', 'data-ms365-app-paths', true);
    injectScript('app-paths-boot.js', 'data-ms365-app-paths-boot', true);
    /* App-Dialoge statt window.confirm/alert (Fluent/App-Look) */
    injectScript('app-dialog.js', 'data-ms365-app-dialog', false);
    /* Datensicherung Kopfzeile: Register vor Backup (c7 / R21) */
    injectScript('storage-register.js', 'data-ms365-storage-register', false);
    injectScript('browser-backup.js', 'data-ms365-browser-backup', false);
    /* Shared Graph-Client (ESM) optional vor spo-graph; spo-graph bleibt klassisches Script */
    injectScript('graph-client.js', 'data-ms365-graph-client', true);
    /* Graph-Helfer vor Sync-UI (IT-Bibliothek Sichern/Laden braucht window.ms365SpoGraph) */
    injectScript('../tools/sharepoint/spo-graph-shared.js', 'data-ms365-spo-graph', false);
    injectScript('stammdaten-sharepoint-sync-ui.js', 'data-ms365-spo-sync-ui', true);
    injectScript('operator-access.js', 'data-ms365-operator-access', false);
    /* Phase 3: Lizenz-Gate – nicht auf Admin/Setup (dort greift isExemptPath zusätzlich) */
    if (!isAdminPage && !isHelpPage) {
        injectScript('license-api-client.js', 'data-ms365-license-api', false);
        injectScript('license-gate-core.js', 'data-ms365-license-gate-core', false);
        injectScript('license-gate.js', 'data-ms365-license-gate', false);
        injectScript('feedback-ui.js', 'data-ms365-feedback-ui', false);
    } else if (isHelpPage) {
        injectScript('license-api-client.js', 'data-ms365-license-api', false);
        injectScript('feedback-ui.js', 'data-ms365-feedback-ui', false);
    }
})();

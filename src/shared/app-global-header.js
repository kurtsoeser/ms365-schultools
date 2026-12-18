/**
 * Einheitlicher Sticky-Header (wie Dashboard) auf allen App-Seiten mit msal-auth-ui.
 */
import {
    buildAppChromeHeaderHtml,
    detectAppHeaderMode,
    ensureAppChromeStylesheets,
    markToolSubheader,
    normalizeAppHeaderActionsOrder,
    resolveAppRootHref
} from './app-header-chrome.js';

export { resolveAppRootHref };

export function shouldMountAppGlobalHeader() {
    if (typeof document === 'undefined' || !document.body) return false;
    const p = String(window.location.pathname || '').replace(/\\/g, '/');
    if (/\/welcome\.html(?:\?|#|$)/i.test(p)) return false;
    if (/\/landing\//i.test(p)) return false;
    return !document.getElementById('dashCompactHeader');
}

function bootHeaderIdentityChipLazy() {
    import('./header-identity-chip.js')
        .then(function (m) {
            if (m && typeof m.bootHeaderIdentityChip === 'function') m.bootHeaderIdentityChip();
        })
        .catch(function () {});
}

function bootGlobalHeaderQuickSearch() {
    import('./dashboard-quick-search.js')
        .then(function (m) {
            if (m && typeof m.bootDashboardQuickSearch === 'function') {
                m.bootDashboardQuickSearch();
            }
        })
        .catch(function () {
            /* ignore */
        });
}

/**
 * Stellt sicher, dass der App-Header (sticky) mit einheitlichen Styles vorhanden ist.
 * @returns {boolean}
 */
export function ensureAppHeaderChrome() {
    if (typeof document === 'undefined' || !document.body) return false;

    document.body.classList.add('app-shell-chrome');
    ensureAppChromeStylesheets();

    if (document.getElementById('dashCompactHeader')) {
        markToolSubheader();
        const slot = document.getElementById('adminAppTopActions');
        normalizeAppHeaderActionsOrder(slot);
        import('./app-tool-chrome.js')
            .then(function (m) {
                if (m && typeof m.bootToolPageChrome === 'function') m.bootToolPageChrome();
            })
            .catch(function () {
                /* ignore */
            });
        import('./app-role-chrome.js')
            .then(function (m) {
                if (m && typeof m.bootAppRoleChrome === 'function') m.bootAppRoleChrome();
            })
            .catch(function () {
                /* ignore */
            });
        import('./it-workspace-shell.js')
            .then(function (m) {
                if (m && typeof m.bootItWorkspaceShell === 'function') m.bootItWorkspaceShell();
            })
            .catch(function () {
                /* ignore */
            });
        import('./app-mobile-nav.js')
                .then(function (m) {
                        if (m && typeof m.bootAppMobileNav === 'function') m.bootAppMobileNav();
                })
                .catch(function () {
                        /* ignore */
                });
        bootGlobalHeaderQuickSearch();
        bootHeaderIdentityChipLazy();
        return true;
    }

    if (!shouldMountAppGlobalHeader()) return false;
    return mountAppGlobalHeader();
}

export function mountAppGlobalHeader() {
    if (typeof document === 'undefined' || !document.body) return false;

    document.body.classList.add('app-shell-chrome');
    ensureAppChromeStylesheets();

    if (document.getElementById('dashCompactHeader')) {
        markToolSubheader();
        return false;
    }

    if (!shouldMountAppGlobalHeader()) return false;

    const container = document.querySelector('.container.page-card, .container');
    if (!container) return false;

    const mode = detectAppHeaderMode();
    const wrap = document.createElement('div');
    wrap.innerHTML = buildAppChromeHeaderHtml(mode);
    const header = wrap.firstElementChild;
    if (!header) return false;

    const first = container.firstElementChild;
    if (first) container.insertBefore(header, first);
    else container.appendChild(header);

    markToolSubheader();
    normalizeAppHeaderActionsOrder(document.getElementById('adminAppTopActions'));

    import('./app-tool-chrome.js')
        .then(function (m) {
            if (m && typeof m.bootToolPageChrome === 'function') m.bootToolPageChrome();
        })
        .catch(function () {
            /* ignore */
        });

    import('./app-role-chrome.js')
        .then(function (m) {
            if (m && typeof m.bootAppRoleChrome === 'function') m.bootAppRoleChrome();
        })
        .catch(function () {
            /* ignore */
        });

    import('./dashboard-compact-header.js')
        .then(function (m) {
            if (m && typeof m.mountDashboardCompactHeader === 'function') {
                m.mountDashboardCompactHeader();
            }
        })
        .catch(function () {
            /* ignore */
        });

    import('./it-workspace-shell.js')
        .then(function (m) {
            if (m && typeof m.bootItWorkspaceShell === 'function') m.bootItWorkspaceShell();
        })
        .catch(function () {
            /* ignore */
        });
    import('./app-mobile-nav.js')
        .then(function (m) {
            if (m && typeof m.bootAppMobileNav === 'function') m.bootAppMobileNav();
        })
        .catch(function () {
            /* ignore */
        });
    bootGlobalHeaderQuickSearch();
    bootHeaderIdentityChipLazy();

    return true;
}

export { normalizeAppHeaderActionsOrder, ensureAppChromeStylesheets, buildAppChromeHeaderHtml };

/**
 * Einheitlicher Werkzeug-Subheader (unter dem App-Sticky-Header).
 *
 * Layout:
 * 1) app-tool-chrome__intro – Icon, Titel, Kurztext, Hilfe (zentriert)
 * 2) app-tool-chrome__nav – Toolbar; „← Dashboard“ immer als erster Button
 */
import { markToolSubheader } from './app-header-chrome.js';
import { itNavCatalog } from './it-nav-catalog.js';
import {
    normalizeWorkspaceHref,
    resolveActiveWorkspaceTaskId,
    workspaceHrefsMatch
} from './it-workspace-nav.js';
import {
    resolveItSetupHrefForAppHref,
    resolvePortalSwitchTarget
} from './portal-app-link.js';
import { readItShellChoice } from './dashboard-layout-mode.js';

function currentToolHref() {
    try {
        const path = String(location.pathname || '').replace(/\\/g, '/');
        const leaf = path.split('/').filter(Boolean).pop() || '';
        let rel = leaf;
        if (/\/tools\//i.test(path)) rel = 'tools/' + leaf;
        return normalizeWorkspaceHref(rel + (location.search || '') + (location.hash || ''));
    } catch {
        return '';
    }
}

/**
 * Liefert die kanonische IT-Lage aus dem gemeinsamen Werkzeugbaum.
 * @param {string} [href]
 * @param {any[]} [tree]
 * @returns {{ taskId: string, overviewHash: string, areaLabel: string, areaIcon: string, toolLabel: string, toolHref: string }|null}
 */
export function resolveToolBreadcrumbContext(href, tree) {
    const current = normalizeWorkspaceHref(href || currentToolHref());
    if (!current) return null;
    const catalog = Array.isArray(tree) ? tree : itNavCatalog();
    const taskId = resolveActiveWorkspaceTaskId(catalog, current);
    if (!taskId) return null;
    const area = catalog.find(function (node) {
        return String(node && node.id || '') === taskId;
    });
    if (!area) return null;
    let matched = null;
    (area.tools || []).some(function (tool) {
        if (workspaceHrefsMatch(tool.href, current)) {
            matched = tool;
            return true;
        }
        return false;
    });
    if (!matched) {
        (area.tools || []).some(function (tool) {
            if (workspaceHrefsMatch(tool.href, current, { looseFile: true })) {
                matched = tool;
                return true;
            }
            return false;
        });
    }
    if (!matched) return null;
    return {
        taskId: taskId,
        overviewHash: String(area.overviewHash || ''),
        areaLabel: String(area.label || ''),
        areaIcon: String(area.icon || ''),
        toolLabel: String(matched.label || ''),
        toolHref: String(matched.href || '')
    };
}

function ensureToolBreadcrumb(sub) {
    if (!sub) return;
    let inItContext = false;
    try {
        inItContext =
            document.body.classList.contains('it-workspace-shell') ||
            document.documentElement.hasAttribute('data-dash-it-shell') ||
            (window.self !== window.top);
    } catch {
        inItContext = document.body.classList.contains('it-workspace-shell');
    }
    if (!inItContext) return;

    const context = resolveToolBreadcrumbContext();
    if (!context) return;
    let breadcrumb = sub.querySelector('.app-tool-chrome__breadcrumb');
    if (!breadcrumb) {
        breadcrumb = document.createElement('nav');
        breadcrumb.className = 'app-tool-chrome__breadcrumb';
        breadcrumb.setAttribute('aria-label', 'Standort in der IT-Navigation');
        const intro = sub.querySelector('.app-tool-chrome__intro');
        if (intro) intro.insertBefore(breadcrumb, intro.firstChild);
        else sub.insertBefore(breadcrumb, sub.firstChild);
    }
    const overviewHash = context.overviewHash ? '#' + encodeURIComponent(context.overviewHash) : '';
    breadcrumb.innerHTML =
        '<span class="app-tool-chrome__breadcrumb-root">Schul-IT</span>' +
        '<i class="bi bi-chevron-right" aria-hidden="true"></i>' +
        '<a href="../index.html' +
        overviewHash +
        '" class="app-tool-chrome__breadcrumb-area"></a>' +
        '<i class="bi bi-chevron-right" aria-hidden="true"></i>' +
        '<span class="app-tool-chrome__breadcrumb-current"></span>';
    const area = breadcrumb.querySelector('.app-tool-chrome__breadcrumb-area');
    const current = breadcrumb.querySelector('.app-tool-chrome__breadcrumb-current');
    if (area) area.textContent = context.areaLabel;
    if (current) current.textContent = context.toolLabel;
}

/**
 * @param {HTMLAnchorElement} a
 */
export function isDashboardBackLink(a) {
    if (!a || !a.getAttribute) return false;
    const href = String(a.getAttribute('href') || '').replace(/\\/g, '/');
    if (!/(?:^|\/)index\.html(?:\?|#|$)/i.test(href)) return false;
    const label = String(a.textContent || '')
        .replace(/\s+/g, ' ')
        .trim();
    return /dashboard/i.test(label);
}

/**
 * @param {ParentNode} root
 * @returns {HTMLAnchorElement|null}
 */
function _findDashboardLink(root) {
    if (!root) return null;
    const nav = document.getElementById('ms365HeaderNav');
    if (nav) {
        const links = nav.querySelectorAll('a[href]');
        for (let i = 0; i < links.length; i++) {
            if (isDashboardBackLink(links[i])) return links[i];
        }
    }
    const wayfind = root.querySelector('.app-tool-chrome__wayfind');
    if (wayfind) {
        const w = wayfind.querySelector('a.app-tool-chrome__back, a[href]');
        if (w && isDashboardBackLink(w)) return w;
    }
    const toolbar = root.querySelector('.app-tool-chrome__nav, .toolbar');
    if (toolbar) {
        const links = toolbar.querySelectorAll('a[href]');
        for (let j = 0; j < links.length; j++) {
            if (isDashboardBackLink(links[j])) return links[j];
        }
    }
    return null;
}

/**
 * @param {HTMLAnchorElement} link
 */
function upgradeDashboardBackLink(link) {
    link.classList.remove('btn');
    link.classList.add('app-tool-chrome__back', 'app-tool-chrome__nav-link');
    if (link.querySelector('.app-tool-chrome__back-label')) return;
    const raw = String(link.textContent || '')
        .replace(/\s+/g, ' ')
        .trim();
    const label = /dashboard/i.test(raw) ? 'Dashboard' : raw || 'Dashboard';
    link.textContent = '';
    const ic = document.createElement('i');
    ic.className = 'bi bi-arrow-left';
    ic.setAttribute('aria-hidden', 'true');
    const span = document.createElement('span');
    span.className = 'app-tool-chrome__back-label';
    span.textContent = label;
    link.appendChild(ic);
    link.appendChild(span);
}

/**
 * @param {HTMLElement} sub
 */
function ensureNavBar(sub) {
    let nav = sub.querySelector('.app-tool-chrome__nav');
    const toolbar = sub.querySelector('.toolbar');
    if (toolbar) {
        if (!nav) {
            toolbar.classList.add('app-tool-chrome__nav');
            nav = toolbar;
        } else if (toolbar !== nav) {
            while (toolbar.firstChild) nav.appendChild(toolbar.firstChild);
            toolbar.remove();
        }
    }
    if (!nav) {
        nav = document.createElement('nav');
        nav.className = 'app-tool-chrome__nav toolbar';
        nav.setAttribute('aria-label', 'Werkzeug-Navigation');
        sub.appendChild(nav);
    }
    return nav;
}

/**
 * @param {HTMLElement} nav
 */
function flattenNavBar(nav) {
    if (!nav) return;
    /* Backup-/Speichern-Block kurz herausnehmen, damit er nicht mit den Nav-Pillen vermischt wird */
    const actions = nav.querySelector('.ts-register-header-toolbar__actions');
    if (actions) actions.remove();

    const links = Array.from(nav.querySelectorAll('a[href]')).filter(function (a) {
        return !a.closest('.ts-register-save-drop__panel, .ts-list-import-drop__panel, [role="menu"]');
    });
    if (!links.length) {
        if (actions) nav.appendChild(actions);
        return;
    }

    let dash = null;
    const rest = [];
    links.forEach(function (a) {
        if (isDashboardBackLink(a)) dash = a;
        else rest.push(a);
    });

    const frag = document.createDocumentFragment();
    if (dash) {
        upgradeDashboardBackLink(dash);
        frag.appendChild(dash);
    }
    rest.forEach(function (a) {
        a.classList.add('app-tool-chrome__nav-link');
        frag.appendChild(a);
    });

    nav.textContent = '';
    nav.appendChild(frag);
    if (actions) nav.appendChild(actions);
}

/**
 * @param {HTMLElement} sub
 */
function placeDashboardInNav(sub) {
    const nav = ensureNavBar(sub);

    const wayfind = sub.querySelector('.app-tool-chrome__wayfind');
    if (wayfind) wayfind.remove();

    flattenNavBar(nav);

    const hasItems = nav.querySelector('a[href], button, input, select, textarea');
    nav.hidden = !hasItems;
}

function leafHref(href) {
    try {
        const url = new URL(String(href || ''), typeof location !== 'undefined' ? location.href : 'https://app.ms365.schule/');
        return String(url.pathname || '').replace(/\\/g, '/').split('/').filter(Boolean).pop() || '';
    } catch {
        return String(href || '').replace(/\\/g, '/').split('/').filter(Boolean).pop() || '';
    }
}

function pairLinkHref(href) {
    const leaf = leafHref(href);
    return leaf || '';
}

/**
 * Verschiebt vorhandene „Zum Setup/Zur Anwendung“-Aktionen in die Werkzeug-
 * Toolbar und ergänzt eine Gegenaktion, wenn zur aktuellen Seite ein
 * bekannter IT-/App-Gegenpart existiert.
 * @param {HTMLElement} sub
 */
function isItWorkspaceShell() {
    return !!(
        typeof document !== 'undefined' &&
        document.body &&
        document.body.classList.contains('it-workspace-shell')
    );
}

function isCompactChromeHost() {
    return !!(
        typeof document !== 'undefined' &&
        document.body &&
        (document.body.classList.contains('ts-admin-page') || isItWorkspaceShell())
    );
}

/** MS365-Mitgliedschaft: Wechsel läuft über die IT-Navigation, keine zweite Aktionsleiste. */
function isMembershipToolPage() {
    if (typeof document === 'undefined') return false;
    try {
        const ctx = resolveToolBreadcrumbContext();
        if (ctx && ctx.taskId === 'dashTaskGruppen') return true;
    } catch {
        /* ignore */
    }
    try {
        const path = String(location.pathname || '').replace(/\\/g, '/');
        return /schueler-lehrer-gruppen|verwaltung\.html|klassenvorstaende|arge-fachgruppen|klassenchats|datenhygiene|weitere-teams-gruppen|gaeste-verwalten|personen-verwaltung/i.test(
            path
        );
    } catch {
        return !!(document.querySelector && document.querySelector('.mg-page, .vw-page'));
    }
}

/**
 * IT-Shell / Stammdaten: Dashboard- und Pair-Pillen entfernen;
 * verbleibende fachliche Links als graue Aktionsleiste belassen.
 * @param {HTMLElement} sub
 */
function promoteToolActionRail(sub) {
    if (!sub) return;
    const nav = sub.querySelector('.app-tool-chrome__nav, .toolbar');
    if (!nav) return;

    Array.from(nav.querySelectorAll('a[href]')).forEach(function (a) {
        if (!(a instanceof HTMLAnchorElement)) return;
        if (isDashboardBackLink(a) || a.hasAttribute('data-it-workspace-hidden-back')) {
            a.remove();
            return;
        }
        if (a.hasAttribute('data-ms365-open-portal-app') || a.hasAttribute('data-ms365-open-it-setup')) {
            a.remove();
        }
    });

    const switchLink = nav.querySelector('#slgSwitchToolLink');
    if (switchLink) switchLink.remove();

    if (isMembershipToolPage()) {
        nav.hidden = true;
        nav.setAttribute('data-ms365-membership-rail-omitted', '1');
        return;
    }

    const hasItems = nav.querySelector('a[href], button:not([hidden]), input, select, textarea');
    if (!hasItems) {
        nav.hidden = true;
        return;
    }
    nav.hidden = false;
    nav.classList.add('tm-act-rail', 'app-tool-chrome__nav');
    nav.setAttribute('aria-label', 'Werkzeug-Aktionen');
    Array.from(nav.querySelectorAll('a[href]')).forEach(function (a) {
        a.classList.remove('btn', 'btn-success', 'fb-btn', 'fb-btn--ghost');
        a.classList.add('app-tool-chrome__nav-link');
    });
}

function ensureToolPairLink(sub) {
    if (!sub) return;
    /* Stammdaten / IT-Shell / Mitgliedschaft: keine Pair-Pillen */
    if (isCompactChromeHost() || isMembershipToolPage()) {
        return;
    }
    const nav = ensureNavBar(sub);

    document.querySelectorAll('[data-ms365-open-it-setup], [data-ms365-open-portal-app]').forEach(function (a) {
        if (!(a instanceof HTMLAnchorElement) || nav.contains(a)) return;
        a.classList.remove('btn', 'btn-success', 'fb-btn');
        a.classList.add('app-tool-chrome__nav-link');
        nav.appendChild(a);
    });

    if (readItShellChoice() !== 'full') return;

    const setupHref = resolveItSetupHrefForAppHref(location.pathname);
    if (setupHref) {
        if (!nav.querySelector('[data-ms365-open-it-setup]')) {
            const link = document.createElement('a');
            link.className = 'app-tool-chrome__nav-link';
            link.href = pairLinkHref(setupHref);
            link.setAttribute('data-ms365-open-it-setup', '1');
            link.setAttribute('aria-label', 'Zum Setup');
            link.innerHTML = '<i class="bi bi-sliders" aria-hidden="true"></i><span>Zum Setup</span>';
            nav.appendChild(link);
        }
        return;
    }

    const target = resolvePortalSwitchTarget(location.href);
    if (target.action !== 'navigate') return;
    if (nav.querySelector('[data-ms365-open-portal-app]')) return;
    const link = document.createElement('a');
    link.className = 'app-tool-chrome__nav-link';
    link.href = pairLinkHref(target.href);
    link.setAttribute('data-ms365-open-portal-app', '1');
    link.setAttribute('aria-label', 'Zur Anwendung');
    link.innerHTML = '<i class="bi bi-grid" aria-hidden="true"></i><span>Zur Anwendung</span>';
    nav.appendChild(link);
}

/**
 * @param {HTMLElement} header
 */
export function normalizeToolPageChrome(header) {
    if (typeof document === 'undefined') return false;
    markToolSubheader();

    const sub =
        header ||
        document.querySelector('.container.page-card > .header.app-tool-subheader') ||
        document.querySelector('.container > .header.app-tool-subheader');
    if (!sub || sub.classList.contains('dash-compact-header')) return false;
    if (!document.getElementById('dashCompactHeader')) return false;

    sub.dataset.appToolChrome = '1';
    sub.classList.add('app-tool-chrome');

    const legacyNav = document.getElementById('ms365HeaderNav');
    if (legacyNav) {
        legacyNav.querySelectorAll('a[href]').forEach(function (a) {
            if (isDashboardBackLink(a)) return;
            ensureNavBar(sub).appendChild(a);
        });
        legacyNav.remove();
    }

    let intro = sub.querySelector('.app-tool-chrome__intro');
    if (!intro) {
        intro = document.createElement('div');
        intro.className = 'app-tool-chrome__intro';
        const navExisting = sub.querySelector('.app-tool-chrome__nav, .toolbar');
        if (navExisting) sub.insertBefore(intro, navExisting);
        else sub.appendChild(intro);
    }

    ensureToolBreadcrumb(sub);

    sub.querySelectorAll('.app-tool-chrome__wayfind').forEach(function (w) {
        w.remove();
    });

    document.querySelectorAll('.tool-workspace-context').forEach(function (context) {
        context.remove();
    });

    const indicator = sub.querySelector('.header-tool-indicator');
    if (indicator && indicator.parentElement !== intro) intro.appendChild(indicator);

    const children = Array.from(sub.children);
    children.forEach(function (node) {
        if (!(node instanceof HTMLElement)) return;
        if (
            node === intro ||
            node.classList.contains('app-tool-chrome__nav') ||
            node.classList.contains('toolbar') ||
            node.tagName === 'H1'
        ) {
            return;
        }
        if (node.matches('p.header-help-row:not(.ts-header-info-row--nav), p:not(.header-help-row)')) {
            if (node.parentElement !== intro) intro.appendChild(node);
        }
    });

    const isAdminStammdaten =
        typeof document !== 'undefined' &&
        document.body &&
        document.body.classList.contains('ts-admin-page');
    if (isAdminStammdaten) {
        sub.querySelectorAll('.app-tool-chrome__nav, .toolbar.ts-register-header-toolbar, .toolbar.app-tool-chrome__nav').forEach(
            function (nav) {
                nav.hidden = true;
            }
        );
    } else if (isItWorkspaceShell() || isMembershipToolPage()) {
        placeDashboardInNav(sub);
        promoteToolActionRail(sub);
    } else {
        placeDashboardInNav(sub);
        ensureToolPairLink(sub);
    }

    const h1 = sub.querySelector(':scope > h1');
    if (h1) h1.hidden = true;
    document.documentElement.setAttribute('data-ms365-app-chrome-ready', '1');

    return true;
}

export function bootToolPageChrome() {
    normalizeToolPageChrome(null);
    import('./ms365-data-tables-boot.js')
        .then(function (m) {
            if (m && typeof m.bootMs365DataTables === 'function') m.bootMs365DataTables();
        })
        .catch(function () {
            /* ignore */
        });
    if (isItWorkspaceShell() || isMembershipToolPage()) {
        document.querySelectorAll('a[data-it-workspace-hidden-back="1"], a.app-tool-chrome__back').forEach(
            function (a) {
                const label = String(a.textContent || '');
                if (/dashboard/i.test(label) || a.hasAttribute('data-it-workspace-hidden-back')) {
                    a.hidden = true;
                }
            }
        );
        document.querySelectorAll('.header.app-tool-chrome').forEach(function (sub) {
            if (sub instanceof HTMLElement) promoteToolActionRail(sub);
        });
        document.querySelectorAll('#slgSwitchToolLink, a[data-ms365-open-portal-app]').forEach(function (el) {
            el.remove();
        });
    }
}

if (typeof window !== 'undefined') {
    window.ms365NormalizeToolPageChrome = bootToolPageChrome;
}

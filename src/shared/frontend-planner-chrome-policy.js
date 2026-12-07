/**
 * Tool-/Planer-Seiten: Sticky-Header wie Dashboard,
 * aber Suche / Datensicherung / Organigramm / Stammdaten nur im bewussten IT-Bereich
 * (isIt + Shell „full“), nie für reine Lehrkräfte/Schüler.
 */
import { getDashboardPersonas } from './dashboard-persona-session.js';
import { readItShellChoice } from './dashboard-layout-mode.js';

const FRONTEND_PLANNER_RE =
    /\/tools\/(?:freistellung-planer|lehrer-freistellung-planer|schularbeiten-planer|schulaktivitaeten-planer|projektwochen|srdp-anmeldung|termine-hub)\.html(?:\?|#|$)/i;

/**
 * @param {string} [pathname]
 */
export function isFrontendPlannerPage(pathname) {
    const p = String(
        pathname != null ? pathname : typeof window !== 'undefined' ? window.location.pathname : ''
    ).replace(/\\/g, '/');
    return FRONTEND_PLANNER_RE.test(p);
}

/**
 * Alle Werkzeug-Seiten (nicht Dashboard/Admin) – IT-Header nur bei IT-Shell.
 * @param {string} [pathname]
 */
export function isToolChromePage(pathname) {
    if (typeof document !== 'undefined' && document.body) {
        if (document.body.classList.contains('page-dashboard')) return false;
        if (document.body.classList.contains('admin-app-page')) return false;
        if (document.body.classList.contains('app-shell-chrome')) return true;
    }
    const p = String(
        pathname != null ? pathname : typeof window !== 'undefined' ? window.location.pathname : ''
    ).replace(/\\/g, '/');
    if (/\/(?:admin|index|tenant|hilfe|landing)\.html(?:\?|#|$)/i.test(p)) return false;
    return /\/tools\/[^/]+\.html(?:\?|#|$)/i.test(p) || isFrontendPlannerPage(p);
}

/**
 * @param {import('./dashboard-audience-resolve.js').DashboardPersonas|null|undefined} personas
 */
export function showItAppChrome(personas) {
    if (!personas || !personas.loggedIn) return false;
    let canIt = !!(personas.isIt || personas.globalAdmin || personas.designatedSchoolIt);
    if (!canIt) {
        try {
            if (
                window.ms365OperatorAccess &&
                typeof window.ms365OperatorAccess.isCurrentUserOperator === 'function' &&
                window.ms365OperatorAccess.isCurrentUserOperator()
            ) {
                canIt = true;
            }
        } catch {
            /* ignore */
        }
    }
    if (!canIt) return false;
    // Portal-first: Organigramm/Stammdaten nur nach bewusstem IT-Bereich
    try {
        return readItShellChoice() === 'full';
    } catch {
        return false;
    }
}

const PERSONA_CACHE_KEY = 'ms365-dashboard-persona-cache-v2';
const IT_WORKSPACE_FLAG_KEY = 'ms365-it-workspace-v1';

/**
 * Persona aus Memory oder Session-Cache (nach Reload oft nur Session).
 * @returns {import('./dashboard-audience-resolve.js').DashboardPersonas|null}
 */
function readCachedPersonasSync() {
    try {
        const cached = typeof window !== 'undefined' ? window.__ms365DashboardPersonasLast : null;
        if (cached && cached.loggedIn) return cached;
    } catch {
        /* ignore */
    }
    try {
        const raw = sessionStorage.getItem(PERSONA_CACHE_KEY);
        if (!raw) return null;
        const parsed = JSON.parse(raw);
        const p = parsed && parsed.personas;
        return p && p.loggedIn ? p : null;
    } catch {
        return null;
    }
}

/** Synchron (Header-Bau in msal-auth-ui) – IT-Chrome erst nach Persona + IT-Shell. */
export function shouldShowItAppChromeSync() {
    if (typeof document === 'undefined' || !isToolChromePage()) return true;
    try {
        if (readItShellChoice() !== 'full') return false;
    } catch {
        return false;
    }
    const cached = readCachedPersonasSync();
    if (cached) return showItAppChrome(cached);

    // Während Seitenwechsel in der IT-Arbeitsfläche: Chrome nicht portal-first zurücksetzen
    // (Auth/Persona sind beim Reload oft noch nicht da – sonst Flash von Portal-/Alt-Header).
    try {
        if (sessionStorage.getItem(IT_WORKSPACE_FLAG_KEY) === '1') return true;
    } catch {
        /* ignore */
    }

    return false;
}

const HEADER_IT_IDS = [
    'dashHeaderSearchSlot',
    'ms365BackupHeader',
    'ms365HeaderSchulOrganigramm',
    'ms365HeaderSchulregister',
    'dashRegisterToolbar'
];

/** @type {boolean|null} */
let lastAppliedItChrome = null;

/**
 * @param {boolean} showIt
 */
export function applyFrontendPlannerItChrome(showIt) {
    const next = !!showIt;
    if (lastAppliedItChrome === next) {
        // Trotzdem Attribute prüfen (andere Stellen können hidden umsetzen)
        const sample = document.getElementById('ms365BackupHeader') || document.getElementById('ms365HeaderSchulregister');
        if (sample && sample.hidden === !next) return;
    }
    lastAppliedItChrome = next;
    const hide = !next;
    HEADER_IT_IDS.forEach(function (id) {
        const el = document.getElementById(id);
        if (!el) return;
        if (el.hidden !== hide) el.hidden = hide;
        const aria = hide ? 'true' : 'false';
        if (el.getAttribute('aria-hidden') !== aria) el.setAttribute('aria-hidden', aria);
    });
    document.querySelectorAll('[data-ms365-frontend-it-only], [data-sa-it-only]').forEach(function (el) {
        if (el.hidden !== hide) el.hidden = hide;
    });
    if (typeof document !== 'undefined' && document.documentElement) {
        document.documentElement.toggleAttribute('data-frontend-planner-it', next);
        // Gleiches Signal wie Dashboard-IT-Shell – CSS blendet Organigramm/Stammdaten aus
        document.documentElement.toggleAttribute('data-dash-it-shell', next);
    }
}

export async function refreshFrontendPlannerChromeAudience() {
    if (typeof document === 'undefined' || !isToolChromePage()) return;

    let loggedIn = false;
    try {
        loggedIn =
            typeof window.ms365AuthIsLoggedIn === 'function' && window.ms365AuthIsLoggedIn();
    } catch {
        loggedIn = false;
    }
    if (!loggedIn) {
        // Während MSAL noch startet: IT-Chrome nicht zurücksetzen (sonst FOUC-Flash).
        applyFrontendPlannerItChrome(shouldShowItAppChromeSync());
        return;
    }

    try {
        const cached = readCachedPersonasSync();
        if (cached) {
            applyFrontendPlannerItChrome(showItAppChrome(cached));
        } else {
            applyFrontendPlannerItChrome(shouldShowItAppChromeSync());
        }
    } catch {
        applyFrontendPlannerItChrome(shouldShowItAppChromeSync());
    }

    try {
        const personas = await getDashboardPersonas({ force: false });
        applyFrontendPlannerItChrome(showItAppChrome(personas));
    } catch {
        applyFrontendPlannerItChrome(shouldShowItAppChromeSync());
    }
}

/** Von msal-auth-ui nach jedem Header-Rebuild aufrufen. */
export function syncFrontendPlannerHeaderChromeNow() {
    if (!isToolChromePage()) return;
    applyFrontendPlannerItChrome(shouldShowItAppChromeSync());
}

if (typeof window !== 'undefined') {
    window.ms365SyncFrontendPlannerHeaderChrome = syncFrontendPlannerHeaderChromeNow;
}

export function bootFrontendPlannerChromePolicy() {
    if (typeof window === 'undefined' || window.__ms365FrontendPlannerChromeBoot) return;
    window.__ms365FrontendPlannerChromeBoot = true;

    window.ms365SyncFrontendPlannerHeaderChrome = syncFrontendPlannerHeaderChromeNow;

    const run = function () {
        refreshFrontendPlannerChromeAudience();
    };

    // Portal-Schale (b5): kompakte Kopfzeile, kein IT-Flash
    if (typeof document !== 'undefined' && document.body && isFrontendPlannerPage()) {
        document.body.classList.add('ms365-portal-shell');
        document.documentElement.setAttribute('data-ms365-portal-shell', '1');
    }

    // Portal-first nur wenn wir nicht schon sicher im IT-Bereich sind
    // (sonst Flash von Portal-/Alt-UI bei jedem Gruppenwechsel in der IT-Nav).
    if (isToolChromePage()) applyFrontendPlannerItChrome(shouldShowItAppChromeSync());

    run();
    window.addEventListener('ms365-auth-widget-ready', run);
    window.addEventListener('ms365-auth-state-changed', function () {
        run();
        import('./dashboard-persona-session.js')
            .then(function (m) {
                if (m && typeof m.refreshDashboardPersonaSession === 'function') {
                    return m.refreshDashboardPersonaSession({ force: true });
                }
            })
            .then(run)
            .catch(function () {
                run();
            });
    });
    window.addEventListener('ms365-dashboard-persona-ready', run);
    if (typeof document !== 'undefined') {
        document.addEventListener('DOMContentLoaded', run);
    }
}

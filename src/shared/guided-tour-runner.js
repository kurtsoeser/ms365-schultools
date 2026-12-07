/**
 * Guided Tours starten, Hilfe-Menü füllen, ?guide= Deeplink, First-Run Schüler.
 */
import {
    audienceMatches,
    detectGuidedTourPageId,
    guideIdFromReleaseNote,
    isGuidedTourCompleted,
    normalizeAudienceList,
    patchGuidedTourState,
    readGuideQueryId,
    readGuidedTourState,
    resetGuidedTourState,
    shouldAutoStartGuidedTour,
    shouldListGuidedTourInMenu,
    viewerFromPersonas
} from './guided-tour-logic.js';
import { GUIDED_TOURS, getGuidedTourById, hasGuidedTour } from './guided-tour-registry.js';
import { startSpotlightTour } from './product-tour.js';

const HELP_SECTION_ID = 'ms365GuidedTourHelpSection';
let activeHandle = null;
let mounted = false;
let lastViewer = /** @type {import('./guided-tour-logic.js').GuidedTourAudience|null} */ (null);

function store() {
    try {
        return window.localStorage;
    } catch {
        return null;
    }
}

function currentPageId() {
    try {
        return detectGuidedTourPageId(location.pathname || '', location.href || '');
    } catch {
        return 'other';
    }
}

function readCachedPersonas() {
    try {
        const api = window.ms365DashboardAudience;
        if (api && typeof api.getPersonas === 'function') return api.getPersonas();
    } catch {
        /* ignore */
    }
    return null;
}

async function resolvePersonas() {
    const cached = readCachedPersonas();
    if (cached && typeof cached === 'object') return cached;
    try {
        const mod = await import('./dashboard-persona-session.js');
        if (mod && typeof mod.getDashboardPersonas === 'function') {
            return await mod.getDashboardPersonas({ force: false });
        }
    } catch {
        /* ignore */
    }
    return null;
}

async function resolveViewer() {
    const personas = await resolvePersonas();
    const viewer = viewerFromPersonas(personas || {});
    lastViewer = viewer;
    return { viewer, personas };
}

function closeOpenOverlays() {
    try {
        document.getElementById('ms365OnboardingOverlay')?.remove();
        document.getElementById('ms365ProductTourRoot')?.remove();
        document.documentElement.classList.remove('ms365-product-tour-active');
    } catch {
        /* ignore */
    }
    if (activeHandle && typeof activeHandle.close === 'function') {
        try {
            activeHandle.close();
        } catch {
            /* ignore */
        }
    }
    activeHandle = null;
}

function tourHref(tour) {
    const href = String((tour && tour.href) || '').trim();
    if (!href) return '';
    try {
        const inTools = /\/tools\//i.test(location.pathname || '');
        if (href.startsWith('tools/') && inTools) return '../' + href;
        if (href.startsWith('index.html') && inTools) return '../' + href;
        return href;
    } catch {
        return href;
    }
}

/**
 * @param {string} id
 * @param {{ force?: boolean, reason?: string }} [opts]
 */
export async function startGuidedTour(id, opts) {
    const tour = getGuidedTourById(id);
    if (!tour) return { ok: false, reason: 'missing' };

    const force = !!(opts && opts.force);
    const { viewer } = await resolveViewer();
    const pageId = currentPageId();
    const audiences = normalizeAudienceList(tour.audience);

    if (
        !force &&
        viewer &&
        !audienceMatches(audiences, viewer) &&
        !audiences.includes('all')
    ) {
        return { ok: false, reason: 'audience' };
    }

    const pages = tour.pages;
    if (
        !force &&
        pages &&
        pages !== '*' &&
        Array.isArray(pages) &&
        pages.length &&
        !pages.includes(pageId) &&
        !pages.includes('*')
    ) {
        const href = tourHref(tour);
        if (href) {
            try {
                location.assign(href);
                return { ok: true, reason: 'redirect' };
            } catch {
                /* ignore */
            }
        }
        return { ok: false, reason: 'page' };
    }

    let steps = [];
    try {
        steps = typeof tour.buildSteps === 'function' ? tour.buildSteps() || [] : [];
    } catch {
        steps = [];
    }
    if (!steps.length) return { ok: false, reason: 'empty' };

    closeOpenOverlays();
    patchGuidedTourState(store(), tour.storageKey, { phase: 'running', step: 0 });

    activeHandle = startSpotlightTour(steps, {
        skipLabel: 'Tour beenden',
        onComplete: (reason) => {
            activeHandle = null;
            const phase = reason === 'skipped' ? 'skipped' : 'done';
            patchGuidedTourState(store(), tour.storageKey, {
                phase,
                step: Math.max(0, steps.length - 1)
            });
            try {
                window.dispatchEvent(
                    new CustomEvent('ms365-guided-tour-complete', {
                        detail: { id: tour.id, reason: phase }
                    })
                );
            } catch {
                /* ignore */
            }
            refreshHelpMenu();
        }
    });

    try {
        const url = new URL(location.href);
        if (url.searchParams.has('guide')) {
            url.searchParams.delete('guide');
            history.replaceState({}, '', url.pathname + url.search + url.hash);
        }
    } catch {
        /* ignore */
    }

    return { ok: true, reason: (opts && opts.reason) || 'start' };
}

/**
 * @param {{ viewer?: import('./guided-tour-logic.js').GuidedTourAudience|null, pageId?: string }} [ctx]
 */
export function listAvailableGuidedTours(ctx) {
    const pageId = (ctx && ctx.pageId) || currentPageId();
    const viewer = ctx && 'viewer' in ctx ? ctx.viewer : lastViewer;
    return GUIDED_TOURS.filter((t) =>
        shouldListGuidedTourInMenu(t, { viewer: viewer || null, pageId })
    );
}

function ensureHelpStyles() {
    if (document.getElementById('ms365GuidedTourHelpStyles')) return;
    const style = document.createElement('style');
    style.id = 'ms365GuidedTourHelpStyles';
    style.textContent =
        '.app-footer-help__menu .ms365-guide-help__label{display:block;margin:6px 10px 2px;padding:0;font-size:11px;font-weight:700;letter-spacing:.04em;text-transform:uppercase;color:var(--muted,#5c6578);}' +
        '.app-footer-help__menu .ms365-guide-help__btn{display:flex;align-items:center;gap:8px;width:100%;margin:0;padding:8px 10px;border:0;border-radius:8px;background:transparent;color:var(--heading,#1e2440);font:inherit;font-weight:600;font-size:14px;line-height:1.3;cursor:pointer;text-align:left;}' +
        '.app-footer-help__menu .ms365-guide-help__btn:hover{background:var(--soft,#f4f6fb);}' +
        '.app-footer-help__menu .ms365-guide-help__btn .bi{opacity:.8;}' +
        'html[data-theme="dark"] .app-footer-help__menu .ms365-guide-help__btn{color:var(--soft,#e8eaf4);}' +
        'html[data-theme="dark"] .app-footer-help__menu .ms365-guide-help__btn:hover{background:var(--surface-muted,#2a2e45);}' +
        '.ms365-guide-tool-btn{display:inline-flex;align-items:center;gap:6px;margin:0;padding:6px 10px;border-radius:8px;border:1px solid var(--border,rgba(50,50,93,.16));background:var(--card,#fff);color:inherit;font:inherit;font-weight:600;font-size:13px;cursor:pointer;}' +
        '.ms365-guide-tool-btn:hover{background:var(--soft,#f4f6fb);}';
    document.head.appendChild(style);
}

export function refreshHelpMenu() {
    ensureHelpStyles();
    const menu = document.getElementById('appFooterHelpMenu');
    if (!menu) return;

    let section = document.getElementById(HELP_SECTION_ID);
    if (section) section.remove();

    const tours = listAvailableGuidedTours({ viewer: lastViewer, pageId: currentPageId() });
    if (!tours.length) return;

    section = document.createElement('div');
    section.id = HELP_SECTION_ID;
    section.className = 'ms365-guide-help';

    const label = document.createElement('div');
    label.className = 'ms365-guide-help__label';
    label.textContent = 'Anleitungen';
    section.appendChild(label);

    for (const tour of tours) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'app-footer-help__item ms365-guide-help__btn';
        btn.setAttribute('role', 'menuitem');
        btn.dataset.guideId = tour.id;
        const state = readGuidedTourState(store(), tour.storageKey);
        const again = isGuidedTourCompleted(state.phase) ? ' erneut' : '';
        btn.innerHTML =
            '<i class="bi bi-signpost-2" aria-hidden="true"></i><span>' +
            escapeHtml(tour.shortLabel || tour.title) +
            again +
            '</span>';
        btn.title = tour.description || tour.title;
        btn.addEventListener('click', (ev) => {
            ev.preventDefault();
            startGuidedTour(tour.id, { force: true, reason: 'menu' });
        });
        section.appendChild(btn);
    }

    const sep = menu.querySelector('.app-footer-help__sep');
    const landing = menu.querySelector('.site-landing-link');
    const news = menu.querySelector('a[href*="neuigkeiten"]');
    const insertBefore = news || landing || sep || menu.firstChild;
    if (insertBefore) menu.insertBefore(section, insertBefore);
    else menu.appendChild(section);
}

function escapeHtml(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function mountToolHeaderButton() {
    const pageId = currentPageId();
    const tours = listAvailableGuidedTours({ viewer: lastViewer, pageId }).filter((t) => {
        const pages = t.pages;
        return pages === '*' || (Array.isArray(pages) && pages.includes(pageId));
    });
    if (!tours.length) return;

    const primary = tours[0];
    const row =
        document.querySelector('.header-help-row') ||
        document.querySelector('.fr-page-header .toolbar') ||
        document.querySelector('.header .toolbar');
    if (!row) return;
    if (row.querySelector('[data-ms365-guide-start]')) return;

    ensureHelpStyles();
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'ms365-guide-tool-btn';
    btn.dataset.ms365GuideStart = primary.id;
    btn.innerHTML =
        '<i class="bi bi-signpost-2" aria-hidden="true"></i><span>Anleitung</span>';
    btn.title = primary.title;
    btn.addEventListener('click', (ev) => {
        ev.preventDefault();
        startGuidedTour(primary.id, { force: true, reason: 'header' });
    });
    row.appendChild(btn);
}

async function maybeAutoStartFirstRun() {
    const { viewer } = await resolveViewer();
    if (viewer !== 'schueler') return;
    if (currentPageId() !== 'dashboard') return;

    const tour = getGuidedTourById('portal-schueler-einstieg');
    if (!tour) return;
    const state = readGuidedTourState(store(), tour.storageKey);
    if (
        !shouldAutoStartGuidedTour({
            trigger: 'first-run',
            phase: state.phase,
            eligible: true
        })
    ) {
        return;
    }

    // Kurz warten, bis Portal-Shell da ist
    window.setTimeout(() => {
        startGuidedTour(tour.id, { reason: 'first-run' });
    }, 700);
}

function handleQueryParam() {
    let params;
    try {
        params = new URLSearchParams(location.search || '');
    } catch {
        return;
    }
    const id = readGuideQueryId(params, hasGuidedTour);
    if (!id) return;
    window.setTimeout(() => {
        startGuidedTour(id, { force: true, reason: 'deeplink' });
    }, 500);
}

/**
 * Von Release-Notes-Inbox: Tour starten oder zur Seite navigieren.
 * @param {string} guideId
 */
export async function startGuidedTourFromReleaseNote(guideId) {
    const id = guideIdFromReleaseNote({ guideId }, hasGuidedTour);
    if (!id) return { ok: false, reason: 'missing' };
    return startGuidedTour(id, { force: true, reason: 'whats-new' });
}

/**
 * @param {{ page?: string }} [opts]
 */
export function mountGuidedTours(opts) {
    if (mounted) {
        refreshHelpMenu();
        return window.ms365GuidedTours;
    }
    mounted = true;
    ensureHelpStyles();

    const boot = async () => {
        await resolveViewer();
        refreshHelpMenu();
        mountToolHeaderButton();
        handleQueryParam();
        if (!(opts && opts.skipAuto)) maybeAutoStartFirstRun();
    };

    boot();

    window.addEventListener('ms365-dashboard-persona-ready', () => {
        resolveViewer().then(() => {
            refreshHelpMenu();
            mountToolHeaderButton();
            maybeAutoStartFirstRun();
        });
    });
    window.addEventListener('ms365-dash-app-only-changed', () => {
        resolveViewer().then(() => refreshHelpMenu());
    });

    // Footer wird oft verzögert injiziert
    let tries = 0;
    const timer = window.setInterval(() => {
        tries += 1;
        refreshHelpMenu();
        if (document.getElementById(HELP_SECTION_ID) || tries > 40) {
            window.clearInterval(timer);
        }
    }, 200);

    return window.ms365GuidedTours;
}

window.ms365GuidedTours = {
    start: startGuidedTour,
    startFromReleaseNote: startGuidedTourFromReleaseNote,
    list: listAvailableGuidedTours,
    get: getGuidedTourById,
    has: hasGuidedTour,
    reset: (id) => {
        const tour = getGuidedTourById(id);
        if (!tour) return null;
        return resetGuidedTourState(store(), tour.storageKey);
    },
    refreshHelpMenu,
    mount: mountGuidedTours
};

export { hasGuidedTour, getGuidedTourById, GUIDED_TOURS };

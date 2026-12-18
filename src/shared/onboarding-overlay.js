/**
 * Persistenter, einklappbarer Einrichtungs-Overlay für Schul-IT.
 */
import {
    blaupauseCountsFromSettings,
    evaluateBlaupauseReadyChecks,
    verifyBlaupauseFromCounts
} from './playbook-blaupause-ready.js';
import { loadPlaybookState, savePlaybookState } from './playbook-store.js';

const STORAGE_KEY = 'ms365-onboarding-overlay-open-v2';
const PLAYBOOK_STORAGE_KEY = 'ms365-playbook-daten-import-verknuepfen-v3';
const STEP_IDS = ['profile', 'consent', 'sharepoint', 'source', 'import', 'check', 'finish'];

/**
 * Text der zugeklappten Overlay-Pille (done/total).
 * @param {number} done
 * @param {number} [total]
 */
export function formatOnboardingCollapsedPill(done, total) {
    const n = Math.max(0, Number(done) || 0);
    const max = Math.max(1, Number(total) || STEP_IDS.length);
    return 'Einrichtung · ' + n + '/' + max;
}

const STEPS = [
    {
        id: 'profile',
        number: 1,
        label: 'Schulprofil',
        detail: 'Name, Domain, Schuljahr',
        href: 'tenant.html#profile'
    },
    {
        id: 'consent',
        number: 2,
        label: 'App freigeben',
        detail: 'Org-Zustimmung Portal + IT',
        href: 'tools/playbook-daten-import-verknuepfen.html#consent'
    },
    {
        id: 'sharepoint',
        number: 3,
        label: 'SharePoint-Seite',
        detail: 'Anlegen oder auswählen',
        href: 'tenant.html#spo-planer'
    },
    {
        id: 'source',
        number: 4,
        label: 'Datenquelle',
        detail: 'WebUntis, Sokrates oder M365',
        href: 'tools/stammdaten-quelle-waehlen.html'
    },
    {
        id: 'import',
        number: 5,
        label: 'Import prüfen',
        detail: 'Lehrkräfte, Schüler, Eltern',
        href: 'tools/webuntis-stammdaten-import.html?from=einrichtung'
    },
    {
        id: 'check',
        number: 6,
        label: 'Daten & Gruppen',
        detail: 'Klassen und Verknüpfungen',
        href: 'tenant.html#klassen'
    },
    {
        id: 'finish',
        number: 7,
        label: 'Listen & Sicherung',
        detail: 'Prüfen und abschließen',
        href: 'tools/stammdaten-uebergabe.html#setup'
    }
];

function resolveRootHref(file) {
    const name = String(file || '').replace(/^\//, '');
    const path = String(location.pathname || '').replace(/\\/g, '/');
    const inTools = /\/tools\//i.test(path);
    if (inTools) return '../' + name;
    return name;
}

export function isOnboardingOverlayPage(pathname) {
    const path = String(pathname || '').replace(/\\/g, '/');
    if (/\/(?:welcome|admin|landing)\.html(?:\?|#|$)/i.test(path) || /\/landing\//i.test(path)) {
        return false;
    }
    if (/\/tenant\.html(?:\?|#|$)/i.test(path)) return false;
    if (/playbook-daten-import-verknuepfen\.html/i.test(path)) return false;
    return true;
}

function isOverlayContext() {
    const path = String(location.pathname || '').replace(/\\/g, '/');
    if (!isOnboardingOverlayPage(path)) return false;
    try {
        if (sessionStorage.getItem('ms365-it-workspace-v1') === '1') return true;
        if (typeof window.ms365DashboardLayoutMode !== 'undefined') return false;
    } catch {
        /* ignore */
    }
    try {
        const key = 'ms365-dashboard-it-preview-v1';
        for (let i = 0; i < localStorage.length; i++) {
            const k = localStorage.key(i);
            if (!k || k.indexOf(key) !== 0) continue;
            const v = String(localStorage.getItem(k) || '').trim().toLowerCase();
            if (v === 'full' || v === 'it') return true;
        }
    } catch {
        /* ignore */
    }
    return false;
}

function loadSettings() {
    try {
        if (typeof window.ms365TenantSettingsLoad === 'function') {
            return window.ms365TenantSettingsLoad();
        }
    } catch {
        /* ignore */
    }
    return null;
}

function currentStep() {
    const path = String(location.pathname || '').replace(/\\/g, '/').toLowerCase();
    const hash = String(location.hash || '').toLowerCase();
    if (/tenant\.html$/.test(path)) {
        if (/spo-planer|spo-lists|sharepoint|tool-site/.test(hash)) return 'sharepoint';
        if (/email/.test(hash)) return 'profile';
        if (/klassen|lehrer|schueler|verwaltung|sammel/.test(hash)) return 'check';
        return 'profile';
    }
    if (/sharepoint-intranet-hub|sharepoint-liste/.test(path)) return 'sharepoint';
    if (/stammdaten-quelle-waehlen/.test(path)) return 'source';
    if (/webuntis-stammdaten-import/.test(path)) return 'import';
    if (/stammdaten-uebergabe|sharepoint-liste-stammdaten/.test(path)) return 'finish';
    if (/jahrgangsgruppen|schueler-sammelgruppe|lehrer-sammelgruppe|verwaltung/.test(path)) return 'check';
    if (/playbook-daten-import-verknuepfen/.test(path)) {
        try {
            const state = loadPlaybookState(PLAYBOOK_STORAGE_KEY);
            const first = STEP_IDS.find(function (id) {
                return !state[id];
            });
            return first || 'finish';
        } catch {
            return 'profile';
        }
    }
    return 'profile';
}

function ensureStylesheet() {
    if (typeof document === 'undefined') return;
    const id = 'ms365-onboarding-overlay-css';
    if (document.getElementById(id)) return;
    const link = document.createElement('link');
    link.id = id;
    link.rel = 'stylesheet';
    link.href = resolveRootHref('src/shared/onboarding-overlay.css?v=4');
    document.head.appendChild(link);
}

export function shouldOpenOnboardingOverlay(preference) {
    return String(preference || '') === '1';
}

function readOpenPreference() {
    try {
        return shouldOpenOnboardingOverlay(localStorage.getItem(STORAGE_KEY));
    } catch {
        return false;
    }
}

function writeOpenPreference(open) {
    try {
        localStorage.setItem(STORAGE_KEY, open ? '1' : '0');
    } catch {
        /* ignore */
    }
}

function hrefForStep(step) {
    return resolveRootHref(STEPS.find(function (x) {
        return x.id === step;
    })?.href || 'tools/playbook-daten-import-verknuepfen.html');
}

function completeListHref() {
    return resolveRootHref('tools/playbook-daten-import-verknuepfen.html');
}

/**
 * Soft-Nav in der IT-Arbeitsfläche, sonst harter Seitenwechsel.
 * @param {string} href
 * @returns {boolean} true wenn Navigation ausgelöst wurde
 */
function navigateSetupHref(href) {
    let abs = String(href || '');
    try {
        abs = new URL(abs, location.href).href;
    } catch {
        /* abs bleibt relativ */
    }
    try {
        const soft =
            typeof window.ms365TrySoftItWorkspaceFrameNavigate === 'function'
                ? window.ms365TrySoftItWorkspaceFrameNavigate
                : null;
        if (soft && soft(abs)) return true;
    } catch {
        /* ignore */
    }
    try {
        if (window.parent && window.parent !== window) {
            const parentSoft = window.parent.ms365TrySoftItWorkspaceFrameNavigate;
            if (typeof parentSoft === 'function' && parentSoft(abs)) return true;
        }
    } catch {
        /* cross-origin parent */
    }
    try {
        location.assign(abs);
        return true;
    } catch {
        return false;
    }
}

function statusIcon(status) {
    if (status === 'ok') return 'bi-check-circle-fill';
    if (status === 'missing') return 'bi-exclamation-circle';
    if (status === 'warn') return 'bi-exclamation-circle';
    return 'bi-circle';
}

function statusLabel(status) {
    if (status === 'ok') return 'Erledigt';
    if (status === 'missing') return 'Noch offen';
    if (status === 'warn') return 'Prüfen';
    return 'Wird geprüft';
}

export function bootOnboardingOverlay() {
    if (typeof document === 'undefined' || !isOverlayContext()) return false;
    ensureStylesheet();

    let root = document.getElementById('ms365OnboardingOverlayPanel');
    if (!root) {
        root = document.createElement('aside');
        root.id = 'ms365OnboardingOverlayPanel';
        root.setAttribute('aria-label', 'Einrichtungsschritte');
        document.body.appendChild(root);
    }
    root.className = 'ms365-setup-overlay';

    let toggle = document.getElementById('ms365OnboardingOverlayToggle');
    if (!toggle) {
        toggle = document.createElement('button');
        toggle.id = 'ms365OnboardingOverlayToggle';
        toggle.type = 'button';
        toggle.className = 'ms365-onboarding-overlay__toggle';
        toggle.setAttribute('aria-controls', 'ms365OnboardingOverlayPanel');
        document.body.appendChild(toggle);
    }

    function refresh() {
        let ready = {};
        let counts = {};
        try {
            counts = blaupauseCountsFromSettings(loadSettings());
            ready = evaluateBlaupauseReadyChecks(counts);
        } catch {
            ready = {};
        }

        const state = loadPlaybookState(PLAYBOOK_STORAGE_KEY);
        let stateChanged = false;
        STEP_IDS.forEach(function (id) {
            const checked = ready[id]?.status === 'ok';
            if (!!state[id] !== checked) {
                state[id] = checked;
                stateChanged = true;
            }
        });
        if (stateChanged) savePlaybookState(PLAYBOOK_STORAGE_KEY, state, { notify: false });
        const done = STEP_IDS.filter(function (id) {
            return !!state[id];
        }).length;
        const activeId = currentStep();

        root.innerHTML =
            '<header class="ms365-onboarding-overlay__head">' +
            '<div>' +
            '<span class="ms365-onboarding-overlay__kicker">Erste Einrichtung</span>' +
            '<h2>Blaupause</h2>' +
            '</div>' +
            '<button type="button" class="ms365-onboarding-overlay__close" data-onboarding-close aria-label="Einrichtung ausblenden"><i class="bi bi-x-lg"></i></button>' +
            '</header>' +
            '<div class="ms365-onboarding-overlay__progress" aria-label="' +
            done +
            ' von ' +
            STEP_IDS.length +
            ' Schritten erledigt">' +
            '<span>' +
            done +
            ' von ' +
            STEP_IDS.length +
            '</span>' +
            '<div class="ms365-onboarding-overlay__bar"><span style="width:' +
            Math.round((done / STEP_IDS.length) * 100) +
            '%"></span></div>' +
            '</div>' +
            '<ol class="ms365-onboarding-overlay__steps">' +
            STEPS.map(function (step) {
                const result = ready[step.id] || { status: 'unknown', message: '' };
                const checked = !!state[step.id] || result.status === 'ok';
                const active = activeId === step.id;
                return (
                    '<li class="ms365-onboarding-overlay__step is-' +
                    result.status +
                    (active ? ' is-current' : '') +
                    (checked ? ' is-done' : '') +
                    '">' +
                    '<a href="' +
                    hrefForStep(step.id) +
                    '">' +
                    '<span class="ms365-onboarding-overlay__step-icon"><i class="bi ' +
                    (checked ? 'bi-check-circle-fill' : statusIcon(result.status)) +
                    '"></i></span>' +
                    '<span class="ms365-onboarding-overlay__step-copy">' +
                    '<strong>' +
                    step.number +
                    ' · ' +
                    step.label +
                    '</strong>' +
                    '<small>' +
                    (result.message || step.detail) +
                    '</small>' +
                    '</span>' +
                    '<span class="ms365-onboarding-overlay__step-status">' +
                    (checked ? 'Erledigt' : statusLabel(result.status)) +
                    '</span>' +
                    '</a>' +
                    '</li>'
                );
            }).join('') +
            '</ol>' +
            '<div class="ms365-onboarding-overlay__actions">' +
            '<button type="button" class="ms365-onboarding-overlay__check" data-onboarding-check><i class="bi bi-arrow-clockwise"></i>Status prüfen</button>' +
            '<a class="ms365-onboarding-overlay__open" data-onboarding-complete-list href="' +
            completeListHref() +
            '">Zur kompletten Liste</a>' +
            '</div>';

        root.querySelector('[data-onboarding-close]')?.addEventListener('click', function () {
            setOpen(false);
        });
        root.querySelector('[data-onboarding-complete-list]')?.addEventListener('click', function (ev) {
            ev.preventDefault();
            const href =
                this.getAttribute('href') || completeListHref();
            if (navigateSetupHref(href)) {
                setOpen(false);
            }
        });
        root.querySelectorAll('.ms365-onboarding-overlay__step > a[href]').forEach(function (a) {
            a.addEventListener('click', function (ev) {
                const href = a.getAttribute('href');
                if (!href) return;
                ev.preventDefault();
                navigateSetupHref(href);
            });
        });
        root.querySelector('[data-onboarding-check]')?.addEventListener('click', function () {
            refresh();
            verifyBlaupauseFromCounts(blaupauseCountsFromSettings(loadSettings()));
            refresh();
            const readyState = loadPlaybookState(PLAYBOOK_STORAGE_KEY);
            const done = STEP_IDS.filter(function (id) {
                return !!readyState[id];
            }).length;
            if (typeof window.ms365ToastOrAlert === 'function') {
                window.ms365ToastOrAlert(
                    'Status geprüft: ' + done + ' von ' + STEP_IDS.length + ' Schritten erledigt.',
                    {
                        kind: done === STEP_IDS.length ? 'success' : 'info'
                    }
                );
            }
        });
    }

    function setOpen(open) {
        writeOpenPreference(open);
        root.hidden = !open;
        root.inert = !open;
        root.classList.toggle('is-open', open);
        root.setAttribute('aria-hidden', open ? 'false' : 'true');
        toggle.classList.toggle('is-open', open);
        toggle.setAttribute('aria-expanded', open ? 'true' : 'false');
        toggle.innerHTML = open
            ? '<i class="bi bi-x-lg"></i><span>Einrichtung ausblenden</span>'
            : '<i class="bi bi-signpost-2"></i><span>' +
              (() => {
                  const state = loadPlaybookState(PLAYBOOK_STORAGE_KEY);
                  const n = STEP_IDS.filter(function (id) {
                      return !!state[id];
                  }).length;
                  return formatOnboardingCollapsedPill(n, STEP_IDS.length);
              })() +
              '</span>';
    }

    // Mobil: Pille in den Inhalt (nach dem Header), statt fix Inhalt zu
    // überlagern. Panel bleibt als Sheet über der Bottom-Nav.
    try {
        if (window.matchMedia && window.matchMedia('(max-width: 767px)').matches) {
            const host =
                document.querySelector('.container.page-card, .container') || document.body;
            const header = host.querySelector(':scope > .header, :scope > header');
            toggle.classList.add('is-inline');
            if (header && header.nextSibling) host.insertBefore(toggle, header.nextSibling);
            else host.insertBefore(toggle, host.firstChild);
        }
    } catch {
        /* fixed Fallback */
    }

    toggle.onclick = function () {
        setOpen(!root.classList.contains('is-open'));
    };
    window.addEventListener('ms365-app-local-data-changed', refresh);
    window.addEventListener('storage', function (event) {
        if (
            event &&
            (
                event.key === 'ms365-schooltool-data-v2' ||
                event.key === 'ms365-stammdaten-it-library-v1' ||
                event.key === 'ms365-stammdaten-spo-sync-v1' ||
                event.key === 'ms365-playbook-daten-import-verknuepfen-v3'
            )
        ) {
            refresh();
        }
    });
    window.addEventListener('hashchange', refresh);

    refresh();
    setOpen(readOpenPreference());
    return true;
}

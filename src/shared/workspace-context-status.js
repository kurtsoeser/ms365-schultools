import { readItShellChoice } from './dashboard-layout-mode.js';
import {
    exitStudentPreview,
    resolveItSetupHrefForAppHref,
    resolvePortalSwitchTarget,
    setupLabelForAppHref
} from './portal-app-link.js';
import { matchSchoolAppFromPath } from './app-role-chrome.js';

const CSS_ID = 'ms365-workspace-context-status-css';

export function ensureWorkspaceContextStatusStylesheet() {
    if (typeof document === 'undefined' || document.getElementById(CSS_ID)) return;
    const inTools = /\/tools\//i.test(String(location.pathname || ''));
    const link = document.createElement('link');
    link.id = CSS_ID;
    link.rel = 'stylesheet';
    link.href = (inTools ? '../' : '') + 'src/shared/workspace-context-status.css?v=1';
    document.head.appendChild(link);
}

function getModeLabel() {
    const choice = readItShellChoice();
    if (choice === 'full') return 'IT';
    if (choice === 'schueler') return 'Schüler-Vorschau';
    return 'Portal';
}

function getRoleLabel() {
    try {
        const last = window.__ms365AppRoleLast;
        if (last && typeof last.roleLabel === 'string' && last.roleLabel.trim()) {
            if (last.roleLabel === 'Rolle wird bestimmt' || last.roleLabel === 'Konto wird gelesen') {
                return '';
            }
            return last.roleLabel.trim();
        }
    } catch {
        /* ignore */
    }
    if (getModeLabel() === 'IT') return 'Schul-IT';
    return '';
}

function getRoleSourceLabel() {
    try {
        const last = window.__ms365AppRoleLast;
        if (last && typeof last.sourceLabel === 'string' && last.sourceLabel.trim()) {
            return last.sourceLabel.trim();
        }
    } catch {
        /* ignore */
    }
    return '';
}

function currentLeaf() {
    try {
        const path = String(location.pathname || '').replace(/\\/g, '/');
        return path.split('/').filter(Boolean).pop() || '';
    } catch {
        return '';
    }
}

function getViewLabel() {
    const setupLabel = setupLabelForAppHref(location.pathname);
    if (setupLabel) return setupLabel;
    const app = matchSchoolAppFromPath(location.pathname);
    if (app) return app.title || 'Schul-App';
    const indicator = document.querySelector('.header-tool-indicator__name');
    if (indicator) return String(indicator.textContent || '').replace(/\s+/g, ' ').trim();
    if (/\/index\.html$/i.test(location.pathname) || /\/$/.test(location.pathname)) return 'Übersicht';
    return '';
}

function getViewKind() {
    const setupHref = resolveItSetupHrefForAppHref(location.pathname);
    if (setupHref) return 'app';
    const leaf = currentLeaf().toLowerCase();
    const setupNames = [
        'setup',
        'listen',
        'playbook',
        'srdp',
        'diplomarbeiten'
    ];
    if (setupNames.some((name) => leaf.includes(name))) return 'setup';
    const app = matchSchoolAppFromPath(location.pathname);
    if (app) return 'app';
    return 'page';
}

export function ensureWorkspaceContextStatus() {
    if (typeof document === 'undefined') return null;
    ensureWorkspaceContextStatusStylesheet();
    const header = document.getElementById('dashCompactHeader');
    if (!header) return null;

    let status = document.getElementById('ms365WorkspaceContextStatus');
    if (!status) {
        status = document.createElement('section');
        status.id = 'ms365WorkspaceContextStatus';
        status.className = 'workspace-context-status';
        status.setAttribute('aria-label', 'Aktiver Arbeitskontext');
        header.appendChild(status);
    }

    const mode = getModeLabel();
    const role = getRoleLabel();
    const roleSource = getRoleSourceLabel();
    const view = getViewLabel();
    const viewKind = getViewKind();

    status.innerHTML =
        '<div class="workspace-context-status__mode"></div>' +
        '<div class="workspace-context-status__role"></div>' +
        '<div class="workspace-context-status__view"></div>' +
        '<div class="workspace-context-status__preview"></div>' +
        '<div class="workspace-context-status__action"></div>';

    const modeEl = status.querySelector('.workspace-context-status__mode');
    const roleEl = status.querySelector('.workspace-context-status__role');
    const viewEl = status.querySelector('.workspace-context-status__view');
    const previewEl = status.querySelector('.workspace-context-status__preview');
    const actionEl = status.querySelector('.workspace-context-status__action');

    if (modeEl) {
        modeEl.innerHTML =
            '<span class="workspace-context-status__label">Arbeitsmodus</span>' +
            '<strong class="workspace-context-status__value"></strong>';
        const value = modeEl.querySelector('.workspace-context-status__value');
        if (value) value.textContent = mode;
    }
    if (roleEl) {
        roleEl.hidden = !role;
        if (role) {
            roleEl.innerHTML =
                '<span class="workspace-context-status__label">App-Rolle</span>' +
                '<strong class="workspace-context-status__value"></strong>';
            const value = roleEl.querySelector('.workspace-context-status__value');
            if (value) value.textContent = roleSource ? role + ' · ' + roleSource : role;
        }
    }
    if (viewEl) {
        viewEl.hidden = !view;
        if (view) {
            viewEl.innerHTML =
                '<span class="workspace-context-status__label">Ansicht</span>' +
                '<strong class="workspace-context-status__value"></strong>';
            const value = viewEl.querySelector('.workspace-context-status__value');
            if (value) value.textContent = view;
        }

        if (previewEl) {
            if (mode === 'Schüler-Vorschau') {
                previewEl.hidden = false;
                previewEl.innerHTML =
                    '<strong>Schüler-Vorschau</strong>' +
                    '<span>Keine echte Schüleranmeldung</span>';
            } else {
                previewEl.hidden = true;
                previewEl.textContent = '';
            }
        }
    }

    if (actionEl) {
        actionEl.textContent = '';
        const setupHref = resolveItSetupHrefForAppHref(location.pathname);
        if (mode === 'Schüler-Vorschau') {
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'workspace-context-status__action-link';
            button.textContent = 'Zur normalen Ansicht';
            button.addEventListener('click', function () {
                exitStudentPreview();
            });
            actionEl.appendChild(button);
        } else if (mode === 'IT' && setupHref) {
            const button = document.createElement('a');
            button.className = 'workspace-context-status__action-link';
            button.href = setupHref;
            button.dataset.ms365OpenItSetup = '1';
            button.textContent = 'Zum Setup';
            actionEl.appendChild(button);
        } else if (setupHref && viewKind === 'app') {
            let canUseIt = false;
            try {
                const personas = window.__ms365DashboardPersonasLast;
                canUseIt = !!(personas && (
                    personas.isIt ||
                    personas.globalAdmin ||
                    personas.designatedSchoolIt ||
                    personas.operator
                ));
            } catch {
                canUseIt = false;
            }
            if (canUseIt) {
                const button = document.createElement('a');
                button.className = 'workspace-context-status__action-link';
                button.href = setupHref;
                button.dataset.ms365OpenItSetup = '1';
                button.textContent = 'Zum Setup';
                actionEl.appendChild(button);
            }
        } else if (viewKind === 'setup' && mode !== 'Schüler-Vorschau') {
            const target = resolvePortalSwitchTarget(location.href);
            if (target.action === 'navigate') {
                const button = document.createElement('a');
                button.className = 'workspace-context-status__action-link';
                button.href = target.href;
                button.dataset.ms365OpenPortalApp = '1';
                button.textContent = 'Zur Anwendung';
                actionEl.appendChild(button);
            }
        }
    }

    status.dataset.mode = mode;
    status.dataset.viewKind = viewKind;
    status.dataset.role = role;
    return status;
}

if (typeof window !== 'undefined') {
    ['ms365-it-shell-changed', 'ms365-auth-state-changed', 'ms365-auth-boot-settled', 'ms365-app-role-updated'].forEach(function (eventName) {
        window.addEventListener(eventName, function () {
            setTimeout(function () {
                ensureWorkspaceContextStatus();
            }, 0);
        });
    });
}

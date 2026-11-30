/**
 * Werkzeuginterne View-Navigation ohne zweite dauerhafte Sidebar.
 * Fachliche View-Attribute und State-Logik bleiben in der jeweiligen App.
 */

const TOOL_VIEW_NAV_CSS_ID = 'ms365-tool-view-navigation-css';
const TOOL_VIEW_NAV_CRITICAL_CSS_ID = 'ms365-tool-view-navigation-critical-css';
export const TOOL_VIEW_NAV_CSS_VERSION = 2;
const DEFAULT_OVERFLOW_SECTION_IDS = new Set(['auswertung', 'regeln', 'system']);

function escapeHtml(value) {
    return String(value ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function ensureStylesheet() {
    if (typeof document === 'undefined') return;
    const inTools = /\/tools\//i.test(String(location.pathname || ''));
    if (!document.getElementById(TOOL_VIEW_NAV_CRITICAL_CSS_ID)) {
        const style = document.createElement('style');
        style.id = TOOL_VIEW_NAV_CRITICAL_CSS_ID;
        style.textContent =
            '.tool-shell-single,' +
            'body.app-shell-chrome .tool-shell-single,' +
            'body.portal-workspace-shell .tool-shell-single,' +
            'body.it-workspace-shell .tool-shell-single{' +
            'grid-template-columns:minmax(0,1fr)!important;' +
            '}' +
            '.tool-shell-single>[class$="-main"]{' +
            'grid-column:1!important;width:100%;min-width:0;' +
            '}';
        document.head.appendChild(style);
    }
    if (!document.getElementById(TOOL_VIEW_NAV_CSS_ID)) {
        const link = document.createElement('link');
        link.id = TOOL_VIEW_NAV_CSS_ID;
        link.rel = 'stylesheet';
        link.href =
            (inTools ? '../' : '') +
            'src/shared/tool-view-navigation.css?v=' +
            TOOL_VIEW_NAV_CSS_VERSION;
        document.head.appendChild(link);
    }
}

/**
 * @param {Array<{ id?: string, label?: string, items?: any[] }>} sections
 * @param {{
 *   primaryActionIds?: string[],
 *   overflowSectionIds?: string[],
 *   overflowViewIds?: string[]
 * }} [opts]
 */
export function partitionToolViewNavigation(sections, opts) {
    const primaryActionIds = new Set((opts && opts.primaryActionIds) || []);
    const overflowSectionIds = new Set([
        ...DEFAULT_OVERFLOW_SECTION_IDS,
        ...((opts && opts.overflowSectionIds) || [])
    ]);
    const overflowViewIds = new Set((opts && opts.overflowViewIds) || []);
    const primary = [];
    const overflow = [];

    (Array.isArray(sections) ? sections : []).forEach((section) => {
        (section.items || []).forEach((view) => {
            if (!view || primaryActionIds.has(view.id)) return;
            if (overflowSectionIds.has(String(section.id || '')) || overflowViewIds.has(view.id)) {
                overflow.push(view);
            } else {
                primary.push(view);
            }
        });
    });
    return { primary, overflow };
}

function viewButton(view, activeView, dataViewAttribute, badge) {
    const active = activeView === view.id;
    return (
        `<button type="button" class="tool-view-nav__button${active ? ' is-active' : ''}" ` +
        `${dataViewAttribute}="${escapeHtml(view.id)}" data-tool-view-link ` +
        `${active ? 'aria-current="page"' : ''}>` +
        `<i class="bi ${escapeHtml(view.icon || 'bi-circle')}" aria-hidden="true"></i>` +
        `<span>${escapeHtml(view.label || view.id)}</span>` +
        (badge !== undefined && badge !== null && badge !== ''
            ? `<span class="tool-view-nav__badge">${escapeHtml(String(badge))}</span>`
            : '') +
        '</button>'
    );
}

/**
 * @param {{
 *   sections: Array<{ id?: string, label?: string, items?: any[] }>,
 *   activeView: string,
 *   dataViewAttribute: string,
 *   label: string,
 *   prefix: string,
 *   primaryActionIds?: string[],
 *   overflowSectionIds?: string[],
 *   overflowViewIds?: string[],
 *   badgeForView?: (view: any) => string|number|null
 * }} opts
 */
export function renderToolViewNavigation(opts) {
    ensureStylesheet();
    const parts = partitionToolViewNavigation(opts.sections, {
        primaryActionIds: opts.primaryActionIds,
        overflowSectionIds: opts.overflowSectionIds,
        overflowViewIds: opts.overflowViewIds
    });
    const overflowActive = parts.overflow.some((view) => view.id === opts.activeView);
    const menuId = String(opts.prefix || 'tool') + 'ViewMore';
    const badge = (view) =>
        opts.badgeForView && typeof opts.badgeForView === 'function'
            ? opts.badgeForView(view)
            : '';
    const primary = parts.primary
        .map((view) => viewButton(view, opts.activeView, opts.dataViewAttribute, badge(view)))
        .join('');
    const overflow = parts.overflow
        .map((view) => viewButton(view, opts.activeView, opts.dataViewAttribute, badge(view)))
        .join('');

    return `
        <nav class="tool-view-nav" aria-label="${escapeHtml(opts.label)}">
          <div class="tool-view-nav__primary">${primary}</div>
          ${
              overflow
                  ? `<div class="tool-view-nav__overflow-wrap">
                <button type="button" class="tool-view-nav__more${overflowActive ? ' is-active' : ''}" data-tool-view-more aria-expanded="false" aria-controls="${escapeHtml(menuId)}">
                  <i class="bi bi-three-dots" aria-hidden="true"></i><span>Weitere</span>
                </button>
                <div class="tool-view-nav__overflow" id="${escapeHtml(menuId)}" role="group" aria-label="Weitere Ansichten: ${escapeHtml(opts.label)}" hidden>${overflow}</div>
              </div>`
                  : ''
          }
        </nav>`;
}

/** @param {ParentNode|null} root */
export function bindToolViewNavigation(root) {
    if (!root || typeof document === 'undefined') return;
    if (root.__toolViewNavigationCleanup) root.__toolViewNavigationCleanup();
    const closeAll = () => {
        root.querySelectorAll('.tool-view-nav__overflow').forEach((menu) => {
            menu.hidden = true;
        });
        root.querySelectorAll('[data-tool-view-more]').forEach((button) => {
            button.setAttribute('aria-expanded', 'false');
        });
    };
    const onRootClick = (event) => {
        const target = event.target;
        if (!target || !target.closest) return;
        const button = target.closest('[data-tool-view-more]');
        if (button) {
            event.preventDefault();
            event.stopPropagation();
            const id = button.getAttribute('aria-controls');
            const menu = id && root.querySelector('#' + id);
            if (!menu) return;
            const open = menu.hidden;
            closeAll();
            menu.hidden = !open;
            button.setAttribute('aria-expanded', open ? 'true' : 'false');
            return;
        }
        if (target.closest('[data-tool-view-link]')) closeAll();
    };
    const onDocumentClick = (event) => {
        const target = event.target;
        if (!target || !target.closest) return;
        if (!target.closest('.tool-view-nav__overflow-wrap')) closeAll();
    };
    const onKeydown = (event) => {
        if (event.key !== 'Escape') return;
        const trigger = root.querySelector('[data-tool-view-more][aria-expanded="true"]');
        closeAll();
        if (trigger && typeof trigger.focus === 'function') trigger.focus();
    };
    root.addEventListener('click', onRootClick);
    document.addEventListener('click', onDocumentClick);
    document.addEventListener('keydown', onKeydown);
    root.__toolViewNavigationCleanup = () => {
        root.removeEventListener('click', onRootClick);
        document.removeEventListener('click', onDocumentClick);
        document.removeEventListener('keydown', onKeydown);
        delete root.__toolViewNavigationCleanup;
    };
}

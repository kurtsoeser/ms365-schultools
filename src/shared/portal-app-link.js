import { writeItPreviewChoice } from './dashboard-layout-mode.js';

/**
 * Wechselt von einer IT-Einrichtungsseite in die Portalansicht und öffnet
 * die zugehörige Endnutzer-App.
 * @param {string} href
 */
export function openPortalApplication(href) {
    const target = String(href || '').trim();
    if (!target) return;
    writeItPreviewChoice('preview-lehrer');
    try {
        window.dispatchEvent(
            new CustomEvent('ms365-it-shell-changed', {
                detail: { mode: 'preview-lehrer' }
            })
        );
    } catch {
        /* ignore */
    }
    window.location.href = target;
}

/**
 * Bindet Links mit data-ms365-open-portal-app an den bestehenden Portal/IT-Switcher.
 * @param {Document|HTMLElement} [root]
 */
export function bindPortalApplicationLinks(root) {
    if (typeof document === 'undefined') return;
    const scope = root || document;
    const marker = scope.documentElement || scope;
    if (marker.dataset && marker.dataset.portalAppLinkBound === '1') return;
    if (marker.dataset) marker.dataset.portalAppLinkBound = '1';

    scope.addEventListener('click', function (event) {
        if (event.defaultPrevented || event.button !== 0) return;
        if (event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
        const target = event.target && event.target.closest
            ? event.target.closest('[data-ms365-open-portal-app]')
            : null;
        if (!target || target.target === '_blank') return;
        event.preventDefault();
        event.stopPropagation();
        openPortalApplication(target.href || target.getAttribute('href') || '');
    });
}

import { readItShellChoice, writeItPreviewChoice } from './dashboard-layout-mode.js';
import { DASHBOARD_TOOL_LINKS } from './dashboard-audience-catalog.js';

/** @type {Record<string, string>} */
export const IT_SETUP_APP_TARGETS = {
    'sharepoint-liste-srdp.html': 'tools/srdp-anmeldung.html',
    'srdp-mail-setup.html': 'tools/srdp-anmeldung.html',
    'playbook-srdp.html': 'tools/srdp-anmeldung.html',
    'sharepoint-liste-schularbeiten.html': 'tools/schularbeiten-planer.html',
    'playbook-schularbeiten-planer.html': 'tools/schularbeiten-planer.html',
    'freistellung-setup.html': 'tools/freistellung-planer.html',
    'lehrer-freistellung-setup.html': 'tools/lehrer-freistellung-planer.html',
    'foerderkurse-setup.html': 'tools/foerderkurse-planer.html',
    'playbook-freistellungen.html': 'tools/freistellung-planer.html',
    'schulaktivitaeten-setup.html': 'tools/schulaktivitaeten-planer.html',
    'playbook-schulaktivitaeten.html': 'tools/schulaktivitaeten-planer.html',
    'elternsprechtag-bookings.html': 'tools/elternsprechtag.html',
    'playbook-elternsprechtag.html': 'tools/elternsprechtag.html',
    'sharepoint-liste-elternbrief.html': 'tools/elternbrief.html',
    'playbook-eltern.html': 'tools/elternbrief.html',
    'sharepoint-liste-einsammler.html': 'tools/einsammler.html',
    'playbook-einsammler.html': 'tools/einsammler.html',
    'sharepoint-liste-krankmeldung.html': 'tools/krankmeldung.html',
    'playbook-krankmeldung.html': 'tools/krankmeldung.html',
    'sharepoint-liste-schulaktivitaeten.html': 'tools/schulaktivitaeten-planer.html',
    'sharepoint-liste-projektwochen.html': 'tools/projektwochen.html',
    'sharepoint-liste-wahlfach.html': 'tools/wahlfach-zuteilung.html',
    'wahlfach-anmeldung.html': 'tools/wahlfach-anmeldung.html',
    'sharepoint-liste-raumplan.html': 'tools/raumplan.html',
    'sharepoint-liste-technik-meldungen.html': 'tools/technik-meldungen.html',
    'sharepoint-liste-aufgaben.html': 'tools/aufgaben.html',
    'sharepoint-liste-ausgaben.html': 'tools/ausgaben.html',
    'sharepoint-liste-kollegium-umfragen.html': 'tools/kollegium-umfragen.html'
};

/** @type {Record<string, string>} */
export const IT_APP_SETUP_TARGETS = {
    'tools/srdp-anmeldung.html': 'tools/sharepoint-liste-srdp.html',
    'tools/schularbeiten-planer.html': 'tools/sharepoint-liste-schularbeiten.html',
    'tools/freistellung-planer.html': 'tools/freistellung-setup.html',
    'tools/lehrer-freistellung-planer.html': 'tools/lehrer-freistellung-setup.html',
    'tools/foerderkurse-planer.html': 'tools/foerderkurse-setup.html',
    'tools/schulaktivitaeten-planer.html': 'tools/schulaktivitaeten-setup.html',
    'tools/elternsprechtag.html': 'tools/elternsprechtag-bookings.html',
    'tools/elternbrief.html': 'tools/sharepoint-liste-elternbrief.html',
    'tools/einsammler.html': 'tools/sharepoint-liste-einsammler.html',
    'tools/krankmeldung.html': 'tools/sharepoint-liste-krankmeldung.html',
    'tools/projektwochen.html': 'tools/sharepoint-liste-projektwochen.html',
    'tools/wahlfach-zuteilung.html': 'tools/sharepoint-liste-wahlfach.html',
    'tools/wahlfach-anmeldung.html': 'tools/sharepoint-liste-wahlfach.html',
    'tools/raumplan.html': 'tools/sharepoint-liste-raumplan.html',
    'tools/technik-meldungen.html': 'tools/sharepoint-liste-technik-meldungen.html',
    'tools/aufgaben.html': 'tools/sharepoint-liste-aufgaben.html',
    'tools/ausgaben.html': 'tools/sharepoint-liste-ausgaben.html',
    'tools/kollegium-umfragen.html': 'tools/sharepoint-liste-kollegium-umfragen.html'
};

/** @type {Record<string, string>} */
export const IT_APP_SETUP_LABELS = {
    'tools/srdp-anmeldung.html': 'Maturaanmeldung Setup',
    'tools/schularbeiten-planer.html': 'Schularbeiten Listen Setup',
    'tools/freistellung-planer.html': 'Freistellungen Setup',
    'tools/lehrer-freistellung-planer.html': 'Lehrer-Freistellungen Setup',
    'tools/foerderkurse-planer.html': 'Förderkurse Setup',
    'tools/schulaktivitaeten-planer.html': 'Schulaktivitäten Setup',
    'tools/elternsprechtag.html': 'Elternsprechtag Setup',
    'tools/elternbrief.html': 'Elternbrief Setup',
    'tools/einsammler.html': 'Einsammler Setup',
    'tools/krankmeldung.html': 'Krankmeldung Listen Setup',
    'tools/projektwochen.html': 'Projektwochen Listen Setup',
    'tools/wahlfach-zuteilung.html': 'Wahlfach Listen Setup',
    'tools/wahlfach-anmeldung.html': 'Wahlfach Listen Setup',
    'tools/raumplan.html': 'Raumplan Listen Setup',
    'tools/technik-meldungen.html': 'Technik-Meldungen Listen Setup',
    'tools/aufgaben.html': 'Aufgaben Listen Setup',
    'tools/ausgaben.html': 'Ausgaben Listen Setup',
    'tools/kollegium-umfragen.html': 'Kollegiumsumfragen Listen Setup'
};

export function setupLabelForAppHref(href) {
    const leaf = leafFromHref(href);
    if (!leaf) return '';
    return IT_APP_SETUP_LABELS['tools/' + leaf.toLowerCase()] || '';
}

function leafFromHref(href) {
    try {
        const u = new URL(String(href || ''), typeof location !== 'undefined' ? location.href : 'https://app.ms365.schule/');
        return (u.pathname || '').replace(/\\/g, '/').split('/').filter(Boolean).pop() || '';
    } catch {
        return String(href || '').replace(/\\/g, '/').split('/').filter(Boolean).pop() || '';
    }
}

/**
 * Ermittelt beim Wechsel IT → Portal, wohin die aktuelle Seite geführt werden soll.
 * Laufende App-Seiten bleiben auf sich selbst.
 * Bekannte IT-Seiten wechseln zur zugehörigen App.
 * Unbekannte IT-Seiten wechseln zur Portal-Startseite.
 *
 * @param {string} [href]
 * @returns {{ action: 'stay'|'navigate', href: string }}
 */
export function resolvePortalSwitchTarget(href) {
    const raw = String(href || (typeof location !== 'undefined' ? location.href : '') || '');
    const leaf = leafFromHref(raw);
    if (!leaf) return { action: 'navigate', href: 'index.html' };
    if (/^index\.html$/i.test(leaf)) return { action: 'stay', href: raw };

    // Stammdaten / IT-Backend: nie als Portal-App „stay“ – sonst bleibt der
    // Portal-Klick auf tenant.html hängen (DASHBOARD_TOOL_LINKS zeigt u. a. auf tenant.html#…).
    if (/^(tenant|dashboard-werkzeug-zugriff)\.html$/i.test(leaf)) {
        return { action: 'navigate', href: 'index.html' };
    }

    const setupTarget = IT_SETUP_APP_TARGETS[leaf.toLowerCase()];
    if (setupTarget) return { action: 'navigate', href: setupTarget };

    const lower = leaf.toLowerCase();
    for (const toolId of Object.keys(DASHBOARD_TOOL_LINKS)) {
        const link = String(DASHBOARD_TOOL_LINKS[toolId] || '');
        const linkLeaf = leafFromHref(link).toLowerCase();
        // Nur echte App-/Tool-Seiten (nicht IT-Backend-Hashes) als „bleiben“.
        if (!linkLeaf || /^(tenant|dashboard-werkzeug-zugriff|index)\.html$/i.test(linkLeaf)) {
            continue;
        }
        if (linkLeaf === lower) {
            return { action: 'stay', href: raw };
        }
    }

    return { action: 'navigate', href: 'index.html' };
}

/**
 * Liefert für eine laufende App die passende IT-Einrichtungsseite.
 * Damit bleibt die IT-Leiste auf dem Setup-Eintrag aktiv, ohne dass die App
 * selbst als Duplikat in der IT-Navigation geführt wird.
 * @param {string} [href]
 * @returns {string}
 */
export function resolveItSetupHrefForAppHref(href) {
    const leaf = leafFromHref(href);
    if (!leaf) return '';
    const key = 'tools/' + leaf.toLowerCase();
    return IT_APP_SETUP_TARGETS[key] || '';
}

function resolveRelativePortalHref(href) {
    const raw = String(href || '').trim();
    if (!raw) return '';
    if (/^https?:\/\//i.test(raw)) return raw;
    if (typeof location !== 'undefined' && /\/tools\//i.test(location.pathname || '/')) {
        if (/^tools\/[^/]+\.html/i.test(raw)) return '../' + raw;
        if (/^index\.html/i.test(raw)) return '../index.html';
    }
    return raw;
}

/**
 * Wechselt von einer IT-Einrichtungsseite in die Portalansicht und öffnet
 * die zugehörige Endnutzer-App.
 * @param {string} href
 */
export function openPortalApplication(href) {
    const target = String(href || '').trim();
    if (!target) return;
    const resolved = resolveRelativePortalHref(target);
    const mode = readItShellChoice() === 'schueler' ? 'preview-schueler' : 'preview-lehrer';
    writeItPreviewChoice(mode);
    try {
        window.dispatchEvent(
            new CustomEvent('ms365-it-shell-changed', {
                detail: { mode: 'preview-lehrer' }
            })
        );
    } catch {
        /* ignore */
    }
    window.location.href = resolved;
}

export function exitStudentPreview() {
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
}

export function openItSetup(href) {
    const target = String(href || '').trim();
    if (!target) return;
    const resolved = resolveRelativePortalHref(target);
    writeItPreviewChoice('full');
    try {
        window.dispatchEvent(
            new CustomEvent('ms365-it-shell-changed', {
                detail: { mode: 'full' }
            })
        );
    } catch {
        /* ignore */
    }
    window.location.href = resolved;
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
        const portalTarget = event.target && event.target.closest
            ? event.target.closest('[data-ms365-open-portal-app]')
            : null;
        const setupTarget = event.target && event.target.closest
            ? event.target.closest('[data-ms365-open-it-setup]')
            : null;
        if ((!portalTarget && !setupTarget) || (portalTarget && portalTarget.target === '_blank') || (setupTarget && setupTarget.target === '_blank')) return;
        event.preventDefault();
        event.stopPropagation();
        if (setupTarget) {
            openItSetup(setupTarget.href || setupTarget.getAttribute('href') || '');
        } else {
            openPortalApplication(portalTarget.href || portalTarget.getAttribute('href') || '');
        }
    });
}

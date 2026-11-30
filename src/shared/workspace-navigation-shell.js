/**
 * Gemeinsame linke Navigation für Portal- und IT-Arbeitsflächen.
 * Die fachlichen Bäume und Routen bleiben bei den jeweiligen Shells.
 */

export const WORKSPACE_DRAWER_BREAKPOINT = 900;
const WORKSPACE_NAVIGATION_CSS_ID = 'ms365-workspace-navigation-shell-css';

/**
 * @param {boolean} inTools
 */
export function ensureWorkspaceNavigationStylesheet(inTools) {
    if (typeof document === 'undefined') return;
    if (document.getElementById(WORKSPACE_NAVIGATION_CSS_ID)) return;
    const link = document.createElement('link');
    link.id = WORKSPACE_NAVIGATION_CSS_ID;
    link.rel = 'stylesheet';
    link.href =
        (inTools ? '../' : '') + 'src/shared/workspace-navigation-shell.css?v=1';
    document.head.appendChild(link);
}

/** @param {number} width */
export function shouldUseWorkspaceDrawer(width) {
    return Number(width) <= WORKSPACE_DRAWER_BREAKPOINT;
}

/**
 * @param {string} prefix
 */
export function workspaceNavigationClassNames(prefix) {
    const p = String(prefix || 'workspace').trim();
    return {
        rail: p + '__rail',
        brand: p + '__brand',
        home: p + '__home',
        nav: p + '__nav'
    };
}

/**
 * @param {{
 *   prefix: string,
 *   id: string,
 *   navId: string,
 *   ariaLabel: string,
 *   navAriaLabel: string,
 *   homeHref: string,
 *   homeLabel: string,
 *   homeIcon?: string
 * }} opts
 */
export function createWorkspaceNavigationRail(opts) {
    const names = workspaceNavigationClassNames(opts.prefix);
    const rail = document.createElement('aside');
    rail.id = opts.id;
    rail.className = 'workspace-navigation ' + names.rail;
    rail.setAttribute('aria-label', opts.ariaLabel);

    const brand = document.createElement('div');
    brand.className = 'workspace-navigation__brand ' + names.brand;

    const home = document.createElement('a');
    home.className = 'workspace-navigation__home ' + names.home;
    home.href = opts.homeHref;
    const homeIcon = document.createElement('i');
    homeIcon.className = opts.homeIcon || 'bi bi-grid-1x2';
    homeIcon.setAttribute('aria-hidden', 'true');
    const homeLabel = document.createElement('span');
    homeLabel.textContent = opts.homeLabel;
    home.appendChild(homeIcon);
    home.appendChild(homeLabel);
    brand.appendChild(home);

    const nav = document.createElement('nav');
    nav.id = opts.navId;
    nav.className = 'workspace-navigation__nav ' + names.nav;
    nav.setAttribute('aria-label', opts.navAriaLabel);

    rail.appendChild(brand);
    rail.appendChild(nav);
    return { rail, brand, home, nav };
}

/** @type {WeakMap<HTMLElement, () => void>} */
const drawerCleanups = new WeakMap();

/**
 * Verwandelt dieselbe Leiste auf schmalen Viewports in einen zugänglichen Drawer.
 * @param {HTMLElement} rail
 * @param {{
 *   label?: string,
 *   closeOnSelector?: string,
 *   breakpoint?: number
 * }} [opts]
 * @returns {() => void}
 */
export function mountWorkspaceNavigationDrawer(rail, opts) {
    if (!rail || typeof document === 'undefined' || typeof window === 'undefined') {
        return function () {};
    }
    const previous = drawerCleanups.get(rail);
    if (previous) previous();

    const label = (opts && opts.label) || 'Navigation';
    const breakpoint = Number((opts && opts.breakpoint) || WORKSPACE_DRAWER_BREAKPOINT);
    const closeOnSelector = (opts && opts.closeOnSelector) || '';
    const toggle = document.createElement('button');
    toggle.type = 'button';
    toggle.className = 'workspace-navigation__toggle';
    toggle.setAttribute('aria-controls', rail.id);
    toggle.setAttribute('aria-expanded', 'false');
    toggle.innerHTML =
        '<i class="bi bi-list" aria-hidden="true"></i><span class="workspace-navigation__toggle-label"></span>';
    const toggleLabel = toggle.querySelector('.workspace-navigation__toggle-label');
    if (toggleLabel) toggleLabel.textContent = label + ' öffnen';

    const backdrop = document.createElement('button');
    backdrop.type = 'button';
    backdrop.className = 'workspace-navigation__backdrop';
    backdrop.tabIndex = -1;
    backdrop.setAttribute('aria-label', label + ' schließen');
    backdrop.hidden = true;

    const close = document.createElement('button');
    close.type = 'button';
    close.className = 'workspace-navigation__close';
    close.setAttribute('aria-label', label + ' schließen');
    close.innerHTML = '<i class="bi bi-x-lg" aria-hidden="true"></i>';
    const brand = rail.querySelector('.workspace-navigation__brand');
    if (brand) brand.appendChild(close);
    else rail.insertBefore(close, rail.firstChild);

    document.body.insertBefore(toggle, document.body.firstChild);
    document.body.insertBefore(backdrop, toggle.nextSibling);

    const media =
        typeof window.matchMedia === 'function'
            ? window.matchMedia('(max-width: ' + breakpoint + 'px)')
            : null;
    let lastFocused = null;
    let open = false;

    const isMobile = () =>
        media ? media.matches : shouldUseWorkspaceDrawer(window.innerWidth || breakpoint + 1);

    function focusableElements() {
        return Array.from(
            rail.querySelectorAll(
                'a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])'
            )
        ).filter((element) => !element.hidden && element.getAttribute('aria-hidden') !== 'true');
    }

    function closeDrawer(restoreFocus) {
        if (!open) return;
        open = false;
        rail.classList.remove('is-open');
        backdrop.hidden = true;
        toggle.setAttribute('aria-expanded', 'false');
        rail.removeAttribute('aria-modal');
        rail.removeAttribute('role');
        document.body.classList.remove('workspace-navigation-drawer-open');
        if (restoreFocus && lastFocused && typeof lastFocused.focus === 'function') {
            lastFocused.focus();
        }
    }

    function openDrawer() {
        if (!isMobile() || open) return;
        open = true;
        lastFocused = document.activeElement;
        rail.classList.add('is-open');
        backdrop.hidden = false;
        toggle.setAttribute('aria-expanded', 'true');
        rail.setAttribute('role', 'dialog');
        rail.setAttribute('aria-modal', 'true');
        document.body.classList.add('workspace-navigation-drawer-open');
        close.focus();
    }

    function syncMode() {
        const mobile = isMobile();
        toggle.hidden = !mobile;
        close.hidden = !mobile;
        if (!mobile) closeDrawer(false);
        rail.classList.toggle('is-drawer', mobile);
        rail.classList.toggle('is-open', mobile && open);
    }

    function onKeydown(event) {
        if (!open) return;
        if (event.key === 'Escape') {
            event.preventDefault();
            closeDrawer(true);
            return;
        }
        if (event.key !== 'Tab') return;
        const focusable = focusableElements();
        if (!focusable.length) return;
        const first = focusable[0];
        const last = focusable[focusable.length - 1];
        if (event.shiftKey && document.activeElement === first) {
            event.preventDefault();
            last.focus();
        } else if (!event.shiftKey && document.activeElement === last) {
            event.preventDefault();
            first.focus();
        }
    }

    function onNavClick(event) {
        if (!open || !closeOnSelector) return;
        const target = event.target && event.target.closest
            ? event.target.closest(closeOnSelector)
            : null;
        if (target) closeDrawer(false);
    }

    toggle.addEventListener('click', () => (open ? closeDrawer(true) : openDrawer()));
    backdrop.addEventListener('click', () => closeDrawer(true));
    close.addEventListener('click', () => closeDrawer(true));
    document.addEventListener('keydown', onKeydown);
    rail.addEventListener('click', onNavClick);
    if (media && typeof media.addEventListener === 'function') {
        media.addEventListener('change', syncMode);
    } else if (typeof window.addEventListener === 'function') {
        window.addEventListener('resize', syncMode);
    }
    syncMode();

    const cleanup = function () {
        toggle.remove();
        backdrop.remove();
        close.remove();
        document.removeEventListener('keydown', onKeydown);
        rail.removeEventListener('click', onNavClick);
        if (media && typeof media.removeEventListener === 'function') {
            media.removeEventListener('change', syncMode);
        } else if (typeof window.removeEventListener === 'function') {
            window.removeEventListener('resize', syncMode);
        }
        rail.classList.remove('is-drawer', 'is-open');
        rail.removeAttribute('aria-modal');
        rail.removeAttribute('role');
        document.body.classList.remove('workspace-navigation-drawer-open');
        drawerCleanups.delete(rail);
    };
    drawerCleanups.set(rail, cleanup);
    return cleanup;
}

/** @param {HTMLElement|null} rail */
export function unmountWorkspaceNavigationDrawer(rail) {
    if (!rail) return;
    const cleanup = drawerCleanups.get(rail);
    if (cleanup) cleanup();
}

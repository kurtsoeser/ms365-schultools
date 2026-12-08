/**
 * Personen-Detail-Drawer für Stammdaten (Shell + Mount).
 */
import './personen-detail-drawer.css';
import { mountPersonenDetail, unmountPersonenDetail, resolveGraphUserIdByEmail } from './personen-detail-mount.js';

const STYLE_ID = 'sd-person-drawer-style';
const PV_CSS_ID = 'sd-person-pv-style';
let CSS_HREF = '';
let PV_CSS_HREF = '';
try {
    CSS_HREF = new URL('./personen-detail-drawer.css', import.meta.url).href;
} catch {
    CSS_HREF = 'src/shared/personen-detail-drawer.css';
}
try {
    PV_CSS_HREF = new URL('../tools/personen-verwaltung/personen-verwaltung.css', import.meta.url).href;
} catch {
    PV_CSS_HREF = 'src/tools/personen-verwaltung/personen-verwaltung.css';
}

/** @type {{ el: HTMLElement, backdrop: HTMLElement, titleEl: HTMLElement, sourceEl: HTMLElement, host: HTMLElement, closeBtn: HTMLElement } | null} */
let ui = null;
let lastFocus = null;
let escBound = false;
let openGen = 0;
/** @type {(() => void) | null} */
let pendingHide = null;
/** @type {number} */
let ignoreBackdropUntil = 0;

function cancelPendingHide() {
    if (typeof pendingHide === 'function') {
        try {
            pendingHide();
        } catch {
            /* ignore */
        }
        pendingHide = null;
    }
}

function ensureCss() {
    if (!document.getElementById(STYLE_ID)) {
        const link = document.createElement('link');
        link.id = STYLE_ID;
        link.rel = 'stylesheet';
        link.href = CSS_HREF || 'src/shared/personen-detail-drawer.css';
        document.head.appendChild(link);
    }
    if (!document.getElementById(PV_CSS_ID)) {
        const link = document.createElement('link');
        link.id = PV_CSS_ID;
        link.rel = 'stylesheet';
        link.href = PV_CSS_HREF || 'src/tools/personen-verwaltung/personen-verwaltung.css';
        document.head.appendChild(link);
    }
}

function applyPersonDrawerShellInline(drawer, backdrop) {
    if (backdrop) {
        backdrop.style.position = 'fixed';
        backdrop.style.inset = '0';
        backdrop.style.zIndex = '1220';
        backdrop.style.background = 'color-mix(in srgb, var(--ink, #0f172a) 38%, transparent)';
    }
    if (drawer) {
        drawer.style.position = 'fixed';
        drawer.style.top = '0';
        drawer.style.right = '0';
        drawer.style.zIndex = '1230';
        drawer.style.width = 'min(920px, 96vw)';
        drawer.style.maxWidth = '100%';
        drawer.style.height = '100%';
        drawer.style.display = 'flex';
        drawer.style.flexDirection = 'column';
        drawer.style.background = 'var(--card, #fff)';
        drawer.style.borderLeft = '1px solid var(--border, #e2e8f0)';
        drawer.style.boxShadow = '-12px 0 40px color-mix(in srgb, var(--ink, #000) 16%, transparent)';
    }
}

function ensureUi() {
    if (ui) return ui;
    ensureCss();

    const backdrop = document.createElement('div');
    backdrop.className = 'sd-person-drawer-backdrop';
    backdrop.setAttribute('aria-hidden', 'true');

    const drawer = document.createElement('aside');
    drawer.className = 'sd-person-drawer';
    drawer.setAttribute('role', 'dialog');
    drawer.setAttribute('aria-modal', 'true');
    drawer.setAttribute('aria-labelledby', 'sdPersonDrawerTitle');
    drawer.hidden = true;
    drawer.innerHTML = [
        '<div class="sd-person-drawer__chrome">',
        '  <div class="sd-person-drawer__chrome-main">',
        '    <p class="sd-person-drawer__kicker">Person · Microsoft 365</p>',
        '    <h2 class="sd-person-drawer__title" id="sdPersonDrawerTitle">Person</h2>',
        '    <p class="sd-person-drawer__source" id="sdPersonDrawerSource" hidden></p>',
        '  </div>',
        '  <button type="button" class="btn btn-ghost sd-person-drawer__close" data-sd-person-close>Schließen</button>',
        '</div>',
        '<div class="sd-person-drawer__body" data-sd-person-host></div>'
    ].join('');

    applyPersonDrawerShellInline(drawer, backdrop);
    backdrop.style.opacity = '0';
    backdrop.style.pointerEvents = 'none';
    drawer.style.transform = 'translateX(100%)';
    document.body.appendChild(backdrop);
    document.body.appendChild(drawer);

    ui = {
        el: drawer,
        backdrop,
        titleEl: drawer.querySelector('#sdPersonDrawerTitle'),
        sourceEl: drawer.querySelector('#sdPersonDrawerSource'),
        host: drawer.querySelector('[data-sd-person-host]'),
        closeBtn: drawer.querySelector('[data-sd-person-close]')
    };

    backdrop.addEventListener('click', () => {
        if (Date.now() < ignoreBackdropUntil) return;
        closePersonenDetailDrawer();
    });
    ui.closeBtn.addEventListener('click', () => closePersonenDetailDrawer());
    drawer.addEventListener('click', (ev) => ev.stopPropagation());
    return ui;
}

function onEsc(ev) {
    if (ev.key === 'Escape' || ev.key === 'Esc') {
        ev.preventDefault();
        closePersonenDetailDrawer();
    }
}

function bindEsc(on) {
    if (on && !escBound) {
        document.addEventListener('keydown', onEsc, true);
        escBound = true;
    } else if (!on && escBound) {
        document.removeEventListener('keydown', onEsc, true);
        escBound = false;
    }
}

/**
 * @param {{
 *   userId?: string,
 *   email?: string,
 *   title?: string,
 *   sourceLabel?: string,
 *   initialTab?: string,
 *   onClose?: () => void
 * }} adapter
 */
export async function openPersonenDetailDrawer(adapter) {
    const a = adapter && typeof adapter === 'object' ? adapter : {};
    const shell = ensureUi();
    await closePersonenDetailDrawer({ keepFocus: true, deferHide: true });
    cancelPendingHide();

    // Gruppen-Drawer schließen, falls offen
    if (window.ms365StammdatenM365Drawer && typeof window.ms365StammdatenM365Drawer.close === 'function') {
        try {
            await window.ms365StammdatenM365Drawer.close({ keepFocus: true, deferHide: true });
        } catch {
            /* ignore */
        }
    }

    lastFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    const title = String(a.title || 'Person').trim() || 'Person';
    const source = String(a.sourceLabel || '').trim();
    shell.titleEl.textContent = title;
    if (source) {
        shell.sourceEl.hidden = false;
        shell.sourceEl.textContent = source;
    } else {
        shell.sourceEl.hidden = true;
        shell.sourceEl.textContent = '';
    }

    shell.el.hidden = false;
    shell.backdrop.setAttribute('aria-hidden', 'false');
    document.body.classList.add('sd-person-drawer-open');
    void shell.el.offsetWidth;
    shell.el.classList.add('is-open');
    shell.backdrop.classList.add('is-open');
    shell.el.style.transform = 'translateX(0)';
    shell.backdrop.style.opacity = '1';
    shell.backdrop.style.pointerEvents = 'auto';
    ignoreBackdropUntil = Date.now() + 400;
    bindEsc(true);

    const myGen = ++openGen;
    shell.host.innerHTML =
        '<p class="sd-person-drawer__status" style="margin:16px">Person wird geladen …</p>';

    try {
        let userId = String(a.userId || '').trim();
        if (!userId && a.email) {
            userId = await resolveGraphUserIdByEmail(a.email);
        }
        if (!userId) {
            throw new Error(
                'Kein Microsoft-365-Konto gefunden. Zuerst E-Mail in Entra prüfen oder Benutzer anlegen.'
            );
        }
        if (myGen !== openGen) return;

        const mounted = await mountPersonenDetail(shell.host, {
            userId,
            initialTab: a.initialTab || 'profil'
        });
        if (myGen !== openGen) return;

        if (mounted && mounted.user && mounted.user.displayName) {
            shell.titleEl.textContent = String(mounted.user.displayName);
        }
        shell.closeBtn.focus();
        shell.el._sdPersonOnClose = typeof a.onClose === 'function' ? a.onClose : null;
    } catch (e) {
        if (myGen !== openGen) return;
        const msg = e && e.message ? String(e.message) : String(e);
        shell.host.innerHTML =
            '<div class="panel soft" style="margin:16px"><p class="muted">' +
            msg.replace(/</g, '&lt;') +
            '</p></div>';
        shell.closeBtn.focus();
    }
}

/**
 * @param {{ keepFocus?: boolean, deferHide?: boolean }} [opts]
 */
export async function closePersonenDetailDrawer(opts) {
    const keepFocus = !!(opts && opts.keepFocus);
    const deferHide = !!(opts && opts.deferHide);
    const closeGen = ++openGen;
    if (!ui) return;
    const shell = ui;
    const onClose = shell.el._sdPersonOnClose;
    shell.el._sdPersonOnClose = null;
    unmountPersonenDetail(shell.host);

    shell.el.classList.remove('is-open');
    shell.backdrop.classList.remove('is-open');
    shell.el.style.transform = 'translateX(100%)';
    shell.backdrop.style.opacity = '0';
    shell.backdrop.style.pointerEvents = 'none';
    shell.backdrop.setAttribute('aria-hidden', 'true');
    document.body.classList.remove('sd-person-drawer-open');
    bindEsc(false);

    cancelPendingHide();
    if (!deferHide) {
        const onEnd = () => {
            // Nicht verstecken, wenn inzwischen neu geöffnet wurde
            if (openGen !== closeGen) return;
            if (shell.el.classList.contains('is-open')) return;
            shell.el.hidden = true;
            shell.el.removeEventListener('transitionend', onEnd);
            pendingHide = null;
        };
        pendingHide = onEnd;
        shell.el.addEventListener('transitionend', onEnd);
        window.setTimeout(onEnd, 280);
    }

    if (typeof onClose === 'function') {
        try {
            onClose();
        } catch {
            /* ignore */
        }
    }
    if (!keepFocus && lastFocus && typeof lastFocus.focus === 'function') {
        try {
            lastFocus.focus();
        } catch {
            /* ignore */
        }
    }
    lastFocus = null;
}

export function isPersonenDetailDrawerOpen() {
    return !!(ui && ui.el && ui.el.classList.contains('is-open'));
}

export function createPersonOpenButton(opts) {
    const o = opts || {};
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = String(o.className || 'mini-btn sd-person-open-btn').trim();
    btn.textContent = o.label || 'Öffnen';
    btn.title = o.title || 'Person in Microsoft 365 verwalten';
    return btn;
}

if (typeof window !== 'undefined') {
    window.ms365PersonenDetailDrawer = {
        open: openPersonenDetailDrawer,
        close: closePersonenDetailDrawer,
        isOpen: isPersonenDetailDrawerOpen,
        createOpenButton: createPersonOpenButton,
        resolveGraphUserIdByEmail
    };
}

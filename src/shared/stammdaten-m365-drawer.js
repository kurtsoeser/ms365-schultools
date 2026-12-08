/**
 * Zentraler M365-Drawer für Stammdaten.
 * Orchestriert group-detail; Adapter liefern IDs / Persistenz / erwartete Mitglieder.
 */
import './stammdaten-m365-drawer.css';
import { createDrawerSyncController } from './stammdaten-m365-drawer-sync.js';

(function (global) {
    'use strict';

    const STYLE_ID = 'sd-m365-drawer-style';
    const ATTR_MOUNTED = 'data-gd-mounted';
    let CSS_HREF = '';
    try {
        CSS_HREF = new URL('./stammdaten-m365-drawer.css', import.meta.url).href;
    } catch {
        CSS_HREF = 'src/shared/stammdaten-m365-drawer.css';
    }

    /** @type {{ el: HTMLElement, backdrop: HTMLElement, titleEl: HTMLElement, sourceEl: HTMLElement, host: HTMLElement, closeBtn: HTMLElement } | null} */
    let ui = null;
    /** @type {object | null} */
    let activeAdapter = null;
    /** @type {string} */
    let activeGroupId = '';
    let lastFocus = null;
    let escBound = false;
    /** @type {number} */
    let drawerEpoch = 0;
    /** @type {(() => void) | null} */
    let pendingHide = null;
    /** @type {number} */
    let ignoreBackdropUntil = 0;
    /** @type {ReturnType<typeof createDrawerSyncController> | null} */
    let syncController = null;

    function ensureCss() {
        if (document.getElementById(STYLE_ID)) return;
        // Fallback, falls HTML-Link / Vite-Import nicht greifen (Drawer sonst als Vollseite).
        const link = document.createElement('link');
        link.id = STYLE_ID;
        link.rel = 'stylesheet';
        link.href = CSS_HREF || 'src/shared/stammdaten-m365-drawer.css';
        document.head.appendChild(link);
    }

    /** Kritische Shell-Styles – unabhängig vom Stylesheet laden. */
    function applyDrawerShellInline(drawer, backdrop) {
        if (backdrop) {
            backdrop.style.position = 'fixed';
            backdrop.style.inset = '0';
            backdrop.style.zIndex = '1200';
            backdrop.style.background = 'color-mix(in srgb, var(--ink, #0f172a) 38%, transparent)';
        }
        if (drawer) {
            drawer.style.position = 'fixed';
            drawer.style.top = '0';
            drawer.style.right = '0';
            drawer.style.zIndex = '1210';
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

    function dlgConfirm(msg, opts) {
        if (typeof global.ms365AppDialogConfirm === 'function') {
            return global.ms365AppDialogConfirm(msg, opts);
        }
        return Promise.resolve(window.confirm(String(msg || '')));
    }

    function toast(msg) {
        if (activeAdapter && typeof activeAdapter.toast === 'function') {
            try {
                activeAdapter.toast(msg);
                return;
            } catch {
                /* fall through */
            }
        }
        if (typeof global.ms365AppDialogAlert === 'function') {
            void global.ms365AppDialogAlert(String(msg || ''), { title: 'Hinweis' });
            return;
        }
        console.info('[sd-m365-drawer]', msg);
    }

    function ensureUi() {
        if (ui) return ui;
        ensureCss();

        const backdrop = document.createElement('div');
        backdrop.className = 'sd-m365-drawer-backdrop';
        backdrop.setAttribute('aria-hidden', 'true');

        const drawer = document.createElement('aside');
        drawer.className = 'sd-m365-drawer';
        drawer.setAttribute('role', 'dialog');
        drawer.setAttribute('aria-modal', 'true');
        drawer.setAttribute('aria-labelledby', 'sdM365DrawerTitle');
        drawer.hidden = true;

        drawer.innerHTML = [
            '<div class="sd-m365-drawer__chrome">',
            '  <div class="sd-m365-drawer__chrome-main">',
            '    <p class="sd-m365-drawer__kicker">Microsoft 365</p>',
            '    <h2 class="sd-m365-drawer__title" id="sdM365DrawerTitle">Gruppe</h2>',
            '    <p class="sd-m365-drawer__source" id="sdM365DrawerSource" hidden></p>',
            '  </div>',
            '  <button type="button" class="btn btn-ghost sd-m365-drawer__close" data-sd-m365-close aria-label="Schließen">Schließen</button>',
            '</div>',
            '<div class="sd-m365-drawer__body">',
            '  <div id="groupDetailHost" class="gd-host" data-sd-m365-host></div>',
            '</div>'
        ].join('');

        applyDrawerShellInline(drawer, backdrop);
        backdrop.style.opacity = '0';
        backdrop.style.pointerEvents = 'none';
        drawer.style.transform = 'translateX(100%)';
        document.body.appendChild(backdrop);
        document.body.appendChild(drawer);

        ui = {
            el: drawer,
            backdrop,
            titleEl: drawer.querySelector('#sdM365DrawerTitle'),
            sourceEl: drawer.querySelector('#sdM365DrawerSource'),
            host: drawer.querySelector('[data-sd-m365-host]'),
            closeBtn: drawer.querySelector('[data-sd-m365-close]')
        };

        backdrop.addEventListener('click', () => {
            if (Date.now() < ignoreBackdropUntil) return;
            closeStammdatenM365Drawer();
        });
        ui.closeBtn.addEventListener('click', () => closeStammdatenM365Drawer());
        drawer.addEventListener('click', (ev) => ev.stopPropagation());

        return ui;
    }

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

    function bindEsc(on) {
        if (on && !escBound) {
            document.addEventListener('keydown', onEsc, true);
            escBound = true;
        } else if (!on && escBound) {
            document.removeEventListener('keydown', onEsc, true);
            escBound = false;
        }
    }

    function onEsc(ev) {
        if (ev.key === 'Escape' || ev.key === 'Esc') {
            ev.preventDefault();
            closeStammdatenM365Drawer();
        }
    }

    function focusables(root) {
        if (!root) return [];
        return Array.from(
            root.querySelectorAll(
                'a[href], button:not([disabled]), textarea:not([disabled]), input:not([disabled]), select:not([disabled]), [tabindex]:not([tabindex="-1"])'
            )
        ).filter((el) => el.offsetParent !== null || el === document.activeElement);
    }

    function trapFocus(ev) {
        if (ev.key !== 'Tab' || !ui || !ui.el.classList.contains('is-open')) return;
        const list = focusables(ui.el);
        if (!list.length) return;
        const first = list[0];
        const last = list[list.length - 1];
        if (ev.shiftKey && document.activeElement === first) {
            ev.preventDefault();
            last.focus();
        } else if (!ev.shiftKey && document.activeElement === last) {
            ev.preventDefault();
            first.focus();
        }
    }

    function resolveGroupDetailApi() {
        return global.ms365GroupDetail && typeof global.ms365GroupDetail.mount === 'function'
            ? global.ms365GroupDetail
            : null;
    }

    function resolveLiveApi() {
        return global.ms365SlgLiveDetails || null;
    }

    function defaultFeatures(adapter) {
        const f = (adapter && adapter.features) || {};
        const hasImportKind = !!String(adapter && adapter.importKind ? adapter.importKind : '').trim();
        return {
            syncMembers: f.syncMembers !== false,
            membershipReview: !!f.membershipReview,
            importMembers: f.importMembers === true || hasImportKind || !!f.membershipReview,
            matchUi: f.matchUi !== false,
            openEntra: f.openEntra !== false,
            deleteGroup: !!f.deleteGroup,
            linkNonUnified: !!f.linkNonUnified,
            aliasEditable: !!f.aliasEditable,
            ensureDirektion: f.ensureDirektion !== false,
            header: f.header !== false
        };
    }

    function clearHost(host) {
        if (!host) return;
        host.removeAttribute(ATTR_MOUNTED);
        host.removeAttribute('data-gd-wired');
        host.replaceChildren();
    }

    /**
     * @param {object} adapter
     * @returns {Promise<void>}
     */
    async function openStammdatenM365Drawer(adapter) {
        if (!adapter || typeof adapter !== 'object') {
            console.warn('[sd-m365-drawer] open ohne Adapter');
            return;
        }
        const shell = ensureUi();
        await closeStammdatenM365Drawer({ keepFocus: true, deferHide: true });
        cancelPendingHide();
        const epoch = ++drawerEpoch;

        activeAdapter = adapter;
        activeGroupId =
            typeof adapter.getGroupId === 'function' ? String(adapter.getGroupId() || '').trim() : '';
        lastFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null;

        const title = String(adapter.title || 'Microsoft 365').trim() || 'Microsoft 365';
        const source = String(adapter.sourceLabel || '').trim();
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
        document.body.classList.add('sd-m365-drawer-open');
        void shell.el.offsetWidth;
        shell.el.classList.add('is-open');
        shell.backdrop.classList.add('is-open');
        shell.el.style.transform = 'translateX(0)';
        shell.backdrop.style.opacity = '1';
        shell.backdrop.style.pointerEvents = 'auto';
        ignoreBackdropUntil = Date.now() + 400;
        bindEsc(true);
        shell.el.addEventListener('keydown', trapFocus);
        shell.el.dataset.sdDrawerEpoch = String(epoch);

        const gd = resolveGroupDetailApi();
        if (!gd) {
            shell.host.innerHTML =
                '<div class="panel soft" style="margin:16px"><p class="muted">Group-Detail-Modul ist nicht geladen.</p></div>';
            shell.closeBtn.focus();
            return;
        }

        const features = defaultFeatures(adapter);
        const nickHint =
            typeof adapter.suggestMailNickname === 'function' ? String(adapter.suggestMailNickname() || '') : '';
        const displayHint =
            typeof adapter.suggestDisplayName === 'function' ? String(adapter.suggestDisplayName() || '') : '';

        clearHost(shell.host);
        if (syncController && typeof syncController.dispose === 'function') {
            syncController.dispose();
        }
        syncController = null;

        try {
            syncController = createDrawerSyncController({
                adapter: adapter,
                host: shell.host,
                toast: toast,
                dlgConfirm: dlgConfirm,
                getGroupId: function () {
                    return activeGroupId || '';
                }
            });

            gd.mount(shell.host, {
                title,
                subtitle: adapter.subtitle || 'Gruppe matchen oder anlegen',
                searchPlaceholder: adapter.searchPlaceholder || 'Name, Mail oder Alias …',
                features,
                live: {
                    toast,
                    dlgConfirm,
                    getGroupId: function () {
                        return activeGroupId || null;
                    },
                    ensureDirektionOwners:
                        typeof adapter.ensureDirektionOwners === 'function'
                            ? function (token, gid) {
                                  return adapter.ensureDirektionOwners(token, gid);
                              }
                            : undefined,
                    onImportMembers: function () {
                        if (typeof adapter.onImportMembers === 'function') {
                            return adapter.onImportMembers();
                        }
                        return syncController && syncController.onImportMembers
                            ? syncController.onImportMembers()
                            : undefined;
                    },
                    onSyncPreview: function () {
                        return syncController && syncController.onSyncPreview
                            ? syncController.onSyncPreview()
                            : undefined;
                    },
                    onSyncApply: function () {
                        return syncController && syncController.onSyncApply
                            ? syncController.onSyncApply()
                            : undefined;
                    },
                    onSyncCancel: function () {
                        if (syncController && syncController.onSyncCancel) syncController.onSyncCancel();
                    },
                    onMembershipReview: function () {
                        return syncController && syncController.onMembershipReview
                            ? syncController.onMembershipReview()
                            : undefined;
                    },
                    onUnmatched: function () {
                        activeGroupId = '';
                        if (typeof adapter.onUnmatched === 'function') adapter.onUnmatched();
                    },
                    onAfterLoad: function (group) {
                        // Nach Unmatch nicht wiederherstellen: nur setzen, wenn Adapter noch matched
                        const stored =
                            typeof adapter.getGroupId === 'function'
                                ? String(adapter.getGroupId() || '').trim()
                                : activeGroupId;
                        if (group && group.id && stored && stored === String(group.id)) {
                            activeGroupId = String(group.id);
                        } else if (!stored) {
                            activeGroupId = '';
                        }
                        if (typeof adapter.onAfterLoad === 'function') adapter.onAfterLoad(group);
                        if (typeof adapter.onChanged === 'function') adapter.onChanged();
                    }
                },
                match: {
                    persistMatch: function (g, mode) {
                        if (g && g.id) activeGroupId = String(g.id);
                        if (typeof adapter.persistMatch === 'function') adapter.persistMatch(g, mode);
                        if (typeof adapter.onChanged === 'function') adapter.onChanged();
                    },
                    persistUnmatch: function () {
                        activeGroupId = '';
                        if (typeof adapter.persistUnmatch === 'function') adapter.persistUnmatch();
                        if (typeof adapter.onChanged === 'function') adapter.onChanged();
                    },
                    afterMatch: function (g, mode) {
                        if (typeof adapter.afterMatch === 'function') adapter.afterMatch(g, mode);
                    },
                    suggestMailNickname: function () {
                        return nickHint;
                    },
                    suggestDisplayName: function () {
                        return displayHint;
                    },
                    canSearch: function () {
                        return typeof adapter.canSearch === 'function' ? adapter.canSearch() : { ok: true };
                    },
                    canCreate: function () {
                        return typeof adapter.canCreate === 'function' ? adapter.canCreate() : { ok: true };
                    },
                    ensureOwners:
                        typeof adapter.ensureOwners === 'function'
                            ? function (token, gid) {
                                  return adapter.ensureOwners(token, gid);
                              }
                            : undefined
                },
                onTabUnmatched: function (tab) {
                    if (typeof adapter.onTabUnmatched === 'function') adapter.onTabUnmatched(tab);
                }
            });

            const live = resolveLiveApi();
            if (live && typeof live.loadGroup === 'function' && activeGroupId) {
                void live.loadGroup({ silent: true });
            }
        } catch (err) {
            console.warn('[sd-m365-drawer] mount failed', err);
            shell.host.innerHTML =
                '<div class="panel soft" style="margin:16px"><p class="muted">Gruppe konnte nicht geladen werden.</p></div>';
        }

        const prefer = focusables(shell.el);
        (prefer[0] || shell.closeBtn).focus();
    }

    /**
     * @param {{ keepFocus?: boolean, deferHide?: boolean }} [opts]
     */
    async function closeStammdatenM365Drawer(opts) {
        const keepFocus = !!(opts && opts.keepFocus);
        const deferHide = !!(opts && opts.deferHide);
        if (!ui) {
            activeAdapter = null;
            activeGroupId = '';
            return;
        }
        const shell = ui;
        const closeEpoch = drawerEpoch;
        clearHost(shell.host);
        if (syncController && typeof syncController.dispose === 'function') {
            syncController.dispose();
        }
        syncController = null;

        shell.el.classList.remove('is-open');
        shell.backdrop.classList.remove('is-open');
        shell.el.style.transform = 'translateX(100%)';
        shell.backdrop.style.opacity = '0';
        shell.backdrop.style.pointerEvents = 'none';
        shell.backdrop.setAttribute('aria-hidden', 'true');
        document.body.classList.remove('sd-m365-drawer-open');
        bindEsc(false);
        shell.el.removeEventListener('keydown', trapFocus);

        cancelPendingHide();
        if (!deferHide) {
            const onEnd = () => {
                if (drawerEpoch !== closeEpoch) return;
                if (shell.el.classList.contains('is-open')) return;
                shell.el.hidden = true;
                shell.el.removeEventListener('transitionend', onEnd);
                pendingHide = null;
            };
            pendingHide = onEnd;
            shell.el.addEventListener('transitionend', onEnd);
            window.setTimeout(onEnd, 280);
        }

        const adapter = activeAdapter;
        activeAdapter = null;
        activeGroupId = '';
        if (adapter && typeof adapter.onClose === 'function') {
            try {
                adapter.onClose();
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

    function isStammdatenM365DrawerOpen() {
        return !!(ui && ui.el && ui.el.classList.contains('is-open'));
    }

    /**
     * Einheitlicher „Verwalten“-Button für Tabellen.
     * @param {{ label?: string, className?: string, dataset?: Record<string,string>, title?: string }} [opts]
     */
    function createManageButton(opts) {
        const o = opts || {};
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = String(o.className || 'mini-btn sd-m365-manage-btn').trim();
        btn.textContent = o.label || 'Verwalten';
        btn.title = o.title || 'Microsoft-365-Gruppe verwalten';
        if (o.dataset && typeof o.dataset === 'object') {
            Object.keys(o.dataset).forEach((k) => {
                btn.dataset[k] = String(o.dataset[k] ?? '');
            });
        }
        return btn;
    }

    /** Smoke: Shell ohne Graph öffnen/schließen. */
    async function smokeOpenClose() {
        await openStammdatenM365Drawer({
            title: 'Smoke-Test',
            sourceLabel: 'Stammdaten › Test',
            getGroupId: () => '',
            features: { matchUi: true, syncMembers: false }
        });
        const open = isStammdatenM365DrawerOpen();
        await closeStammdatenM365Drawer();
        return open && !isStammdatenM365DrawerOpen();
    }

    global.ms365StammdatenM365Drawer = {
        open: openStammdatenM365Drawer,
        close: closeStammdatenM365Drawer,
        isOpen: isStammdatenM365DrawerOpen,
        createManageButton,
        smokeOpenClose,
        openStammdatenM365Drawer,
        closeStammdatenM365Drawer
    };
})(typeof window !== 'undefined' ? window : globalThis);

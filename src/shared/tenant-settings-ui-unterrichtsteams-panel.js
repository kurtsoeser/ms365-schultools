/**
 * Stammdaten-Register: Unterrichtsteams-Katalog (Unterrichtsbelegung).
 * @param {Record<string, any>} ctx
 */
export function installTenantUnterrichtsteamsPanel(ctx) {
    if (!ctx || ctx.__utkPanelInstalled) return;
    ctx.__utkPanelInstalled = true;

    const TAB_ID = 'tabMainUnterrichtsteams';
    const PANEL_ID = 'panelMainUnterrichtsteams';
    let booted = false;
    let bootPromise = null;

    function isUnterrichtsteamsHash() {
        const hash = String(location.hash || '')
            .replace(/^#/, '')
            .toLowerCase();
        return (
            hash === 'unterrichtsteams' ||
            hash === 'kursteams' ||
            hash === 'unterrichtsteamskatalog'
        );
    }

    function panelIsActive() {
        const panel = document.getElementById(PANEL_ID);
        return !!(panel && panel.classList.contains('active'));
    }

    async function boot(forceReload) {
        if (!document.getElementById('utkTableHost')) return false;
        if (booted && !forceReload) {
            if (window.ms365UnterrichtsteamsKatalog && typeof window.ms365UnterrichtsteamsKatalog.reload === 'function') {
                window.ms365UnterrichtsteamsKatalog.reload();
            }
            return true;
        }
        if (bootPromise) return bootPromise;

        bootPromise = (async function () {
            try {
                const mod = await import('../tools/unterrichtsteams-katalog/unterrichtsteams-katalog.js');
                const openDrawer =
                    typeof ctx.openUnterrichtsteamM365Drawer === 'function'
                        ? function (row) {
                              return ctx.openUnterrichtsteamM365Drawer(row);
                          }
                        : null;
                await mod.mountUnterrichtsteamsKatalog({
                    openM365Drawer: openDrawer,
                    source: 'stammdaten-unterrichtsteams',
                    toast: function (msg, kind) {
                        if (typeof ctx.setSummary === 'function') {
                            ctx.setSummary(String(msg || ''), kind === 'warn' ? 'warn' : 'ok');
                            return;
                        }
                        if (typeof window.ms365ToastOrAlert === 'function') window.ms365ToastOrAlert(msg);
                    }
                });
                booted = true;
                return true;
            } catch (e) {
                console.warn('[utk-panel]', e);
                booted = false;
                if (typeof ctx.setSummary === 'function') {
                    ctx.setSummary(
                        'Unterrichtsteams-Katalog konnte nicht geladen werden: ' +
                            (e && e.message ? e.message : String(e)),
                        'warn'
                    );
                }
                const host = document.getElementById('utkTableHost');
                if (host && !host.childElementCount) {
                    host.innerHTML =
                        '<p class="muted" style="margin:12px;">Katalog konnte nicht geladen werden. Bitte Seite neu laden oder Konsole prüfen.</p>';
                }
                return false;
            } finally {
                bootPromise = null;
            }
        })();

        return bootPromise;
    }

    function afterShow() {
        void boot(false);
    }

    ctx.refreshUnterrichtsteamsPanel = function refreshUnterrichtsteamsPanel() {
        return boot(true);
    };

    const tab = document.getElementById(TAB_ID);
    if (tab && !tab.dataset.utkBootBound) {
        tab.dataset.utkBootBound = '1';
        tab.addEventListener('click', afterShow);
    }

    // Wie Datenlandkarte: auch bei activateTab / Register-Nav booten (ohne Button-Klick)
    function wrapActivate() {
        const prev = window.ms365TenantTabActivate;
        if (typeof prev !== 'function' || prev.__utkWrapped) return;
        const wrapped = function (activeBtnId) {
            prev(activeBtnId);
            if (activeBtnId === TAB_ID) afterShow();
        };
        wrapped.__utkWrapped = true;
        window.ms365TenantTabActivate = wrapped;
    }
    wrapActivate();
    // tenant.js setzt ms365TenantTabActivate oft erst nach dem Bind
    window.setTimeout(wrapActivate, 0);
    window.setTimeout(wrapActivate, 400);

    window.addEventListener('ms365-register-tab-request', function (ev) {
        const id = ev && ev.detail && ev.detail.tabBtnId;
        if (id === TAB_ID) afterShow();
    });
    window.addEventListener('hashchange', function () {
        if (isUnterrichtsteamsHash()) afterShow();
    });

    if (panelIsActive() || isUnterrichtsteamsHash() || /m365=.*(unterrichtsteam|kursteam)/i.test(location.search)) {
        afterShow();
    } else {
        window.setTimeout(function () {
            if (panelIsActive() || isUnterrichtsteamsHash()) afterShow();
        }, 600);
    }
}

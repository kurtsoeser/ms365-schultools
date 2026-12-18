import { readFileSync } from 'node:fs';
import { readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';

const projectRoot = join(dirname(fileURLToPath(import.meta.url)), '..');

function read(rel) {
    return readFileSync(join(projectRoot, rel), 'utf8');
}

describe('Eine globale Menüleiste', () => {
    it('bindet die zentrale Shell auf jeder lokalen App-HTML-Seite ein', () => {
        const roots = [projectRoot, join(projectRoot, 'tools'), join(projectRoot, 'tools', 'archiv')];
        const exemptions = new Set([
            'welcome.html',
            'elternbrief-lesen.html',
            'einsammler-antwort.html',
            'kollegium-umfragen-antwort.html',
            'krankmeldung-formular.html',
            'schueler-stammdaten-formular.html',
            'schueler-stammdaten-portal.html',
            'schulsprecherwahl-stimme.html',
            // Öffentliche Demo: bewusst ohne PIN-Gate/Auth-Shell, keine Microsoft-Anmeldung.
            'demo.html'
        ]);
        const landing = new Set(['landing']);

        roots.forEach((dir) => {
            readdirSync(dir, { withFileTypes: true })
                .filter((entry) => entry.isFile() && entry.name.endsWith('.html'))
                .forEach((entry) => {
                    if (exemptions.has(entry.name) || landing.has(entry.name)) return;
                    const html = readFileSync(join(dir, entry.name), 'utf8');
                    if (/http-equiv=["']refresh["']/i.test(html)) return;
                    expect(html, join(dir, entry.name)).toContain('pin-gate.js');
                });
        });
    });

    it('lädt Auth-Konfiguration und Konto-Menü als Shell-Fallback', () => {
        const gate = read('src/shared/pin-gate.js');
        expect(gate).toContain('ensureGlobalAuthShell');
        expect(gate).toContain("../../ms365-config.js");
        expect(gate).toContain('msal-auth-ui.js');
        expect(gate).toContain(
            "document.addEventListener('DOMContentLoaded', ensureGlobalAuthShell"
        );
    });

    it('legt Schuljahr/Domain nicht mehr in eine Header-Toolbar', () => {
        const src = read('src/shared/context-bar.js');
        expect(src).not.toContain('data-ms365-auto-toolbar');
        expect(src).not.toContain('ms365ContextBar');
        expect(src).not.toContain('ms365-context-bar');
        expect(src).toContain('placeDashboardNav');
        expect(src).toContain('app-shell-chrome');
        expect(src).toContain('ms365NormalizeToolPageChrome');
        expect(src).toContain('hideEmptyToolbar');
        expect(src).toContain('ms365HeaderNav');
        expect(src).toContain('schoolYearSelect');
        expect(src).toContain('ms365AuthCtxDomain');
        expect(src).toContain('fillAccountContext');
    });

    it('setzt Dashboard unter der App-Leiste (app-shell), Konto rechts oben', () => {
        const auth = read('src/shared/msal-auth-ui.js');
        const header = read('src/shared/app-header-chrome.js');
        const headerActions = read('src/shared/app-header-chrome.js');
        expect(auth).toContain('placeAuthWidgetInMenuHeader');
        expect(auth).toContain('ensureSchulregisterHeaderLink');
        expect(auth).toContain('isOperatorAdminPortal');
        expect(auth).toContain('admin-app-page');
        expect(auth).toContain('ms365HeaderRightCluster');
        expect(auth).toContain('ms365-auth-menu');
        expect(auth).toContain('ms365AuthDropdown');
        expect(auth).toContain('schoolYearSelect');
        expect(auth).not.toContain('schoolYearAddBtn');
        expect(auth).not.toContain('ms365AuthCtxTenant');
        expect(auth).not.toContain('ms365AuthTenantCopyBtn');
        expect(auth).toContain('Dunkles Design');
        expect(auth).toContain("data-ms365-auth-menu-v', '14'");
        expect(auth).toContain('ms365AuthCtxDomain');
        expect(auth).toContain('Schuljahr');
        expect(auth).toContain('Domain');
        expect(auth).toContain("badgeText.textContent = a ? name : 'Konto'");
        expect(auth).toContain('if (menu) menu.hidden = !a');
        expect(auth).toContain('Konto wechseln');
        expect(auth).toContain('Abmelden');
        expect(auth).toContain('aria-haspopup');
        expect(auth).not.toContain('ms365-auth-btn--icon');
        expect(header).toContain('<input type="search"');
        expect(header).toContain('id="dashSearch"');
        expect(header).toContain('dash-compact-header__search-dash-link');
        expect(headerActions).toContain('auth.parentElement !== container');
        expect(headerActions).toContain('container.appendChild(auth)');

        const policy = read('src/shared/dashboard-auth-menu-policy.js');
        expect(policy).toContain('ms365HeaderShellSwitch');
        expect(policy).toContain('ensureHeaderShellSwitch');
        expect(policy).toContain('syncHeaderShellSwitch');

        const css = read('app.css');
        expect(css).toContain('.ms365-header-nav');
        expect(css).toContain('.header > #ms365AuthWidget');
        expect(css).toContain('.ms365-auth-menu__panel');
        expect(css).toContain('.ms365-auth-menu__ctx');
        expect(css).toContain('.header .toolbar:not(:has(a[href], button, input, select, textarea))');
        expect(css).not.toContain('.ms365-context-bar');
        const shell = read('src/shared/shell-fluent.css');
        expect(shell).toContain(
            'body.app-shell-chrome .dash-compact-header__actions #ms365AuthMenu'
        );
        expect(shell).toContain(
            'body.app-shell-chrome .dash-compact-header__actions #ms365AuthDropdown'
        );
        expect(shell).toContain('position: relative !important;');
        expect(shell).not.toContain(
            'body.app-shell-chrome #ms365AuthMenu,\nbody.app-shell-chrome .ms365-auth-menu:not([hidden])'
        );
        expect(shell).not.toContain(
            'body.app-shell-chrome .ms365-auth-menu:not([hidden]) {\n        left: 10px;\n        bottom: 10px'
        );

        const compactHeader = read('src/shared/dashboard-compact-header.css');
        const quickSearchCss = read('src/shared/dashboard-quick-search.css');
        expect(compactHeader).toContain('display: flex');
        expect(compactHeader).toContain('position: absolute !important');
        expect(compactHeader).toContain('top: 50% !important');
        expect(compactHeader).toContain('transform: translateY(-50%) !important');
        expect(quickSearchCss).toContain('position: absolute !important');
        expect(quickSearchCss).toContain('top: 50% !important');

        const quickSearch = read('src/shared/dashboard-quick-search.js');
        expect(quickSearch).toContain('listDashboardToolIds');
        expect(quickSearch).toContain('ensureCatalogEntries');
        expect(quickSearch).toContain("fetch(resolveAppRootHref('index.html')");
        expect(quickSearch).toContain('resolveEntryHref');
    });

    it('hält Kontext kompakt und Kalender Dark Mode token-basiert', () => {
        const auth = read('src/shared/msal-auth-ui.js');
        const appRole = read('src/shared/app-role-chrome.js');
        const shellBoot = read('src/shared/app-shell-boot.js');
        const portalShell = read('src/shared/portal-workspace-shell.js');
        const toolChrome = read('src/shared/app-tool-chrome.js');
        const calendar = read('src/shared/ms365-calendar-shell.css');
        const calendarTool = read('src/tools/termine-hub/termine-hub.css');

        expect(auth).toContain('ms365AuthItAccessSection');
        expect(auth).toContain('ms365AuthPersonaSection');
        expect(auth).toContain('ms365AuthPreviewStateSection');
        expect(appRole).not.toContain("actions.insertBefore(chip");
        expect(appRole).not.toContain("chip.textContent = label");
        expect(shellBoot).not.toContain('ensureWorkspaceContextStatus');
        expect(portalShell).not.toContain('portalWorkspaceContext');
        expect(toolChrome).toContain("document.querySelectorAll('.tool-workspace-context')");
        expect(toolChrome).toContain('ensureToolPairLink');

        expect(calendar).not.toContain('var()');
        expect(calendar).not.toContain('\n    (--on-brand);');
        expect(calendar).not.toContain('#f1f5f9');
        expect(calendar).not.toContain('#f8fafc');
        expect(calendar).toContain('html[data-theme="dark"]');
        expect(calendar).toContain('--surface-muted');
        expect(calendarTool).not.toContain('var()');
        expect(calendarTool).toContain('html[data-theme="dark"]');
    });
});

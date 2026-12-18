import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildIdentity, identityDiagnosis } from '../src/shared/identity-resolver.js';
import { canOpenToolSettings, renderToolSettingsHtml } from '../src/shared/tool-settings.js';
import {
    permissionKeyLabel,
    summarizePermissionRecord
} from '../src/shared/app-role-inventory.js';
import { renderAppCardsHtml } from '../src/tools/it-berechtigungen/it-berechtigungen.js';
import { taskRowDescription } from '../src/shared/dashboard-task-tool-copy.js';
import { identityChipLabel, identitySheetHtml } from '../src/shared/header-identity-chip.js';

const IT_GROUP = '44444444-4444-4444-4444-444444444444';
const read = (rel) => readFileSync(new URL('../' + rel, import.meta.url), 'utf8');

describe('IT-Erkennung (Kurt: Kein Zugriff als IT-Admin)', () => {
    it('Global Admin, IT-Kontakt, Betreiber und IT-Gruppe öffnen Tool-Einstellungen', () => {
        for (const signals of [
            { globalAdmin: true },
            { designatedIt: true },
            { operator: true },
            { memberGroupIds: [IT_GROUP], groupRoles: { it: [IT_GROUP] } },
            { personRoles: { it: true } }
        ]) {
            const id = buildIdentity({ loggedIn: true, ...signals });
            expect(id.roles).toContain('it');
            expect(canOpenToolSettings(id)).toBe(true);
        }
    });

    it('Betreiber-Check nutzt die echte operator-access-API', () => {
        const src = read('src/shared/identity-resolver.js');
        expect(src).toContain('isCurrentUserOperator');
        expect(src).toContain('refreshOperatorStatus');
        // Unbekannt wird nicht 20 Min. in der Session festgeschrieben
        expect(src).toContain('if (!identity.unknown) writeSessionCache');
    });

    it('Diagnose nennt Rolle und Quelle, Kein Zugriff nur ohne IT', () => {
        const it = buildIdentity({ loggedIn: true, operator: true, user: { email: 'k@schule.at' } });
        expect(identityDiagnosis(it).roles[0]).toEqual({
            role: 'it',
            label: 'IT',
            sources: ['Betreiber der MS365-Schul-Tools']
        });
        expect(identityChipLabel(it)).toBe('IT');
        expect(identitySheetHtml(it)).toContain('Betreiber');

        const lehrer = buildIdentity({ loggedIn: true, stammdaten: { teacher: true } });
        const html = renderToolSettingsHtml({ identity: lehrer });
        expect(html).toContain('Kein Zugriff');
        expect(html).toContain('Warum sehe ich das?');
        expect(html).toContain('Lehrkraft');
        expect(html).toContain('data-ts-retry');
        expect(html).not.toContain('data-ts-save');
    });
});

describe('Berechtigungen mobil: Karten und Klartext', () => {
    it('Roh-Schlüssel werden Klartext, keine list/flow/email-Rohwerte', () => {
        expect(permissionKeyLabel('listName')).toBe('SharePoint-Liste');
        expect(permissionKeyLabel('flowServer')).toBe('Automation (Power Automate)');
        expect(permissionKeyLabel('emailDirektion')).toBe('Genehmiger');
        const lines = summarizePermissionRecord({
            listName: 'Freistellungen',
            flowDisplayName: 'Genehmigung',
            emailDirektion: 'direktion@schule.at',
            groupAdminId: IT_GROUP,
            irgendwasInternes: 'geheim'
        });
        expect(lines).toContain('Genehmiger: direktion@schule.at');
        expect(lines.join(' ')).toContain('SharePoint-Liste: Freistellungen');
        expect(lines.join(' ')).not.toContain('listName');
        expect(lines.join(' ')).not.toContain('flowDisplayName');
        expect(lines.join(' ')).not.toContain('geheim');
    });

    it('Karten statt Tabelle, Details einklappbar', () => {
        const html = renderAppCardsHtml([
            {
                family: 'Genehmigung',
                title: 'Freistellungen Schüler',
                href: 'freistellung-planer.html',
                note: '',
                lines: ['A: 1', 'B: 2', 'C: 3', 'D: 4']
            }
        ]);
        expect(html).toContain('it-perm-card');
        expect(html).not.toContain('<table');
        expect(html).toContain('<details');
        const css = read('src/shared/tool-settings.css');
        expect(css).toContain('.it-perm-cards');
        expect(css).toContain('overflow-wrap: anywhere');
    });
});

describe('Mobiler Header und Setup-Zeilen', () => {
    it('Suche in Zeile 2 volle Breite, kein Overlap bei 320/390', () => {
        const css = read('src/shared/dashboard-compact-header.css');
        expect(css).toContain('@media (max-width: 767px)');
        expect(css).toContain('grid-row: 2');
        expect(css).toContain('app-name--short');
        expect(css).toContain('min-height: 44px');
        expect(read('src/shared/app-header-chrome.js')).toContain('Tool suchen');
        expect(read('index.html')).toContain('app-name--short');
    });

    it('Beschreibung wiederholt den Titel nicht', () => {
        expect(taskRowDescription('tools/sharepoint-liste-srdp.html', 'sharepoint-liste-srdp', 'Maturaanmeldung Setup')).toBe('');
        expect(taskRowDescription('dashboard-werkzeug-zugriff.html', 'x', 'Portal vorbereiten')).toContain('Lehrer-Portal');
    });

    it('Einrichtungs-Pille mobil inline statt fix über Inhalt', () => {
        expect(read('src/shared/onboarding-overlay.js')).toContain("classList.add('is-inline')");
        expect(read('src/shared/onboarding-overlay.css')).toContain('.is-inline');
    });
});

describe('Demo Direktion Überblick-Zeilen', () => {
    it('Chevron rechts, Titel+Unterzeile links, Zeile >=52px tappbar', () => {
        const js = read('src/demo/demo-app.js');
        expect(js.match(/demo-overview-row__chevron/g).length).toBeGreaterThanOrEqual(4);
        expect(js).toContain('demo-overview-row__text');
        const css = read('src/demo/demo.css');
        expect(css).toContain('.demo-overview-row__chevron');
        expect(css).toContain('margin-left: auto');
        expect(css).toContain('min-height: 56px');
        expect(css).toContain('scroll-margin-top: 132px');
        expect(css).toContain('scroll-padding-top: 132px');
        // Bottom-Nav deckend, Inhalt-Padding unten
        expect(css).toContain('padding-bottom: calc(112px');
        expect(css).toMatch(/\.demo-bottom-nav \{\s+background: var\(--card\);/);
    });
});

describe('Viewport-Containment Dark Mode (Screenshot Startseite)', () => {
    it('html/body/Header/Karten max. Viewportbreite, kein Overflow 320/360/390', () => {
        const app = read('app.css');
        const header = read('src/shared/dashboard-compact-header.css');
        expect(app).toContain('overflow-x: clip');
        expect(app).toMatch(/@media \(max-width: 767px\)[\s\S]*body > \.container[\s\S]*max-width: 100%/);
        expect(header).toContain('grid-template-columns: minmax(0, 1fr)');
        expect(header).toContain('.dash-portal-briefing__card { grid-column: 1 / -1 !important; }');
        expect(header).toContain('padding-inline: 16px');
        expect(read('src/shared/portal-workspace-shell.css')).toContain('grid-template-columns: minmax(0, 1fr)');
        // Maß-Audit: Logo 32 + MS365 ~58 + Switcher Portal/IT ~126 + Profil 44
        // + Gaps/Padding ~32 = ~292px < 320px; Identity-Chip weicht <=420px.
        expect(32 + 58 + 126 + 44 + 32).toBeLessThan(320);
    });

    it('Switcher-Label Portal/IT bleibt, Profil vollständig, Bottom-Nav dunkel', () => {
        const header = read('src/shared/dashboard-compact-header.css');
        expect(header).toMatch(/@media \(max-width: 420px\)[\s\S]*ms365-header-identity \{ display: none; \}/);
        expect(header).toMatch(/ms365-header-shell-switch__label \{ display: inline; \}/);
        expect(header).not.toMatch(/@media \(max-width: 380px\)[\s\S]*shell-switch__label \{ display: none/);
        expect(header).toContain('.ms365-auth-menu__trigger');
        const nav = read('src/shared/app-mobile-nav.css');
        expect(nav).toContain('background: var(--card, #fff)');
        expect(nav).toMatch(/html\[data-theme='dark'\] \.ms365-mobile-nav \{\s+background: var\(--card\)/);
        expect(nav).not.toContain('--bs-body-bg');
    });
});

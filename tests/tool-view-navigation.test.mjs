import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import {
    TOOL_VIEW_NAV_CSS_VERSION,
    partitionToolViewNavigation,
    renderToolViewNavigation
} from '../src/shared/tool-view-navigation.js';

describe('tool-view-navigation', () => {
    it('trennt Primäraktion, Hauptansichten und administrative Bereiche', () => {
        const sections = [
            {
                id: 'arbeit',
                label: '',
                items: [
                    { id: 'dashboard', label: 'Übersicht' },
                    { id: 'liste', label: 'Liste' },
                    { id: 'antrag', label: 'Antrag stellen' }
                ]
            },
            {
                id: 'auswertung',
                label: 'Auswertung',
                items: [{ id: 'export', label: 'Export' }]
            },
            {
                id: 'system',
                label: 'System',
                items: [{ id: 'einrichtung', label: 'Systemadministration' }]
            }
        ];
        const result = partitionToolViewNavigation(sections, {
            primaryActionIds: ['antrag']
        });
        expect(result.primary.map((view) => view.id)).toEqual(['dashboard', 'liste']);
        expect(result.overflow.map((view) => view.id)).toEqual(['export', 'einrichtung']);
    });

    it('behält bestehende View-Attribute, Badge und aktive View im Markup', () => {
        const html = renderToolViewNavigation({
            sections: [
                {
                    id: 'arbeit',
                    items: [
                        { id: 'meine', label: 'Meine Anträge', icon: 'bi-person' },
                        { id: 'freigabe', label: 'Entscheidungen', icon: 'bi-check2' }
                    ]
                },
                {
                    id: 'system',
                    items: [{ id: 'einrichtung', label: 'System', icon: 'bi-gear' }]
                }
            ],
            activeView: 'freigabe',
            dataViewAttribute: 'data-fr-view',
            label: 'Freistellungsansichten',
            prefix: 'fr',
            badgeForView: (view) => (view.id === 'freigabe' ? 3 : '')
        });
        expect(html).toContain('data-fr-view="meine"');
        expect(html).toContain('data-fr-view="freigabe"');
        expect(html).toContain('data-fr-view="einrichtung"');
        expect(html).toContain('class="tool-view-nav__button is-active"');
        expect(html).toContain('class="tool-view-nav__badge">3</span>');
        expect(html).toContain('id="frViewMore"');
        expect(html).toContain('hidden><button type="button"');
        expect(html).toContain(
            'role="group" aria-label="Weitere Ansichten: Freistellungsansichten"'
        );
    });

    it('beide Freistellungs-Piloten rendern die gemeinsame View-Leiste ohne zweite Sidebar', () => {
        const fr = readFileSync(
            new URL('../src/tools/freistellung-planer/freistellung-planer-ui.js', import.meta.url),
            'utf8'
        );
        const lfr = readFileSync(
            new URL('../src/tools/lehrer-freistellung-planer/lfr-ui.js', import.meta.url),
            'utf8'
        );
        for (const source of [fr, lfr]) {
            expect(source).toContain('tool-shell-single');
            expect(source).toContain('renderToolViewNavigation');
            expect(source).not.toContain('<aside class="fr-nav"');
        }
    });

    it('alle Phase-5-Werkzeuge verwenden das gemeinsame Single-Shell-Muster', () => {
        const paths = [
            '../src/tools/schularbeiten-planer/schularbeiten-planer-ui.js',
            '../src/tools/schulaktivitaeten-planer/schulaktivitaeten-planer-ui.js',
            '../src/tools/projektwochen/projektwochen-ui.js',
            '../src/tools/srdp-anmeldung/srdp-anmeldung-ui.js',
            '../src/tools/wahlfach-zuteilung/wahlfach-zuteilung-ui.js',
            '../src/tools/einsammler/einsammler-ui.js',
            '../src/tools/elternbrief/elternbrief-ui.js',
            '../src/tools/krankmeldung/krankmeldung-ui.js',
            '../src/tools/kollegium-umfragen/kollegium-umfragen-ui.js',
            '../src/tools/termine-hub/termine-hub-ui.js',
            '../src/tools/aufgaben/aufgaben-ui.js',
            '../src/tools/technik-meldungen/technik-meldungen-ui.js',
            '../src/tools/raumplan/raumplan-ui.js',
            '../src/tools/ausgaben/ausgaben-ui.js',
            '../src/tools/teams-antrag/teams-antrag-ui.js'
        ];
        for (const path of paths) {
            const source = readFileSync(new URL(path, import.meta.url), 'utf8');
            expect(source, path).toContain('tool-shell-single');
            expect(source, path).toContain('renderToolViewNavigation');
        }
    });

    it('enthält fokussierbare und High-Contrast-Navigation', () => {
        const css = readFileSync(
            new URL('../src/shared/tool-view-navigation.css', import.meta.url),
            'utf8'
        );
        expect(css).toContain(':focus-visible');
        expect(css).toContain('forced-colors: active');
        expect(css).toContain('@media (max-width: 720px)');
    });

    it('invalidiert alte CSS-Caches und setzt die Einspaltigkeit sofort per Critical CSS', () => {
        const source = readFileSync(
            new URL('../src/shared/tool-view-navigation.js', import.meta.url),
            'utf8'
        );
        expect(TOOL_VIEW_NAV_CSS_VERSION).toBeGreaterThan(1);
        expect(source).toContain('ms365-tool-view-navigation-critical-css');
        expect(source).toContain('grid-template-columns:minmax(0,1fr)!important');
        expect(source).toContain("'src/shared/tool-view-navigation.css?v='");
    });

    it('schließt globale Single-Shells aus allen Legacy-Zweispaltenregeln aus', () => {
        const cssFiles = [
            '../src/shared/shell-fluent.css',
            '../src/shared/portal-workspace-shell.css',
            '../src/shared/planner-apps-theme.css'
        ];
        for (const path of cssFiles) {
            const css = readFileSync(new URL(path, import.meta.url), 'utf8');
            expect(css, path).toContain(':not(.tool-shell-single)');
        }
    });
});

import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import {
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
        expect(html).toContain('id="frViewMore" hidden');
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
});

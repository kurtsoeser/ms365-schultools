import { describe, it, expect } from 'vitest';
import {
    buildStammdatenPreviewModels,
    renderStammdatenPreviewHtml
} from '../src/tools/sharepoint/sharepoint-liste-stammdaten-preview.js';

describe('sharepoint-liste-stammdaten-preview', () => {
    it('baut Modelle nur für gewählte Listen', () => {
        const models = buildStammdatenPreviewModels(
            {
                students: [{ name: 'Ada', klasse: '5A', email: 'ada@schule.at' }],
                teachers: [{ name: 'Kurt', code: 'KUR', email: 'kurt@schule.at' }],
                subjects: [{ code: 'M', name: 'Mathe' }],
                classes: [{ code: '5A', name: '5A' }],
                arges: []
            },
            { schueler: true, lehrer: true, faecher: false },
            { schueler: 'Schülerinnen', lehrer: 'Lehrerinnen' },
            { maxRows: 8 }
        );
        expect(models.map((m) => m.key)).toEqual(['schueler', 'lehrer']);
        expect(models[0].total).toBe(1);
        expect(models[1].rows[0][1]).toBe('KUR');
    });

    it('rendert leere Auswahl als Hinweis', () => {
        const html = renderStammdatenPreviewHtml([]);
        expect(html).toMatch(/Keine Liste gewählt/);
    });

    it('rendert Vorschau-Tabellen', () => {
        const html = renderStammdatenPreviewHtml([
            {
                key: 'faecher',
                title: 'Fächer',
                columns: ['Bezeichnung', 'Kürzel'],
                rows: [['Mathe', 'M']],
                total: 1,
                emptyHint: 'Keine Fächer'
            }
        ]);
        expect(html).toMatch(/tm-list-preview/);
        expect(html).toMatch(/Mathe/);
        expect(html).toMatch(/Fächer/);
    });
});

import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
    buildTeacherLookupFromList,
    enrichBelegungRowsInPlace
} from '../src/shared/unterrichtsbelegung-teacher-enrich-logic.js';
import {
    applyTeamNamesToBelegungRows,
    belegungRowReadyForTeamName
} from '../src/shared/unterrichtsbelegung-team-names.js';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

describe('unterrichtsbelegung teacher enrich', () => {
    it('füllt fehlendes Kürzel aus der Lehrerliste per E-Mail', () => {
        const lookup = buildTeacherLookupFromList([
            { code: 'MAY', email: 'brian.may@schule.at', name: 'Brian May' }
        ]);
        const { rows, changed } = enrichBelegungRowsInPlace(
            [{ klasse: '1A', fach: 'D', lehrerEmail: 'brian.may@schule.at', lehrerCode: '' }],
            lookup
        );
        expect(changed).toBe(1);
        expect(rows[0].lehrerCode).toBe('MAY');
        expect(rows[0].lehrerName).toBe('Brian May');
    });
});

describe('unterrichtsbelegung team names', () => {
    it('erzeugt Teamnamen und Gruppenmail nur für bereite Zeilen ohne Name', () => {
        expect(
            belegungRowReadyForTeamName({ klasse: '1A', fach: 'D', lehrerCode: 'MAY' })
        ).toBe(true);
        expect(belegungRowReadyForTeamName({ klasse: '1A', fach: '', lehrerCode: 'MAY' })).toBe(
            false
        );

        const { rows, filled, skipped } = applyTeamNamesToBelegungRows(
            [
                { klasse: '1A', fach: 'D', lehrerCode: 'MAY' },
                { klasse: '1A', fach: 'E', lehrerCode: 'MAY', teamName: 'Schon da', gruppenmail: 'schon-da' },
                { klasse: '2B', fach: '', lehrerCode: 'X' }
            ],
            { yearPrefix: 'SJ26-27', onlyMissing: true }
        );
        expect(filled).toBe(1);
        expect(skipped).toBe(1);
        expect(rows[0].teamName).toBe('SJ26-27 | 1A | D');
        expect(rows[0].gruppenmail).toBe('sj26-27-1a-d');
        expect(rows[1].teamName).toBe('Schon da');
    });
});

describe('lehrer-je-klasse wiring', () => {
    it('nutzt Kürzel-Label und Teamnamen-Brücke', () => {
        const panel = readFileSync(join(root, 'src/shared/tenant-panel-klassenlehrer-ui.js'), 'utf8');
        const html = readFileSync(join(root, 'tenant.html'), 'utf8');
        expect(panel).toContain("'Kürzel'");
        expect(panel).toContain('<th>Kürzel</th>');
        expect(panel).not.toContain('>Account<');
        expect(panel).toContain('applyTeamNamesToBelegungRows');
        expect(panel).toContain('enrichBelegungRowsInPlace');
        expect(html).toContain('id="tenantKlassenlehrerGenerateTeamNames"');
        expect(html).toContain('id="tenantKlassenlehrerOpenUnterrichtsteams"');
        expect(html).toContain('<th>Kürzel</th>');
    });
});

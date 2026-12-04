import { describe, it, expect } from 'vitest';
import {
    toGraphLocalDateTime,
    buildFkOutlookEventBody
} from '../src/tools/foerderkurse-planer/foerderkurse-planer-calendar-sync.js';

describe('foerderkurse calendar sync', () => {
    it('toGraphLocalDateTime normalisiert datetime-local', () => {
        expect(toGraphLocalDateTime('2026-12-04T14:00')).toBe('2026-12-04T14:00:00');
        expect(toGraphLocalDateTime('2026-12-04T14:00:30')).toBe('2026-12-04T14:00:30');
        expect(toGraphLocalDateTime('')).toBe('');
    });

    it('buildFkOutlookEventBody setzt Subject und Vienna-TZ', () => {
        const body = buildFkOutlookEventBody(
            {
                antragId: 'FK-1',
                fach: 'M',
                klasse: '3AK',
                trainingslehrerName: 'TL',
                fachlehrerEmail: 'fl@schule.at'
            },
            { index: 1, start: '2026-12-04T14:00', ende: '2026-12-04T15:00' }
        );
        expect(body.subject).toMatch(/Förderkurs/);
        expect(body.subject).toMatch(/Termin 1/);
        expect(body.start.timeZone).toBe('Europe/Vienna');
        expect(body.start.dateTime).toBe('2026-12-04T14:00:00');
        expect(body.end.dateTime).toBe('2026-12-04T15:00:00');
        expect(body.categories).toContain('Förderkurs');
        expect(body.responseRequested).toBe(false);
    });
});

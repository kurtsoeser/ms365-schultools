import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
    existingBookingServiceModel,
    parseBookingsDurationMinutes
} from '../src/tools/elternsprechtag-bookings/elternsprechtag-bookings-logic.js';
import {
    normalizeElternsprechtagPermissions,
    summarizeElternsprechtagPermissions
} from '../src/tools/elternsprechtag-bookings/elternsprechtag-permissions.js';

const projectRoot = join(dirname(fileURLToPath(import.meta.url)), '..');

describe('Elternsprechtag bestehende Bookings-Seiten', () => {
    it('normalisiert Rechte-Ebenen für Vollzugriff, Lesen und eigene Zeilen', () => {
        const perms = normalizeElternsprechtagPermissions({
            adminGroups: ['Direktion'],
            adminUsers: ['it@schule.at'],
            readGroups: ['Lehrkräfte'],
            readUsers: ['sekretariat@schule.at'],
            ownUsers: ['lehrkraft@schule.at'],
            ownItemLevel: true
        });
        expect(summarizeElternsprechtagPermissions(perms)).toEqual({
            adminCount: 2,
            readCount: 2,
            ownCount: 1,
            ownItemLevel: true
        });
    });

    it('liest die Dauer eines bestehenden Dienstes', () => {
        expect(parseBookingsDurationMinutes('PT10M')).toBe(10);
        expect(parseBookingsDurationMinutes('PT15M')).toBe(15);
        expect(parseBookingsDurationMinutes('P1D')).toBe(null);
    });

    it('übernimmt Name, Datum, Zeitfenster, Dauer und Mitarbeiter eines bestehenden Dienstes', () => {
        const model = existingBookingServiceModel({
            id: 'service-123',
            displayName: 'Termin Elternsprechtag 2026',
            defaultDuration: 'PT10M',
            webUrl: 'https://outlook.office.com/book/Elternsprechtag/',
            staffMemberIds: ['staff-1', 'staff-2'],
            schedulingPolicy: {
                customAvailabilities: [
                    {
                        startDate: '2026-03-18',
                        endDate: '2026-03-18',
                        businessHours: [
                            {
                                day: 'wednesday',
                                timeSlots: [
                                    { startTime: '15:00:00.0000000', endTime: '19:00:00.0000000' }
                                ]
                            }
                        ]
                    }
                ]
            }
        });
        expect(model.serviceId).toBe('service-123');
        expect(model.name).toBe('Termin Elternsprechtag 2026');
        expect(model.date).toBe('2026-03-18');
        expect(model.start).toBe('15:00');
        expect(model.end).toBe('19:00');
        expect(model.duration).toBe(10);
        expect(model.staffMemberIds).toEqual(['staff-1', 'staff-2']);
        expect(model.webUrl).toBe('https://outlook.office.com/book/Elternsprechtag/');
        expect(model.allowStaffSelection).toBe(true);
        expect(model.maximumAttendeesCount).toBe(1);
        expect(model.customQuestions).toEqual([]);
    });

    it('liefert ein leeres, aber stabiles Modell bei unvollständigem Dienst', () => {
        const model = existingBookingServiceModel(null);
        expect(model.serviceId).toBe('');
        expect(model.name).toBe('');
        expect(model.date).toBe('');
        expect(model.duration).toBe(null);
        expect(model.staffMemberIds).toEqual([]);
        expect(model.customQuestions).toEqual([]);
    });

    it('liest Zusatzfelder und Pflichtstatus eines bestehenden Dienstes', () => {
        const model = existingBookingServiceModel(
            {
                id: 'service-789',
                displayName: 'Elternsprechtag',
                defaultDuration: 'PT10M',
                customQuestions: [
                    { questionId: 'q-kind', isRequired: true },
                    { questionId: 'q-class', isRequired: true },
                    { questionId: 'q-note', isRequired: false }
                ]
            },
            [
                { id: 'q-kind', displayName: 'Nachname (Kind)', answerInputType: 'text' },
                { id: 'q-class', displayName: 'Klasse', answerInputType: 'radioButton', answerOptions: ['1AK', '1BK'] },
                { id: 'q-note', displayName: 'Anmerkungen', answerInputType: 'text' }
            ]
        );
        expect(model.customQuestions).toEqual([
            {
                questionId: 'q-kind',
                displayName: 'Nachname (Kind)',
                answerInputType: 'text',
                answerOptions: [],
                isRequired: true
            },
            {
                questionId: 'q-class',
                displayName: 'Klasse',
                answerInputType: 'radioButton',
                answerOptions: ['1AK', '1BK'],
                isRequired: true
            },
            {
                questionId: 'q-note',
                displayName: 'Anmerkungen',
                answerInputType: 'text',
                answerOptions: [],
                isRequired: false
            }
        ]);
    });

    it('bindet eine Systemadministration mit fünf Tabs und sichtbarer Wartungs-Liste ein', () => {
        const html = readFileSync(join(projectRoot, 'tools/elternsprechtag-bookings.html'), 'utf8');
        expect(html).toContain('data-es-sys-panel="site"');
        expect(html).toContain('data-es-sys-panel="perms"');
        expect(html).toContain('data-es-sys-panel="kalender"');
        expect(html).toContain('data-es-sys-panel="wartung"');
        expect(html).toContain('data-es-sys-panel="danger"');
        expect(html).toContain('esSysPanel-wartung');
        expect(html).toContain('esBtnListCheck');
        expect(html).toContain('Elternsprechtag-Termine');
        expect(html).toContain('esPermAdmin');
        expect(html).toContain('esPermRead');
        expect(html).toContain('esPermOwn');
        expect(html).toContain('esPermOwnItemLevel');
        expect(html).toContain('esPermApply');
        expect(html).not.toContain('esExecutionPanel');
    });
});

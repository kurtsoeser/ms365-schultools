import { describe, expect, it } from 'vitest';
import {
    localPartFromEmailPatternId,
    serializeEmailBuilderPattern,
    defaultEmailBuilderPattern
} from '../src/shared/person-email-pattern-logic.js';

describe('person-email-pattern-logic', () => {
    it('Preset vorname.nachname', () => {
        expect(
            localPartFromEmailPatternId('vorname.nachname', {
                vorname: 'Max',
                nachname: 'Mustermann',
                firstNameMode: 'first'
            })
        ).toBe('max.mustermann');
    });

    it('Preset kuerzel.nachname', () => {
        expect(
            localPartFromEmailPatternId('kuerzel.nachname', {
                vorname: 'Anna',
                nachname: 'Beispiel',
                kuerzel: 'BME',
                firstNameMode: 'first'
            })
        ).toBe('bme.beispiel');
    });

    it('Builder: kuerzel + punkt + nachname', () => {
        const id = serializeEmailBuilderPattern([
            { type: 'kuerzel' },
            { type: 'sep', value: '.' },
            { type: 'nachname' }
        ]);
        expect(
            localPartFromEmailPatternId(id, {
                vorname: 'X',
                nachname: 'Muster',
                kuerzel: 'MU',
                firstNameMode: 'first'
            })
        ).toBe('mu.muster');
    });

    it('default builder entspricht vorname.nachname', () => {
        const id = serializeEmailBuilderPattern(defaultEmailBuilderPattern());
        expect(
            localPartFromEmailPatternId(id, {
                vorname: 'Lisa',
                nachname: 'Huber',
                firstNameMode: 'first'
            })
        ).toBe('lisa.huber');
    });

    it('Preset nachname.v3 (Nachname + 3 Buchstaben Vorname)', () => {
        expect(
            localPartFromEmailPatternId('nachname.v3', {
                vorname: 'Lisa',
                nachname: 'Huber',
                firstNameMode: 'first'
            })
        ).toBe('huber.lis');
    });

    it('Builder: nachname + punkt + v3', () => {
        const id = serializeEmailBuilderPattern([
            { type: 'nachname' },
            { type: 'sep', value: '.' },
            { type: 'v3' }
        ]);
        expect(
            localPartFromEmailPatternId(id, {
                vorname: 'Maximilian',
                nachname: 'Mustermann',
                firstNameMode: 'first'
            })
        ).toBe('mustermann.max');
    });
});

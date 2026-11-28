import { describe, it, expect } from 'vitest';
import {
    keyAppearsAsToken,
    suggestTenantGroupForUnitFromList
} from '../src/tools/schulstruktur-sync/schulstruktur-sync-match.js';

/** Einfacher deterministischer PRNG (xorshift). */
function makeRng(seed) {
    let s = seed >>> 0 || 1;
    return function next() {
        s ^= s << 13;
        s ^= s >>> 17;
        s ^= s << 5;
        return (s >>> 0) / 0xffffffff;
    };
}

function randomClassCode(rng) {
    const n = 1 + Math.floor(rng() * 12);
    const letter = String.fromCharCode(65 + Math.floor(rng() * 26));
    return String(n) + letter;
}

describe('Match Property-Tests (Klassenkürzel)', () => {
    it('keyAppearsAsToken: N niemals Token in (N*10+x)A', () => {
        for (let n = 1; n <= 9; n++) {
            const needle = String(n) + 'a';
            const hay = 'klasse ' + String(n) + '1a';
            expect(keyAppearsAsToken(hay, needle)).toBe(false);
        }
    });

    it('Zahlenfalle: 1–9 + Buchstabe matcht nicht 1x + Buchstabe', () => {
        const letters = 'ABCDEFGHJKLMNPRSTUVWXYZ';
        for (let n = 1; n <= 9; n++) {
            for (let li = 0; li < letters.length; li++) {
                const L = letters[li];
                const short = String(n) + L;
                const longNum = String(n) + '1' + L; // z. B. 1A → 11A
                const groups = [{ id: 'long', bezeichnung: 'Klasse ' + longNum, alias: longNum.toLowerCase() }];
                expect(suggestTenantGroupForUnitFromList({ bezeichnung: short }, groups)).toBe('');
            }
        }
    });

    it('Token-Match findet Klasse NA in „Klasse NA“ eindeutig', () => {
        const rng = makeRng(7);
        for (let i = 0; i < 40; i++) {
            const code = randomClassCode(rng);
            const groups = [
                { id: 'g', bezeichnung: 'Klasse ' + code, alias: code.toLowerCase() },
                { id: 'x', bezeichnung: 'Andere', alias: '' }
            ];
            expect(suggestTenantGroupForUnitFromList({ bezeichnung: code }, groups)).toBe('g');
        }
    });
});

describe('K1 Regressionstests für Gruppen-Matching', () => {
    it.each([
        ['1A', '11A'],
        ['1A', '1AB'],
        ['2B', '12B'],
        ['1AB', '11AB'],
        ['Lehrer', 'Lehrerzimmer'],
        ['Robot', 'Robotik-Team']
    ])('ordnet %s nicht aufgrund einer Teilzeichenfolge %s zu', (unit, group) => {
        expect(suggestTenantGroupForUnitFromList(
            { bezeichnung: unit },
            [{ id: 'g', bezeichnung: `Klasse ${group}`, alias: group }]
        )).toBe('');
    });

    it('findet die richtige Gruppe trotz ähnlich benannter Kandidaten', () => {
        const groups = [
            { id: 'g11', bezeichnung: 'Klasse 11A', alias: '11a' },
            { id: 'g1', bezeichnung: 'Klasse 1A', alias: '1a' },
            { id: 'g1ab', bezeichnung: 'Klasse 1AB', alias: '1ab' }
        ];
        expect(suggestTenantGroupForUnitFromList({ bezeichnung: '  1a  ' }, groups)).toBe('g1');
    });

    it('behält normalisierte exakte Namen, Aliase und eindeutige Tokens bei', () => {
        expect(suggestTenantGroupForUnitFromList(
            { bezeichnung: '  1a ' }, [{ id: 'g', bezeichnung: ' 1A ', alias: '' }]
        )).toBe('g');
        expect(suggestTenantGroupForUnitFromList(
            { bezeichnung: ' 1a ' }, [{ id: 'g', bezeichnung: 'Klasse', alias: '1A' }]
        )).toBe('g');
        expect(suggestTenantGroupForUnitFromList(
            { bezeichnung: ' robotik ' }, [{ id: 'g', bezeichnung: 'ARGE-Robotik', alias: '' }]
        )).toBe('g');
    });

    it('liefert bei mehrdeutigen Token-Treffern keinen Vorschlag', () => {
        expect(suggestTenantGroupForUnitFromList({ bezeichnung: 'Robotik' }, [
            { id: 'g1', bezeichnung: 'Team Robotik Nord' },
            { id: 'g2', bezeichnung: 'Team Robotik Süd' }
        ])).toBe('');
    });

    it('ignoriert leere, fehlende und nicht-textuelle Vergleichswerte', () => {
        const groups = [{ id: 'g', bezeichnung: '123', alias: '1A' }];
        for (const value of ['', '   ', null, undefined, 123, {}]) {
            expect(suggestTenantGroupForUnitFromList({ bezeichnung: value }, groups)).toBe('');
        }
        expect(suggestTenantGroupForUnitFromList(null, groups)).toBe('');
        expect(suggestTenantGroupForUnitFromList({ bezeichnung: '123' }, [
            null, { id: 'g', bezeichnung: 123, alias: 123 }
        ])).toBe('');
    });
});

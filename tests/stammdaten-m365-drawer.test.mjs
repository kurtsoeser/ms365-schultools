import { describe, it, expect } from 'vitest';
import { parseM365DeepLinkParam } from '../src/shared/stammdaten-m365-adapters.js';

describe('parseM365DeepLinkParam', () => {
    it('parses sammel kinds', () => {
        expect(parseM365DeepLinkParam('lehrer')).toEqual({ type: 'sammel', kind: 'lehrer' });
        expect(parseM365DeepLinkParam('schueler')).toEqual({ type: 'sammel', kind: 'schueler' });
        expect(parseM365DeepLinkParam('kv')).toEqual({ type: 'sammel', kind: 'kv' });
        expect(parseM365DeepLinkParam('klassenvorstaende')).toEqual({ type: 'sammel', kind: 'kv' });
    });

    it('parses school-wide kinds', () => {
        expect(parseM365DeepLinkParam('sga')).toEqual({ type: 'schoolWide', kind: 'sga' });
        expect(parseM365DeepLinkParam('sv')).toEqual({ type: 'schoolWide', kind: 'studentCouncil' });
    });

    it('parses catalog codes', () => {
        expect(parseM365DeepLinkParam('arge:DEMO')).toEqual({ type: 'arge', code: 'DEMO' });
        expect(parseM365DeepLinkParam('subject=MA')).toEqual({ type: 'subject', code: 'MA' });
        expect(parseM365DeepLinkParam('class:1A')).toEqual({ type: 'class', code: '1A' });
        expect(parseM365DeepLinkParam('unterrichtsteam:m:sj26-27-1a')).toEqual({
            type: 'unterrichtsteam',
            code: 'm:sj26-27-1a'
        });
        expect(parseM365DeepLinkParam('kursteam=abc')).toEqual({ type: 'unterrichtsteam', code: 'abc' });
    });

    it('parses audience shortcuts', () => {
        expect(parseM365DeepLinkParam('schulleitung')).toEqual({ type: 'audience', id: 'schulleitung' });
        expect(parseM365DeepLinkParam('verwaltung')).toEqual({ type: 'audience', id: 'verwaltung' });
    });

    it('returns null for empty', () => {
        expect(parseM365DeepLinkParam('')).toBeNull();
        expect(parseM365DeepLinkParam(null)).toBeNull();
    });
});

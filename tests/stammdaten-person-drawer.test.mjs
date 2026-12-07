import { describe, it, expect } from 'vitest';
import { parsePersonDeepLinkParam } from '../src/shared/stammdaten-person-adapters.js';

describe('parsePersonDeepLinkParam', () => {
    it('parses email forms', () => {
        expect(parsePersonDeepLinkParam('email:a@b.at')).toEqual({ type: 'email', email: 'a@b.at' });
        expect(parsePersonDeepLinkParam('mail=x@y.com')).toEqual({ type: 'email', email: 'x@y.com' });
        expect(parsePersonDeepLinkParam('dave@school.at')).toEqual({ type: 'email', email: 'dave@school.at' });
    });

    it('parses id forms', () => {
        expect(parsePersonDeepLinkParam('id:aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee')).toEqual({
            type: 'id',
            userId: 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
        });
        expect(parsePersonDeepLinkParam('user:11111111-2222-3333-4444-555555555555')).toEqual({
            type: 'id',
            userId: '11111111-2222-3333-4444-555555555555'
        });
    });

    it('returns null for empty', () => {
        expect(parsePersonDeepLinkParam('')).toBeNull();
        expect(parsePersonDeepLinkParam(null)).toBeNull();
    });
});

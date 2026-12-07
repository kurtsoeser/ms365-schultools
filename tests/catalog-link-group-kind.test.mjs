import { describe, expect, it, beforeEach } from 'vitest';

/**
 * Smoke: normalizeCatalogLink behält groupKind für ARGE/Fach.
 * Nutzt die Browser-IIFE über dynamisches Laden ist schwer – hier Spiegel der Normalisierung.
 */
import {
    inferClassGroupKind,
    normalizeClassGroupKind,
    classGroupKindIsImportOnly
} from '../src/shared/class-group-kind.js';

describe('catalogLinks groupKind (ARGE/Fach Phase 2)', () => {
    it('inferiert MESG und markiert Import-only', () => {
        const g = {
            id: 'g1',
            displayName: 'ARGE Sport',
            mailNickname: 'arge-sport',
            securityEnabled: true,
            mailEnabled: true,
            groupTypes: []
        };
        expect(inferClassGroupKind(g)).toBe('mailSecurity');
        expect(classGroupKindIsImportOnly(inferClassGroupKind(g))).toBe(true);
    });

    it('Legacy unified ohne groupKind bleibt write-back-fähig', () => {
        expect(normalizeClassGroupKind('') || 'unified').toBe('unified');
        expect(classGroupKindIsImportOnly('unified')).toBe(false);
    });
});

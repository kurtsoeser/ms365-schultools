import { describe, expect, it } from 'vitest';
import {
    classGroupKindAllowsWriteBack,
    classGroupKindIsImportOnly,
    classGroupKindLabel,
    inferClassGroupKind,
    normalizeClassGroupKind
} from '../src/shared/class-group-kind.js';

describe('class-group-kind', () => {
    it('normalisiert Aliase', () => {
        expect(normalizeClassGroupKind('mesg')).toBe('mailSecurity');
        expect(normalizeClassGroupKind('mail_security')).toBe('mailSecurity');
        expect(normalizeClassGroupKind('M365')).toBe('unified');
        expect(normalizeClassGroupKind('sg')).toBe('security');
        expect(normalizeClassGroupKind('dl')).toBe('distribution');
        expect(normalizeClassGroupKind('')).toBe('');
    });

    it('inferiert aus Graph-Gruppe', () => {
        expect(inferClassGroupKind({ groupTypes: ['Unified'], mailEnabled: true })).toBe('unified');
        expect(inferClassGroupKind({ securityEnabled: true, mailEnabled: true, groupTypes: [] })).toBe(
            'mailSecurity'
        );
        expect(inferClassGroupKind({ securityEnabled: true, mailEnabled: false, groupTypes: [] })).toBe(
            'security'
        );
        expect(inferClassGroupKind({ securityEnabled: false, mailEnabled: true, groupTypes: [] })).toBe(
            'distribution'
        );
        expect(inferClassGroupKind({ groupKind: 'mesg' })).toBe('mailSecurity');
    });

    it('Write-back nur für Unified / Legacy-leer', () => {
        expect(classGroupKindAllowsWriteBack('unified')).toBe(true);
        expect(classGroupKindAllowsWriteBack('')).toBe(true);
        expect(classGroupKindAllowsWriteBack('mailSecurity')).toBe(false);
        expect(classGroupKindIsImportOnly('mailSecurity')).toBe(true);
        expect(classGroupKindIsImportOnly('unified')).toBe(false);
        expect(classGroupKindLabel('mailSecurity')).toContain('E-Mail');
    });
});

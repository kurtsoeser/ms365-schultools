import { describe, expect, it } from 'vitest';
import {
    ensureTableColumnResize,
    wireTableColumnResize,
    initTableColumnResize
} from '../src/shared/table-column-resize.js';

describe('table-column-resize', () => {
    it('exportiert die zentrale API', () => {
        expect(typeof ensureTableColumnResize).toBe('function');
        expect(typeof wireTableColumnResize).toBe('function');
        expect(typeof initTableColumnResize).toBe('function');
    });

    it('toleriert fehlende Tabelle', () => {
        expect(() => ensureTableColumnResize(null)).not.toThrow();
        expect(() => ensureTableColumnResize(undefined)).not.toThrow();
    });
});

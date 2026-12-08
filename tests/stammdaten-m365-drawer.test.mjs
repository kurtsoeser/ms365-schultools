import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, it, expect } from 'vitest';
import { parseM365DeepLinkParam } from '../src/shared/stammdaten-m365-adapters.js';

const projectRoot = join(dirname(fileURLToPath(import.meta.url)), '..');

function read(rel) {
    return readFileSync(join(projectRoot, rel), 'utf8');
}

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

describe('Stammdaten-M365-Drawer Sync', () => {
    it('hängt Sync-Controller und Live-Callbacks ein', () => {
        const drawer = read('src/shared/stammdaten-m365-drawer.js');
        expect(drawer).toContain('createDrawerSyncController');
        expect(drawer).toContain('onSyncPreview');
        expect(drawer).toContain('onImportMembers');
        expect(drawer).toContain('onMembershipReview');
        expect(drawer).toContain('importKind');

        const sync = read('src/shared/stammdaten-m365-drawer-sync.js');
        expect(sync).toContain('createDrawerSyncController');
        expect(sync).toContain('runSyncPreview');
        expect(sync).toContain('runImportMembers');
        expect(sync).toContain('openMembershipImportDialog');
        expect(sync).toContain('createMembershipReview');
    });

    it('setzt importKind für Sammel- und ARGE-Adapter', () => {
        const adapters = read('src/shared/stammdaten-m365-adapters.js');
        expect(adapters).toContain("importKind: k === 'schueler' ? 'schueler' : 'lehrer'");
        expect(adapters).toContain("importKind: 'lehrer'");
        expect(adapters).toContain("importKind: 'schueler'");
        expect(adapters).toContain("importKind: 'verwaltung'");
        expect(adapters).toContain('importMembers: true');
    });
});

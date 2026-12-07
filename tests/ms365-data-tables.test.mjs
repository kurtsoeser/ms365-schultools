import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

describe('ms365 data tables', () => {
    it('kennt die zentralen Planer-/Tool-Tabellenklassen', () => {
        const src = readFileSync(join(root, 'src/shared/table-column-resize.js'), 'utf8');
        for (const cls of [
            'fr-table',
            'lfr-table',
            'akt-table',
            'sa-table',
            'srdp-table',
            'pw-table',
            'ein-table',
            'eb-table',
            'km-table',
            'wz-table',
            'teachers-table',
            'slg-deviation-table',
            'ktpl-diff-table'
        ]) {
            expect(src).toContain('table.' + cls);
        }
        expect(src).toContain('.table-container > table');
        expect(src).not.toContain('table.pw-plan');
        expect(src).not.toContain('table.pw-cal');
    });

    it('bootet über Auth-UI und Tool-Chrome', () => {
        const auth = readFileSync(join(root, 'src/shared/msal-auth-ui.js'), 'utf8');
        const chrome = readFileSync(join(root, 'src/shared/app-tool-chrome.js'), 'utf8');
        expect(auth).toContain('ms365-data-tables-boot.js');
        expect(chrome).toContain('ms365-data-tables-boot.js');
    });

    it('lädt Shared-CSS über app.css', () => {
        const css = readFileSync(join(root, 'app.css'), 'utf8');
        expect(css).toContain("ms365-data-tables.css");
    });
});

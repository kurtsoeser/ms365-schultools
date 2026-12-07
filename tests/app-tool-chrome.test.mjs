import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { isDashboardBackLink } from '../src/shared/app-tool-chrome.js';

describe('app-tool-chrome', () => {
    it('erkennt Dashboard-Zurück-Links', () => {
        const a = { getAttribute: (k) => (k === 'href' ? '../index.html' : ''), textContent: ' Dashboard ' };
        expect(isDashboardBackLink(a)).toBe(true);
    });

    it('lehnt andere index-Links ab', () => {
        const a = { getAttribute: (k) => (k === 'href' ? '../index.html#werkzeuge' : ''), textContent: 'Werkzeuge' };
        expect(isDashboardBackLink(a)).toBe(false);
    });

    it('IT-Shell: Zwischen-Nav wird zur Aktionsleiste, Pair-Pillen entfallen', () => {
        const js = fs.readFileSync(path.resolve('src/shared/app-tool-chrome.js'), 'utf8');
        const css = fs.readFileSync(path.resolve('src/shared/app-tool-chrome.css'), 'utf8');
        expect(js).toContain('promoteToolActionRail');
        expect(js).toContain('isItWorkspaceShell');
        expect(js).toContain('isMembershipToolPage');
        expect(js).toMatch(/isCompactChromeHost[\s\S]*ensureToolPairLink/);
        expect(css).toContain('tm-act-rail');
        expect(css).toContain('body.it-workspace-shell .header.app-tool-chrome .app-tool-chrome__nav');
    });

    it('MS365-Mitgliedschaft: keine Header-Aktionsleiste, kein Dashboard/Zur-Anwendung', () => {
        const js = fs.readFileSync(path.resolve('src/shared/app-tool-chrome.js'), 'utf8');
        expect(js).toContain('data-ms365-membership-rail-omitted');
        const files = [
            'tools/schueler-lehrer-gruppen.html',
            'tools/verwaltung.html',
            'tools/klassenvorstaende.html',
            'tools/arge-fachgruppen.html'
        ];
        files.forEach((file) => {
            const html = fs.readFileSync(path.resolve(file), 'utf8');
            expect(html, file).not.toContain('tm-act-rail');
            expect(html, file).not.toMatch(/Zur Anwendung/i);
            expect(html, file).not.toMatch(/<a[^>]*>[\s\S]*Dashboard[\s\S]*<\/a>/i);
        });
        const slgJs = fs.readFileSync(path.resolve('src/tools/schueler-lehrer-gruppen/slg-gruppenverwaltung.js'), 'utf8');
        expect(slgJs).not.toContain('toolbar.appendChild');
        expect(slgJs).not.toContain('id = \'slgSwitchToolLink\'');
        expect(slgJs).not.toContain('id = "slgSwitchToolLink"');
    });
});

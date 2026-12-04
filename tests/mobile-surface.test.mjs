import { describe, expect, it, vi, afterEach } from 'vitest';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { resolveCalMode, MS365_CAL_PHONE_MQ } from '../src/shared/ms365-calendar-shell.js';
import { applyTableDataLabels, MS_PHONE_MQ } from '../src/shared/mobile-surface.js';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

describe('mobile foundation', () => {
    afterEach(() => {
        vi.unstubAllGlobals();
    });

    it('exposes matching phone media queries', () => {
        expect(MS_PHONE_MQ).toBe('(max-width: 720px)');
        expect(MS365_CAL_PHONE_MQ).toBe('(max-width: 720px)');
    });

    it('resolveCalMode keeps stored preference', () => {
        expect(resolveCalMode('week', { fallback: 'month' })).toBe('week');
        expect(resolveCalMode('month', { fallback: 'agenda' })).toBe('month');
        expect(resolveCalMode('agenda')).toBe('agenda');
    });

    it('resolveCalMode falls back without matchMedia to desktop default', () => {
        expect(resolveCalMode(null, { fallback: 'month' })).toBe('month');
        expect(resolveCalMode('', { fallback: 'week' })).toBe('week');
    });

    it('resolveCalMode prefers agenda on phone when nothing stored', () => {
        vi.stubGlobal('window', {
            matchMedia: (q) => ({
                matches: q === '(max-width: 720px)',
                addEventListener() {},
                addListener() {}
            })
        });
        expect(resolveCalMode(null, { fallback: 'month' })).toBe('agenda');
        expect(resolveCalMode('bogus', { fallback: 'week' })).toBe('agenda');
    });

    it('design tokens define canonical breakpoints', () => {
        const css = readFileSync(join(root, 'src/shared/design-tokens.css'), 'utf8');
        expect(css).toMatch(/--bp-phone:\s*720px/);
        expect(css).toMatch(/--bp-drawer:\s*900px/);
        expect(css).toMatch(/--bp-tablet:\s*1100px/);
    });

    it('app.css imports mobile-surface', () => {
        const css = readFileSync(join(root, 'app.css'), 'utf8');
        expect(css).toMatch(/mobile-surface\.css/);
    });

    it('portal drawer CSS does not force 42vh on is-drawer', () => {
        const css = readFileSync(join(root, 'src/shared/portal-workspace-shell.css'), 'utf8');
        expect(css).toMatch(/\.portal-workspace-shell__rail:not\(\.is-drawer\)/);
        expect(css).toMatch(/\.portal-workspace-shell__rail\.is-drawer/);
    });

    it('collapses dash-portal-shell to one column on mobile', () => {
        const css = readFileSync(join(root, 'src/shared/shell-fluent.css'), 'utf8');
        expect(css).toMatch(
            /@media \(max-width: 900px\)[\s\S]*\.dash-portal-shell\s*\{[\s\S]*grid-template-columns:\s*minmax\(0,\s*1fr\)/
        );
    });

    it('applyTableDataLabels copies thead into data-label', () => {
        const td1 = { tagName: 'TD', attrs: {}, hasAttribute(n) { return n in this.attrs; }, setAttribute(n, v) { this.attrs[n] = v; }, getAttribute(n) { return this.attrs[n]; } };
        const td2 = { tagName: 'TD', attrs: {}, hasAttribute(n) { return n in this.attrs; }, setAttribute(n, v) { this.attrs[n] = v; }, getAttribute(n) { return this.attrs[n]; } };
        const tr = { children: [td1, td2] };
        const table = {
            tagName: 'TABLE',
            querySelectorAll(sel) {
                if (sel === 'thead th') {
                    return [{ textContent: 'Titel' }, { textContent: 'Status' }];
                }
                if (sel === 'tbody tr') return [tr];
                return [];
            }
        };
        applyTableDataLabels(table);
        expect(td1.getAttribute('data-label')).toBe('Titel');
        expect(td2.getAttribute('data-label')).toBe('Status');
    });
});

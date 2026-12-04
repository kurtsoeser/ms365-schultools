import { afterEach, describe, expect, it, vi } from 'vitest';
import { readFileSync } from 'node:fs';
import {
    WORKSPACE_DRAWER_BREAKPOINT,
    createWorkspaceNavigationRail,
    shouldUseWorkspaceDrawer,
    workspaceNavigationClassNames
} from '../src/shared/workspace-navigation-shell.js';

function fakeElement(tagName) {
    return {
        tagName: String(tagName).toUpperCase(),
        id: '',
        className: '',
        textContent: '',
        href: '',
        children: [],
        attributes: {},
        appendChild(child) {
            this.children.push(child);
            return child;
        },
        setAttribute(name, value) {
            this.attributes[name] = String(value);
        }
    };
}

describe('workspace-navigation-shell', () => {
    afterEach(() => {
        vi.unstubAllGlobals();
    });

    it('uses the drawer at the shared breakpoint and keeps wide layouts inline', () => {
        expect(shouldUseWorkspaceDrawer(WORKSPACE_DRAWER_BREAKPOINT - 1)).toBe(true);
        expect(shouldUseWorkspaceDrawer(WORKSPACE_DRAWER_BREAKPOINT)).toBe(true);
        expect(shouldUseWorkspaceDrawer(WORKSPACE_DRAWER_BREAKPOINT + 1)).toBe(false);
    });

    it('derives the same structure for portal and IT prefixes', () => {
        expect(workspaceNavigationClassNames('portal-workspace-shell')).toEqual({
            rail: 'portal-workspace-shell__rail',
            brand: 'portal-workspace-shell__brand',
            home: 'portal-workspace-shell__home',
            nav: 'portal-workspace-shell__nav'
        });
        expect(workspaceNavigationClassNames('it-workspace-shell')).toEqual({
            rail: 'it-workspace-shell__rail',
            brand: 'it-workspace-shell__brand',
            home: 'it-workspace-shell__home',
            nav: 'it-workspace-shell__nav'
        });
    });

    it('creates one shared rail shape with mode-specific classes', () => {
        vi.stubGlobal('document', {
            createElement: fakeElement
        });
        const view = createWorkspaceNavigationRail({
            prefix: 'portal-workspace-shell',
            id: 'portalWorkspaceRail',
            navId: 'portalWorkspaceNav',
            ariaLabel: 'Portal-Menü',
            navAriaLabel: 'Portal-Bereiche',
            homeHref: '../index.html',
            homeLabel: 'Portal'
        });
        expect(view.rail.className).toBe(
            'workspace-navigation portal-workspace-shell__rail'
        );
        expect(view.brand.className).toContain('workspace-navigation__brand');
        expect(view.home.className).toContain('portal-workspace-shell__home');
        expect(view.nav.id).toBe('portalWorkspaceNav');
        expect(view.nav.attributes['aria-label']).toBe('Portal-Bereiche');
        expect(view.rail.children).toEqual([view.brand, view.nav]);
    });

    it('provides focus and system-color fallbacks for the drawer', () => {
        const css = readFileSync(
            new URL('../src/shared/workspace-navigation-shell.css', import.meta.url),
            'utf8'
        );
        expect(css).toContain(':focus-visible');
        expect(css).toContain('prefers-reduced-motion: reduce');
        expect(css).toContain('forced-colors: active');
        expect(css).toContain('82dvh');
    });

    it('places the mobile navigation toggle at the bottom', () => {
        const css = readFileSync(
            new URL('../src/shared/workspace-navigation-shell.css', import.meta.url),
            'utf8'
        );
        expect(css).toMatch(/\.workspace-navigation__toggle\s*\{[^}]*bottom:\s*calc\(/s);
        expect(css).toMatch(/top:\s*auto/);
        expect(css).toContain('safe-area-inset-bottom');
    });

    it('opens mobile navigation as a bottom sheet', () => {
        const css = readFileSync(
            new URL('../src/shared/workspace-navigation-shell.css', import.meta.url),
            'utf8'
        );
        expect(css).toMatch(/\.workspace-navigation\.is-drawer\s*\{[^}]*translateY\(108%\)/s);
        expect(css).toMatch(/\.workspace-navigation\.is-drawer\.is-open\s*\{[^}]*translateY\(0\)/s);
        expect(css).toMatch(/border-radius:\s*18px 18px 0 0/);
        expect(css).not.toMatch(/translateX\(-104%\)/);
    });
});

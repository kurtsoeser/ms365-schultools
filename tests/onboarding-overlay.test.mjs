import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
    formatOnboardingCollapsedPill,
    isOnboardingOverlayPage,
    shouldOpenOnboardingOverlay
} from '../src/shared/onboarding-overlay.js';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

describe('onboarding overlay', () => {
    it('shows collapsed pill as done/total with seven Blaupause steps', () => {
        expect(formatOnboardingCollapsedPill(7, 7)).toBe('Einrichtung · 7/7');
        expect(formatOnboardingCollapsedPill(0, 7)).toBe('Einrichtung · 0/7');
        expect(formatOnboardingCollapsedPill(7)).toBe('Einrichtung · 7/7');
        expect(formatOnboardingCollapsedPill(7, 7)).not.toMatch(/\/6$/);
    });

    it('does not duplicate the full Playbook on its own page', () => {
        expect(isOnboardingOverlayPage('/tools/playbook-daten-import-verknuepfen.html')).toBe(false);
    });

    it('keeps the contextual overlay only on guided setup pages', () => {
        expect(isOnboardingOverlayPage('/tenant.html')).toBe(false);
        expect(isOnboardingOverlayPage('/tools/stammdaten-quelle-waehlen.html')).toBe(true);
    });

    it('keeps excluded standalone pages unchanged', () => {
        expect(isOnboardingOverlayPage('/admin.html')).toBe(false);
        expect(isOnboardingOverlayPage('/landing/index.html')).toBe(false);
    });

    it('starts collapsed unless the user explicitly opened it before', () => {
        expect(shouldOpenOnboardingOverlay(null)).toBe(false);
        expect(shouldOpenOnboardingOverlay('0')).toBe(false);
        expect(shouldOpenOnboardingOverlay('1')).toBe(true);
    });

    it('links the complete list from the overlay markup contract', () => {
        const src = readFileSync(join(root, 'src/shared/onboarding-overlay.js'), 'utf8');
        expect(src).toContain('data-onboarding-complete-list');
        expect(src).toContain('navigateSetupHref');
        expect(src).toContain('playbook-daten-import-verknuepfen.html');
    });
});

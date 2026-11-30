import { describe, expect, it } from 'vitest';
import {
    isOnboardingOverlayPage,
    shouldOpenOnboardingOverlay
} from '../src/shared/onboarding-overlay.js';

describe('onboarding overlay', () => {
    it('does not duplicate the full Playbook on its own page', () => {
        expect(isOnboardingOverlayPage('/tools/playbook-daten-import-verknuepfen.html')).toBe(false);
    });

    it('keeps the contextual overlay available on setup and Stammdaten pages', () => {
        expect(isOnboardingOverlayPage('/tenant.html')).toBe(true);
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
});

import { describe, expect, it } from 'vitest';
import {
    audienceMatches,
    detectGuidedTourPageId,
    guideIdFromReleaseNote,
    isGuidedTourCompleted,
    isGuidedTourEligible,
    normalizeAudienceList,
    normalizeGuidedTourState,
    patchGuidedTourState,
    readGuideQueryId,
    readGuidedTourState,
    resetGuidedTourState,
    shouldAutoStartGuidedTour,
    shouldListGuidedTourInMenu,
    viewerFromPersonas
} from '../src/shared/guided-tour-logic.js';
import { GUIDED_TOURS, getGuidedTourById, hasGuidedTour, listGuidedTourIds } from '../src/shared/guided-tour-registry.js';

function memoryStore(seed) {
    const map = new Map(Object.entries(seed || {}));
    return {
        getItem(k) {
            return map.has(k) ? map.get(k) : null;
        },
        setItem(k, v) {
            map.set(k, String(v));
        },
        removeItem(k) {
            map.delete(k);
        }
    };
}

describe('guided-tour-logic', () => {
    it('normalisiert und speichert Tour-Status', () => {
        expect(normalizeGuidedTourState(null).phase).toBe('idle');
        const store = memoryStore({});
        patchGuidedTourState(store, 'portal-schueler-v1', { phase: 'done', step: 3 });
        const state = readGuidedTourState(store, 'ms365-guide-portal-schueler-v1');
        expect(state.phase).toBe('done');
        expect(state.step).toBe(3);
        resetGuidedTourState(store, 'ms365-guide-portal-schueler-v1');
        expect(readGuidedTourState(store, 'ms365-guide-portal-schueler-v1').phase).toBe('idle');
    });

    it('filtert Audience und Seite', () => {
        expect(normalizeAudienceList(['lehrer', 'Lehrer']).length).toBe(1);
        expect(audienceMatches(['lehrer'], 'lehrer')).toBe(true);
        expect(audienceMatches(['lehrer'], 'schueler')).toBe(false);
        expect(audienceMatches(['all'], 'it')).toBe(true);
        expect(
            isGuidedTourEligible({
                audience: 'schueler',
                viewer: 'schueler',
                pages: ['dashboard'],
                pageId: 'dashboard'
            })
        ).toBe(true);
        expect(
            isGuidedTourEligible({
                audience: 'schueler',
                viewer: 'lehrer',
                pages: ['dashboard'],
                pageId: 'dashboard'
            })
        ).toBe(false);
        expect(
            isGuidedTourEligible({
                audience: 'all',
                viewer: 'it',
                pages: ['freistellung-planer'],
                pageId: 'dashboard'
            })
        ).toBe(false);
    });

    it('startet Auto-Tour nur bei first-run ohne erledigt', () => {
        expect(
            shouldAutoStartGuidedTour({
                trigger: 'first-run',
                phase: 'idle',
                eligible: true
            })
        ).toBe(true);
        expect(
            shouldAutoStartGuidedTour({
                trigger: 'first-run',
                phase: 'done',
                eligible: true
            })
        ).toBe(false);
        expect(
            shouldAutoStartGuidedTour({
                trigger: 'manual',
                phase: 'idle',
                eligible: true
            })
        ).toBe(false);
        expect(isGuidedTourCompleted('skipped')).toBe(true);
    });

    it('erkennt Seiten und Query-Parameter', () => {
        expect(detectGuidedTourPageId('/index.html')).toBe('dashboard');
        expect(detectGuidedTourPageId('/tools/freistellung-planer.html')).toBe('freistellung-planer');
        expect(detectGuidedTourPageId('/tenant.html')).toBe('tenant');
        expect(
            readGuideQueryId(new URLSearchParams('guide=portal-schueler-einstieg'), hasGuidedTour)
        ).toBe('portal-schueler-einstieg');
        expect(readGuideQueryId(new URLSearchParams('tour=lehrer'), hasGuidedTour)).toBe('');
        expect(readGuideQueryId(new URLSearchParams('tour=it-playbooks-finden'), hasGuidedTour)).toBe(
            'it-playbooks-finden'
        );
    });

    it('leitet Viewer aus Personas ab', () => {
        expect(viewerFromPersonas({ loggedIn: true, isIt: true })).toBe('it');
        expect(viewerFromPersonas({ loggedIn: true, isLehrer: true })).toBe('lehrer');
        expect(viewerFromPersonas({ loggedIn: true, isSchueler: true })).toBe('schueler');
        expect(viewerFromPersonas({ loggedIn: false })).toBe(null);
    });

    it('liest guideId aus Release-Notes', () => {
        expect(guideIdFromReleaseNote({ guideId: 'it-playbooks-finden' }, hasGuidedTour)).toBe(
            'it-playbooks-finden'
        );
        expect(guideIdFromReleaseNote({ guideId: 'gibts-nicht' }, hasGuidedTour)).toBe('');
    });
});

describe('guided-tour-registry', () => {
    it('enthält Pilot-Touren mit buildSteps', () => {
        expect(listGuidedTourIds()).toContain('portal-schueler-einstieg');
        expect(listGuidedTourIds()).toContain('freistellung-schueler-bedienung');
        expect(listGuidedTourIds()).toContain('portal-lehrer-bedienung');
        expect(listGuidedTourIds()).toContain('it-playbooks-finden');
        const tour = getGuidedTourById('freistellung-schueler-bedienung');
        expect(tour).toBeTruthy();
        expect(typeof tour.buildSteps).toBe('function');
        const steps = tour.buildSteps();
        expect(steps.length).toBeGreaterThan(2);
        expect(steps[0].selector).toBeTruthy();
    });

    it('enthält Lehrer-Tool-Anleitungen', () => {
        const expected = [
            'lehrer-freistellung-bedienung',
            'schulaktivitaeten-lehrer-bedienung',
            'schularbeiten-lehrer-bedienung',
            'elternbrief-lehrer-bedienung',
            'einsammler-lehrer-bedienung',
            'krankmeldung-lehrer-bedienung',
            'termine-lehrer-bedienung',
            'technik-lehrer-bedienung',
            'srdp-lehrer-bedienung',
            'projektwochen-lehrer-bedienung',
            'foerderkurse-lehrer-bedienung'
        ];
        for (const id of expected) {
            expect(listGuidedTourIds()).toContain(id);
            const tour = getGuidedTourById(id);
            expect(tour.audience === 'lehrer' || (Array.isArray(tour.audience) && tour.audience.includes('lehrer'))).toBe(
                true
            );
            expect(tour.buildSteps().length).toBeGreaterThan(3);
        }
    });

    it('listet Menü-Touren für die passende Rolle', () => {
        const schueler = GUIDED_TOURS.filter((t) =>
            shouldListGuidedTourInMenu(t, { viewer: 'schueler', pageId: 'dashboard' })
        );
        expect(schueler.some((t) => t.id === 'portal-schueler-einstieg')).toBe(true);
        expect(schueler.some((t) => t.id === 'it-playbooks-finden')).toBe(false);

        const fr = GUIDED_TOURS.filter((t) =>
            shouldListGuidedTourInMenu(t, { viewer: 'schueler', pageId: 'freistellung-planer' })
        );
        expect(fr.some((t) => t.id === 'freistellung-schueler-bedienung')).toBe(true);

        const akt = GUIDED_TOURS.filter((t) =>
            shouldListGuidedTourInMenu(t, { viewer: 'lehrer', pageId: 'schulaktivitaeten-planer' })
        );
        expect(akt.some((t) => t.id === 'schulaktivitaeten-lehrer-bedienung')).toBe(true);
        expect(akt.some((t) => t.id === 'portal-lehrer-bedienung')).toBe(false);
    });
});

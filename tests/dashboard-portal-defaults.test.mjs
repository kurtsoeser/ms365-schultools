import { describe, it, expect, beforeEach } from 'vitest';
import {
    applyPortalSectionOrder,
    DASHBOARD_PORTAL_DEFAULTS_VERSION,
    defaultPortalSections,
    emptyPortalDefaultsConfig,
    loadPortalDefaultsConfig,
    normalizePortalDefaultsConfig,
    normalizePortalSections,
    normalizeToolIdList,
    movePortalToolToSection,
    movePortalToolWithinSection,
    resolvePortalHomeToolIds,
    resolvePortalSections,
    savePortalDefaultsConfig,
    setPortalHomePinned,
    setPortalSectionOrder,
    setPortalSections,
    updatePortalSection,
    DASHBOARD_PORTAL_DEFAULTS_STORAGE_KEY
} from '../src/shared/dashboard-portal-defaults-store.js';

function memoryStorage(seed = {}) {
    /** @type {Record<string, string>} */
    const map = { ...seed };
    return {
        getItem(k) {
            return Object.prototype.hasOwnProperty.call(map, k) ? map[k] : null;
        },
        setItem(k, v) {
            map[k] = String(v);
        },
        removeItem(k) {
            delete map[k];
        },
        raw: map
    };
}

describe('dashboard-portal-defaults-store', () => {
    beforeEach(() => {
        // notify/dispatch may touch window; vitest node has limited window
    });

    it('normalisiert nur portal-fähige Tool-IDs', () => {
        expect(normalizeToolIdList(['srdp-anmeldung', 'jahrgang', 'srdp-anmeldung', ''])).toEqual([
            'srdp-anmeldung'
        ]);
    });

    it('resolvePortalHomeToolIds: Schul-Pins vor Favoriten vor Fallback', () => {
        const ids = resolvePortalHomeToolIds({
            visibleIds: ['a', 'b', 'c', 'd', 'e', 'f', 'g'],
            schoolPinned: ['c', 'a'],
            personalFavorites: ['e', 'a', 'g'],
            fallbackPriority: ['b', 'd'],
            max: 5
        });
        expect(ids).toEqual(['c', 'a', 'e', 'g', 'b']);
    });

    it('applyPortalSectionOrder sortiert bekannte Sektionen zuerst', () => {
        const sections = [
            { id: 'eltern', label: 'E' },
            { id: 'unterricht', label: 'U' },
            { id: 'schulalltag', label: 'S' }
        ];
        expect(applyPortalSectionOrder(sections, ['schulalltag', 'unterricht']).map((s) => s.id)).toEqual([
            'schulalltag',
            'unterricht',
            'eltern'
        ]);
    });

    it('speichert und lädt portalDefaults pro Persona', () => {
        const storage = memoryStorage();
        const saved = setPortalHomePinned(
            'lehrer',
            ['termine-hub', 'srdp-anmeldung', 'jahrgang'],
            emptyPortalDefaultsConfig(),
            storage
        );
        expect(saved.lehrer.homePinned).toEqual(['termine-hub', 'srdp-anmeldung']);
        expect(storage.getItem(DASHBOARD_PORTAL_DEFAULTS_STORAGE_KEY)).toContain('termine-hub');

        setPortalSectionOrder('schueler', ['meine', 'nope'], saved, storage);
        const loaded = loadPortalDefaultsConfig(storage);
        expect(loaded.schueler.sectionOrder).toEqual(['meine']);
        expect(loaded.lehrer.homePinned).toEqual(['termine-hub', 'srdp-anmeldung']);
        expect(loaded.version).toBe(DASHBOARD_PORTAL_DEFAULTS_VERSION);
    });

    it('normalizePortalDefaultsConfig migriert v1 und verwirft Müll', () => {
        const n = normalizePortalDefaultsConfig({
            version: 1,
            lehrer: { homePinned: ['kursteams', 12, null], sectionOrder: ['unterricht', 'x'] },
            schueler: null
        });
        expect(n.version).toBe(2);
        expect(n.lehrer.homePinned).toEqual([]);
        expect(n.lehrer.sectionOrder[0]).toBe('unterricht');
        expect(n.lehrer.sections).toHaveLength(defaultPortalSections('lehrer').length);
        expect(n.schueler.homePinned).toEqual([]);
        expect(n.schueler.sections).toEqual(defaultPortalSections('schueler'));
    });

    it('savePortalDefaultsConfig schreibt JSON', () => {
        const storage = memoryStorage();
        savePortalDefaultsConfig(
            {
                version: 1,
                lehrer: { homePinned: ['elternbrief'], sectionOrder: [] },
                schueler: { homePinned: [], sectionOrder: [] }
            },
            storage
        );
        const again = loadPortalDefaultsConfig(storage);
        expect(again.lehrer.homePinned).toEqual(['elternbrief']);
        expect(again.version).toBe(2);
    });

    it('normalisiert v2-Sektionen mit sicheren Labels, Icons und eindeutigen Tools', () => {
        const sections = normalizePortalSections('lehrer', [
            {
                id: 'unterricht',
                label: '  Unterricht   und Klassen ',
                icon: 'javascript:alert(1)',
                visible: true,
                toolIds: ['schularbeiten-planer', 'lehrer-freistellung-planer', 'jahrgang']
            },
            {
                id: 'antraege',
                label: 'Formulare',
                icon: 'bi-clipboard-check',
                visible: false,
                toolIds: ['lehrer-freistellung-planer', 'freistellung-planer']
            },
            { id: 'unbekannt', label: 'Nicht erlaubt', toolIds: ['elternbrief'] },
            { id: 'unterricht', label: 'Duplikat', toolIds: ['elternbrief'] }
        ]);

        expect(sections[0]).toMatchObject({
            id: 'unterricht',
            label: 'Unterricht und Klassen',
            icon: 'bi bi-mortarboard',
            visible: true,
            toolIds: ['schularbeiten-planer', 'lehrer-freistellung-planer']
        });
        expect(sections[1]).toMatchObject({
            id: 'antraege',
            label: 'Formulare',
            icon: 'bi bi-clipboard-check',
            visible: false,
            toolIds: ['freistellung-planer']
        });
        expect(sections.some((section) => section.id === 'unbekannt')).toBe(false);
        const ids = sections.flatMap((section) => section.toolIds);
        expect(new Set(ids).size).toBe(ids.length);
    });

    it('resolvePortalSections verbindet Konfiguration, Sichtbarkeit und Reihenfolge', () => {
        const config = setPortalSections(
            'lehrer',
            [
                {
                    id: 'antraege',
                    label: 'Formulare',
                    icon: 'bi-clipboard-check',
                    visible: true,
                    toolIds: ['termine-hub', 'lehrer-freistellung-planer']
                },
                {
                    id: 'unterricht',
                    label: 'Unterricht',
                    icon: 'bi-mortarboard',
                    visible: true,
                    toolIds: ['schularbeiten-planer']
                },
                {
                    id: 'kollegium',
                    label: 'Kollegium',
                    icon: 'bi-people',
                    visible: false,
                    toolIds: ['kollegium-umfragen']
                }
            ],
            emptyPortalDefaultsConfig(),
            memoryStorage()
        );

        const resolved = resolvePortalSections('lehrer', {
            config,
            isToolVisible: (id) => id !== 'termine-hub'
        });
        expect(resolved.map((section) => section.id)).toEqual([
            'antraege',
            'unterricht',
            'schulalltag',
            'betrieb',
            'eltern',
            'intranet'
        ]);
        expect(resolved[0]).toMatchObject({
            label: 'Formulare',
            icon: 'bi bi-clipboard-check',
            toolIds: ['lehrer-freistellung-planer']
        });
        expect(
            resolved.flatMap((section) => section.toolIds).includes('kollegium-umfragen')
        ).toBe(false);
    });

    it('setPortalSectionOrder erhält v2-Definitionen und aktualisiert den Kompatibilitäts-Alias', () => {
        const storage = memoryStorage();
        const base = setPortalSections(
            'lehrer',
            [
                {
                    id: 'unterricht',
                    label: 'Lernen',
                    icon: 'bi-mortarboard',
                    visible: true,
                    toolIds: ['schularbeiten-planer']
                }
            ],
            emptyPortalDefaultsConfig(),
            storage
        );
        const next = setPortalSectionOrder(
            'lehrer',
            ['kollegium', 'unterricht'],
            base,
            storage
        );
        expect(next.lehrer.sectionOrder.slice(0, 2)).toEqual(['kollegium', 'unterricht']);
        expect(next.lehrer.sections.find((section) => section.id === 'unterricht').label).toBe(
            'Lernen'
        );
    });

    it('updatePortalSection normalisiert Beschriftung, Icon und Sichtbarkeit', () => {
        const storage = memoryStorage();
        const next = updatePortalSection(
            'lehrer',
            'unterricht',
            {
                label: '  Unterricht   und Projekte ',
                icon: 'javascript:alert(1)',
                visible: false
            },
            emptyPortalDefaultsConfig(),
            storage
        );
        const section = next.lehrer.sections.find((item) => item.id === 'unterricht');
        expect(section).toMatchObject({
            label: 'Unterricht und Projekte',
            icon: 'bi bi-mortarboard',
            visible: false
        });
        expect(loadPortalDefaultsConfig(storage).lehrer.sections[0]).toEqual(section);
    });

    it('movePortalToolToSection verschiebt eindeutig oder nimmt aus der Sidebar', () => {
        const storage = memoryStorage();
        const moved = movePortalToolToSection(
            'lehrer',
            'lehrer-freistellung-planer',
            'unterricht',
            emptyPortalDefaultsConfig(),
            storage
        );
        expect(
            moved.lehrer.sections
                .find((section) => section.id === 'unterricht')
                .toolIds.includes('lehrer-freistellung-planer')
        ).toBe(true);
        expect(
            moved.lehrer.sections
                .find((section) => section.id === 'antraege')
                .toolIds.includes('lehrer-freistellung-planer')
        ).toBe(false);
        expect(
            moved.lehrer.sections
                .flatMap((section) => section.toolIds)
                .filter((id) => id === 'lehrer-freistellung-planer')
        ).toHaveLength(1);

        const hidden = movePortalToolToSection(
            'lehrer',
            'lehrer-freistellung-planer',
            '',
            moved,
            storage
        );
        expect(
            hidden.lehrer.sections.some((section) =>
                section.toolIds.includes('lehrer-freistellung-planer')
            )
        ).toBe(false);
    });

    it('movePortalToolWithinSection ändert nur die Reihenfolge der Zielsektion', () => {
        const storage = memoryStorage();
        const base = emptyPortalDefaultsConfig();
        const before = base.lehrer.sections.find((section) => section.id === 'antraege').toolIds;
        const moved = movePortalToolWithinSection(
            'lehrer',
            'antraege',
            before[1],
            -1,
            base,
            storage
        );
        const after = moved.lehrer.sections.find((section) => section.id === 'antraege').toolIds;
        expect(after[0]).toBe(before[1]);
        expect(after[1]).toBe(before[0]);
        expect(
            moved.lehrer.sections.find((section) => section.id === 'unterricht').toolIds
        ).toEqual(base.lehrer.sections.find((section) => section.id === 'unterricht').toolIds);
    });
});

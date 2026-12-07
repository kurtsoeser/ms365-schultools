import { describe, expect, it } from 'vitest';
import {
    DASHBOARD_CATALOG_TAB_IDS,
    normalizeDashboardCatalogTab
} from '../src/shared/dashboard-catalog-layout.js';
import { DASHBOARD_CLUSTER_ORDER, DASHBOARD_TOOL_CLUSTER } from '../src/shared/dashboard-audience-catalog.js';

describe('dashboard-catalog-layout', () => {
    it('hat sechs Sidebar-Tabs ohne Übersicht, Sonstiges, Unterricht und Gruppen-und-Teams', () => {
        expect(DASHBOARD_CATALOG_TAB_IDS).toHaveLength(6);
        expect(DASHBOARD_CATALOG_TAB_IDS).not.toContain('uebersicht');
        expect(DASHBOARD_CATALOG_TAB_IDS).not.toContain('sonstiges');
        expect(DASHBOARD_CATALOG_TAB_IDS).not.toContain('unterricht');
        expect(DASHBOARD_CATALOG_TAB_IDS).not.toContain('gruppen');
        expect(DASHBOARD_CATALOG_TAB_IDS).toContain('schulapps');
        expect(DASHBOARD_CATALOG_TAB_IDS).toContain('schuljahr');
    });

    it('migriert gespeicherte Legacy-Tabs', () => {
        expect(normalizeDashboardCatalogTab('uebersicht')).toBe('kommunikation');
        expect(normalizeDashboardCatalogTab('regeln')).toBe('kommunikation');
        expect(normalizeDashboardCatalogTab('website')).toBe('intranet');
        expect(normalizeDashboardCatalogTab('sonstiges')).toBe('schulapps');
        expect(normalizeDashboardCatalogTab('unterricht')).toBe('schuljahr');
        expect(normalizeDashboardCatalogTab('gruppen')).toBe('schuljahr');
    });

    it('ordnet Personen-Werkzeuge dem Cluster Personen & Gäste zu', () => {
        expect(DASHBOARD_TOOL_CLUSTER['personen-verwaltung']).toBe('personen');
        expect(DASHBOARD_TOOL_CLUSTER['schulstruktur-sync']).toBe('hygiene');
        expect(DASHBOARD_TOOL_CLUSTER.jahrgang).toBe('planung');
        expect(DASHBOARD_TOOL_CLUSTER.kursteams).toBe('planung');
        expect(DASHBOARD_TOOL_CLUSTER.klassenchats).toBe('planung');
        expect(DASHBOARD_TOOL_CLUSTER['kursteam-einzeln']).toBe('planung');
    });

    it('listet Cluster aufgabenorientiert', () => {
        expect(DASHBOARD_CLUSTER_ORDER).toEqual([
            'personen',
            'planung',
            'intranet',
            'schulapps',
            'hygiene',
            'kommunikation',
            'automationen'
        ]);
        expect(DASHBOARD_TOOL_CLUSTER.schulsprecherwahl).toBe('schulapps');
        expect(DASHBOARD_TOOL_CLUSTER['srdp-anmeldung']).toBe('schulapps');
        expect(DASHBOARD_TOOL_CLUSTER['sharepoint-liste-srdp']).toBe('schulapps');
        expect(DASHBOARD_TOOL_CLUSTER['srdp-mail-setup']).toBe('schulapps');
        expect(DASHBOARD_TOOL_CLUSTER['playbook-srdp']).toBe('schulapps');
    });
});

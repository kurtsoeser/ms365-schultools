import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import {
    ADAPTER_BIP_PORTAL,
    mapBipOrgToClassRows,
    mapBipUsersToPersonRows,
    mapBipPayloadToImportBundle,
    bipBundleToHandoffPayload,
    buildBipSyncState
} from '../src/shared/bip-stammdaten-map.js';

const root = path.dirname(fileURLToPath(import.meta.url));
const org = JSON.parse(readFileSync(path.join(root, 'fixtures/bip/readorgdata.json'), 'utf8'));
const users = JSON.parse(readFileSync(path.join(root, 'fixtures/bip/readuserdata_v3.json'), 'utf8'));

describe('bip-stammdaten-map', () => {
    it('mappt Klassen aus readorgdata', () => {
        const rows = mapBipOrgToClassRows(org, { orgId: '900001' });
        expect(rows.map((r) => r.code)).toEqual(['1AK', '2AK', '3AK']);
    });

    it('mappt Lehrkräfte und Schüler und überspringt deleted', () => {
        const people = mapBipUsersToPersonRows(users, { orgId: '900001' });
        expect(people.teachers).toHaveLength(2);
        expect(people.teachers[0].email).toContain('@');
        expect(people.students).toHaveLength(2);
        expect(people.students.some((s) => s.name.includes('Lena'))).toBe(true);
        expect(people.skippedDeleted).toBe(1);
        expect(people.maxTimechanged).toBeGreaterThan(0);
    });

    it('baut Import-Bundle mit Semikolon-Zeilen', () => {
        const bundle = mapBipPayloadToImportBundle({
            org,
            users,
            orgId: '900001',
            mock: true
        });
        expect(bundle.adapterId).toBe(ADAPTER_BIP_PORTAL);
        expect(bundle.counts.classes).toBe(3);
        expect(bundle.counts.teachers).toBe(2);
        expect(bundle.counts.students).toBe(2);
        expect(bundle.lines.classesLines).toContain('1AK');
        expect(bundle.lines.teachersLines).toMatch(/Müller/i);
        expect(bundle.lines.studentsLines).toContain('#id:S20001');
        expect(bundle.provenance.mock).toBe(true);
        expect(bundle.meta.schoolName).toMatch(/Beispielstadt/i);
    });

    it('handoff-payload ist WebUntis-kompatibel', () => {
        const bundle = mapBipPayloadToImportBundle({ org, users, orgId: '900001' });
        const handoff = bipBundleToHandoffPayload(bundle);
        expect(handoff.classesLines).toBe(bundle.lines.classesLines);
        expect(handoff.counts.students).toBe(2);
        expect(handoff.meta.adapterId).toBe(ADAPTER_BIP_PORTAL);
    });

    it('buildBipSyncState merkt timechanged', () => {
        const state = buildBipSyncState(null, {
            orgId: '900001',
            lastTimechanged: 1730000500,
            lastSyncAt: '2026-12-06T10:00:00Z',
            lastMode: 'demo',
            lastCounts: { teachers: 2 }
        });
        expect(state.orgId).toBe('900001');
        expect(state.lastTimechanged).toBe(1730000500);
        const next = buildBipSyncState(state, { lastTimechanged: 1730000600 });
        expect(next.lastTimechanged).toBe(1730000600);
        expect(next.orgId).toBe('900001');
    });
});

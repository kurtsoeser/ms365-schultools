import { describe, expect, it } from 'vitest';
import { bundleFromWebuntisHandoff } from '../src/shared/stammdaten-import-bundle.js';
import {
    ADAPTER_WEBUNTIS_HANDOFF,
    ADAPTER_SIS_FILE,
    ADAPTER_EDTECH_GENERIC,
    ADAPTER_BIP_PORTAL,
    mergeStammdatenImport,
    listStammdatenImportAdapterIds,
    detectStammdatenImportAdapter,
    getStammdatenImportAdapter
} from '../src/shared/stammdaten-import-pipeline.js';
import '../src/shared/stammdaten-import-adapters.js';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const fixtureRoot = path.dirname(fileURLToPath(import.meta.url));

describe('stammdaten-import-pipeline', () => {
    it('registriert WebUntis-, SIS-, EdTech- und BIP-Adapter', () => {
        const ids = listStammdatenImportAdapterIds();
        expect(ids).toContain(ADAPTER_WEBUNTIS_HANDOFF);
        expect(ids).toContain(ADAPTER_SIS_FILE);
        expect(ids).toContain(ADAPTER_EDTECH_GENERIC);
        expect(ids).toContain(ADAPTER_BIP_PORTAL);
        expect(getStammdatenImportAdapter(ADAPTER_EDTECH_GENERIC).label).toMatch(/EdTech/i);
        expect(getStammdatenImportAdapter(ADAPTER_BIP_PORTAL).label).toMatch(/Bildungsportal/i);
    });

    it('bundleFromWebuntisHandoff übernimmt counts', () => {
        const b = bundleFromWebuntisHandoff({ counts: { students: 3, classes: 1 } });
        expect(b.counts.students).toBe(3);
        expect(b.adapterId).toBe('webuntis-handoff');
    });

    it('mergeStammdatenImport merged leere Zeilen bei leerem Payload', () => {
        const merged = mergeStammdatenImport(
            ADAPTER_WEBUNTIS_HANDOFF,
            { teachersLines: 'A;B', studentsLines: '', subjectsLines: '', classesLines: '' },
            { teachersLines: '', studentsLines: '', subjectsLines: '', classesLines: '' },
            {
                webuntis: {},
                schoolSis: {},
                parseTeachersLines: () => [],
                parseStudentsLines: () => [],
                parseSubjectsLines: () => [],
                parseClassesLines: () => []
            }
        );
        expect(merged).toBeTruthy();
        expect(merged.lines).toBeTruthy();
    });

    it('SIS-Adapter merged Schülerlisten', () => {
        const merged = mergeStammdatenImport(
            ADAPTER_SIS_FILE,
            { studentsLines: '1A;Alt;alt@schule.at', teachersLines: '', subjectsLines: '', classesLines: '' },
            {
                records: [{ klasse: '1A', name: 'Neu', email: 'neu@schule.at' }],
                mode: 'merge'
            },
            {
                schoolSis: {
                    applySisImport: function (existing, incoming) {
                        return existing.concat(incoming);
                    },
                    diffSisImport: function () {
                        return { counts: { added: 1, updated: 0, removed: 0 }, conflicts: [] };
                    },
                    recordsToSemicolonLines: function (rows) {
                        return rows.map((r) => [r.klasse, r.name, r.email].join(';')).join('\n');
                    }
                },
                parseStudentsLines: function (text) {
                    return String(text || '')
                        .split('\n')
                        .filter(Boolean)
                        .map(function (line) {
                            const p = line.split(';');
                            return { klasse: p[0], name: p[1], email: p[2] };
                        });
                }
            }
        );
        expect(merged.lines.studentsLines).toContain('Neu');
        expect(merged.studentDiff.counts.added).toBe(1);
    });

    it('EdTech-Stub liefert Hinweis ohne Datenverlust', () => {
        const merged = mergeStammdatenImport(
            ADAPTER_EDTECH_GENERIC,
            { studentsLines: '1A;X;x@y.at', teachersLines: '', subjectsLines: '', classesLines: '' },
            {},
            {}
        );
        expect(merged.lines.studentsLines).toContain('1A');
        expect(merged.message).toMatch(/EdTech/i);
    });

    it('BIP-Adapter merged Klassen und Personen aus Fixtures', () => {
        const org = JSON.parse(
            readFileSync(path.join(fixtureRoot, 'fixtures/bip/readorgdata.json'), 'utf8')
        );
        const users = JSON.parse(
            readFileSync(path.join(fixtureRoot, 'fixtures/bip/readuserdata_v3.json'), 'utf8')
        );
        const merged = mergeStammdatenImport(
            ADAPTER_BIP_PORTAL,
            { teachersLines: '', studentsLines: '', subjectsLines: '', classesLines: '' },
            { org, users, orgId: '900001', mock: true },
            {
                webuntis: {},
                schoolSis: {
                    preferExistingStudentEmails: function (_incoming, existing) {
                        return _incoming;
                    },
                    diffSisImport: function () {
                        return { counts: { added: 2, updated: 0, removed: 0 }, conflicts: [] };
                    },
                    applySisImport: function (_existing, incoming) {
                        return incoming;
                    },
                    recordsToSemicolonLines: function (rows) {
                        return (rows || [])
                            .map(function (r) {
                                return [r.klasse, r.name, r.email, r.externalId ? '#id:' + r.externalId : '']
                                    .filter(Boolean)
                                    .join(';');
                            })
                            .join('\n');
                    }
                },
                parseTeachersLines: function (text) {
                    return String(text || '')
                        .split('\n')
                        .filter(Boolean)
                        .map(function (line) {
                            const p = line.split(';');
                            return { code: p[0], name: p[1], email: p[2] };
                        });
                },
                parseStudentsLines: function (text) {
                    return String(text || '')
                        .split('\n')
                        .filter(Boolean)
                        .map(function (line) {
                            const p = line.split(';');
                            const ext = (p.find((x) => String(x).startsWith('#id:')) || '').replace('#id:', '');
                            return {
                                klasse: p[0],
                                name: p[1],
                                email: p[2] && p[2].includes('@') ? p[2] : '',
                                externalId: ext
                            };
                        });
                },
                parseSubjectsLines: () => [],
                parseClassesLines: function (text) {
                    return String(text || '')
                        .split('\n')
                        .filter(Boolean)
                        .map(function (line) {
                            const p = line.split(';');
                            return { code: p[0], year: p[1], name: p[2] };
                        });
                }
            }
        );
        expect(merged.lines.classesLines).toContain('1AK');
        expect(merged.lines.teachersLines).toMatch(/Müller|MUELLER|BINDER|T100/i);
        expect(merged.lines.studentsLines).toMatch(/Lena|Berger/i);
    });

    it('detectStammdatenImportAdapter erkennt leere Sheets', () => {
        const d = detectStammdatenImportAdapter([]);
        expect(d.confidence).toBe('none');
    });
});

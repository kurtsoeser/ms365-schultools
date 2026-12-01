import { describe, expect, it } from 'vitest';
import {
    buildProvisionPlan,
    filterAntraege,
    isFreigeber,
    suggestMailNickname,
    validateAntrag
} from '../src/tools/teams-antrag/teams-antrag-logic.js';
import { ART, STATUS } from '../src/tools/teams-antrag/teams-antrag-model.js';
import {
    mapTeamsAntragFromItem,
    mapTeamsAntragToFields,
    formatTeamsAntragGraphError
} from '../src/tools/teams-antrag/teams-antrag-graph.js';
import {
    isTeamsAntragAccessDeniedError,
    mergeTeamsAntragStates,
    flushPendingTeamsAntragPushes,
    getTeamsAntragPendingCount,
    loadPendingTeamsAntragIds,
    queueTeamsAntragPush,
    removeTeamsAntragFromPushQueue,
    pullTeamsAntraegeFromSharePoint,
    pushTeamsAntrag
} from '../src/tools/teams-antrag/teams-antrag-sync.js';
import { SCHOOL_TOOL_SITE_KINDS } from '../src/shared/school-tool-sites.js';

describe('teams-antrag-logic', () => {
    it('validiert Pflichtfelder und blockiert Diplom/VWA', () => {
        const bad = validateAntrag(
            { title: 'X', zweck: 'kurz', art: ART.AG, antragstellerEmail: 'a@b.at' },
            { requireApplicant: true }
        );
        expect(bad.ok).toBe(false);

        const diplom = validateAntrag(
            {
                title: 'DA',
                zweck: 'Ausführliche Begründung hier',
                art: ART.DIPLOM_VWA,
                antragstellerEmail: 'a@b.at'
            },
            { requireApplicant: true }
        );
        expect(diplom.ok).toBe(false);

        const ok = validateAntrag(
            {
                title: 'Robotik-AG',
                zweck: 'Wöchentliches Treffen der AG',
                art: ART.AG,
                antragstellerEmail: 'schueler@schule.at'
            },
            { requireApplicant: true }
        );
        expect(ok.ok).toBe(true);
    });

    it('schlägt Alias und Provision-Plan vor', () => {
        const nick = suggestMailNickname({
            title: 'Robotik AG',
            art: ART.AG,
            schuljahr: '2026/27'
        });
        expect(nick).toMatch(/^ag-2026-27-/);

        const plan = buildProvisionPlan({
            title: 'Robotik-AG',
            namensvorschlag: 'AG Robotik',
            art: ART.AG,
            schuljahr: '2026/27',
            antragstellerEmail: 'max@schule.at',
            besitzerMails: 'lehrer@schule.at',
            zweck: 'Test'
        });
        expect(plan.ok).toBe(true);
        expect(plan.ownerEmails).toContain('max@schule.at');
        expect(plan.ownerEmails).toContain('lehrer@schule.at');
    });

    it('erkennt Freigeber und filtert Warteschlange', () => {
        expect(isFreigeber('it@schule.at', ['it@schule.at'])).toBe(true);
        expect(isFreigeber('x@schule.at', ['it@schule.at'])).toBe(false);

        const rows = filterAntraege(
            [
                {
                    id: '1',
                    title: 'A',
                    status: STATUS.BEANTRAGT,
                    antragstellerEmail: 'a@b.at',
                    art: ART.AG,
                    updatedAt: '2026-01-02'
                },
                {
                    id: '2',
                    title: 'B',
                    status: STATUS.ANGELEGT,
                    antragstellerEmail: 'a@b.at',
                    art: ART.AG,
                    updatedAt: '2026-01-01'
                }
            ],
            { status: STATUS.BEANTRAGT }
        );
        expect(rows).toHaveLength(1);
        expect(rows[0].id).toBe('1');
    });
});

describe('teams-antrag SPO live sync', () => {
    it('erhält SharePoint als gemeinsame Wahrheit und behält unsynchronisierte lokale Anträge', () => {
        const merged = mergeTeamsAntragStates(
            {
                antraege: [
                    { id: 'ta-remote', status: 'beantragt', spoItemId: '77' },
                    { id: 'ta-local', status: 'beantragt', spoItemId: '' }
                ]
            },
            [
                { id: 'ta-remote', status: 'angelegt', spoItemId: '77', teamId: 'team-1' }
            ]
        );
        expect(merged).toHaveLength(2);
        expect(merged.find((a) => a.id === 'ta-remote')).toMatchObject({
            status: 'angelegt',
            teamId: 'team-1',
            spoItemId: '77'
        });
        expect(merged.find((a) => a.id === 'ta-local')).toBeDefined();
    });

    it('verwaltet eine persistente Push-Warteschlange', () => {
        const mem = new Map();
        globalThis.localStorage = {
            getItem: (key) => (mem.has(key) ? mem.get(key) : null),
            setItem: (key, value) => mem.set(key, String(value)),
            removeItem: (key) => mem.delete(key)
        };
        queueTeamsAntragPush({ id: 'ta-1' });
        queueTeamsAntragPush({ id: 'ta-1' });
        expect(loadPendingTeamsAntragIds()).toEqual(['ta-1']);
        expect(getTeamsAntragPendingCount()).toBe(1);
        removeTeamsAntragFromPushQueue('ta-1');
        expect(getTeamsAntragPendingCount()).toBe(0);
    });

    it('Batch-Funktion meldet eine leere Warteschlange', async () => {
        const mem = new Map();
        globalThis.localStorage = {
            getItem: (key) => (mem.has(key) ? mem.get(key) : null),
            setItem: (key, value) => mem.set(key, String(value)),
            removeItem: (key) => mem.delete(key)
        };
        const result = await flushPendingTeamsAntragPushes();
        expect(result).toEqual({ ok: true, pushed: 0, failed: 0 });
    });

    it('übersetzt Graph-NotFound in eine verständliche Wiederholungsmeldung', () => {
        expect(formatTeamsAntragGraphError({
            message: 'PUT /groups/demo/team: NotFound ItemNotFound'
        })).toMatch(/noch nicht vollständig sichtbar/i);
        expect(formatTeamsAntragGraphError({
            message: '403 Forbidden Authorization_RequestDenied'
        })).toMatch(/Berechtigung/i);
    });

    it('Teams-Antrag hat einen eigenen Schul-Site-Kind', () => {
        expect(SCHOOL_TOOL_SITE_KINDS.some((kind) => kind.id === 'teamsAntrag')).toBe(true);
    });

    it('mappt SharePoint-Item und Felder', () => {
        const mapped = mapTeamsAntragFromItem({
            id: '77',
            fields: {
                AntragId: 'ta-1',
                Title: 'Robotik-AG',
                Zweck: 'Wöchentliche Treffen',
                Art: 'ag',
                Status: 'beantragt',
                AntragstellerEmail: 'schueler@schule.at',
                FinalDisplayName: 'AG Robotik',
                FinalMailNickname: 'ag-robotik',
                TeamId: 'team-1',
                TeamWebUrl: 'https://teams.microsoft.com/team-1',
                Quelle: 'ui',
                CreatedAt: '2026-11-30T10:00:00Z'
            }
        });
        expect(mapped.id).toBe('ta-1');
        expect(mapped.spoItemId).toBe('77');
        expect(mapped.title).toBe('Robotik-AG');
        expect(mapped.teamId).toBe('team-1');

        const fields = mapTeamsAntragToFields(mapped);
        expect(fields.AntragId).toBe('ta-1');
        expect(fields.Title).toBe('Robotik-AG');
        expect(fields.Status).toBe('beantragt');
        expect(fields.TeamId).toBe('team-1');
    });

    it('erkennt Access-Denied / 403', () => {
        expect(isTeamsAntragAccessDeniedError(new Error('403 Forbidden'))).toBe(true);
        expect(isTeamsAntragAccessDeniedError(new Error('Authorization_RequestDenied'))).toBe(true);
        expect(isTeamsAntragAccessDeniedError(new Error('Liste fehlt'))).toBe(false);
    });

    it('überspringt Demo-Daten beim Push', async () => {
        const result = await pushTeamsAntrag({
            id: 'ta-demo',
            title: 'Demo-Team',
            status: 'beantragt',
            quelle: 'demo'
        });
        expect(result.ok).toBe(true);
        expect(result.skipped).toBe(true);
    });

    it('403 beim Pull behält lokale Anträge', async () => {
        const mem = new Map();
        globalThis.localStorage = {
            getItem: (key) => (mem.has(key) ? mem.get(key) : null),
            setItem: (key, value) => mem.set(key, String(value)),
            removeItem: (key) => mem.delete(key)
        };
        localStorage.setItem(
            'ms365-teams-antrag-sp-settings-v1',
            JSON.stringify({
                siteUrl: 'https://contoso.sharepoint.com/sites/schule',
                listAntraege: 'TeamAntraege'
            })
        );
        localStorage.setItem(
            'ms365-teams-antrag-v1',
            JSON.stringify({
                antraege: [
                    {
                        id: 'ta-local',
                        title: 'Lokal behalten',
                        art: 'ag',
                        zweck: 'Lokal gespeicherter Antrag',
                        status: 'beantragt',
                        quelle: 'ui'
                    }
                ],
                updatedAt: '2026-11-30T10:00:00Z'
            })
        );
        globalThis.window = globalThis;
        globalThis.window.ms365SpoGraph = {
            getGraphToken: async () => {
                throw new Error('403 Forbidden');
            },
            graphPathSite: () => '/sites/x',
            resolveSiteFromWebUrl: async () => ({ id: 'site', displayName: 'x' })
        };

        const result = await pullTeamsAntraegeFromSharePoint();
        expect(result.ok).toBe(false);
        expect(result.softError).toMatch(/Kein SharePoint-Zugriff/i);
        const state = JSON.parse(localStorage.getItem('ms365-teams-antrag-v1'));
        expect(state.antraege).toHaveLength(1);
        expect(state.antraege[0].id).toBe('ta-local');
    });
});

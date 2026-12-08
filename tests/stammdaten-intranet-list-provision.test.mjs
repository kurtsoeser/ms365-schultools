import { describe, expect, it, vi } from 'vitest';
import { createEmptyIntranetLists } from '../src/shared/stammdaten-intranet-list-provision.js';

function graphApi(existingLists = []) {
    const calls = [];
    return {
        calls,
        getGraphToken: vi.fn(async () => 'token'),
        resolveSiteFromWebUrl: vi.fn(async () => ({ id: 'site-id', displayName: 'Schule' })),
        graphPathSite: vi.fn((siteId) => '/sites/' + siteId),
        createGenericListPreferGraph: vi.fn(async (siteId, siteWebUrl, token, title) => {
            calls.push({
                method: 'POST',
                path: '/sites/' + siteId + '/lists',
                token,
                body: { displayName: title, list: { template: 'genericList' } },
                via: 'prefer',
                siteWebUrl
            });
            return { id: 'list-' + title, displayName: title, webUrl: 'https://example.test/' + title, via: 'spo' };
        }),
        graphJson: vi.fn(async (method, path, token, body) => {
            calls.push({ method, path, token, body });
            if (method === 'GET') return { value: existingLists };
            const title = body.displayName;
            return { id: 'list-' + title, displayName: title, webUrl: 'https://example.test/' + title };
        })
    };
}

describe('Intranet-Listen anlegen', () => {
    it('uses the standard titles and creates only missing empty lists', async () => {
        const graph = graphApi([{ id: 'existing-id', displayName: 'Fächer', webUrl: 'https://example.test/Fächer' }]);

        const result = await createEmptyIntranetLists('https://example.test/sites/school', {}, graph);

        expect(result.results).toHaveLength(7);
        expect(result.results.find((list) => list.kind === 'faecher')).toMatchObject({
            title: 'Fächer',
            listId: 'existing-id',
            created: false
        });
        const createdCalls = graph.calls.filter((call) => call.method === 'POST');
        expect(createdCalls).toHaveLength(6);
        expect(createdCalls[0].body).toEqual({
            displayName: 'Schülerinnen',
            list: { template: 'genericList' }
        });
        expect(createdCalls.every((call) => call.path === '/sites/site-id/lists')).toBe(true);
    });

    it('rejects duplicate configured titles before requesting a Graph token', async () => {
        const graph = graphApi();

        await expect(
            createEmptyIntranetLists(
                'https://example.test/sites/school',
                { schueler: 'Gemeinsam', faecher: 'Gemeinsam' },
                graph
            )
        ).rejects.toThrow('eindeutigen Namen');

        expect(graph.getGraphToken).not.toHaveBeenCalled();
        expect(graph.graphJson).not.toHaveBeenCalled();
    });
});

import { describe, expect, it, vi } from 'vitest';
import { createSchulstrukturMatchStore } from '../src/tools/schulstruktur-sync/schulstruktur-sync-match-store.js';

function createStore() {
    const state = {
        rows: [
            { id: 'person-1', typ: 'Person', personEmail: 'anna@schule.at', personName: 'Anna' }
        ],
        memberships: {},
        settings: {}
    };
    const api = {
        getSetup: vi.fn(() => ({ matched: { schueler: { graphGroupId: 'gid-students' } } })),
        patchSetup: vi.fn(),
        getCatalogLink: vi.fn(() => ({ displayName: 'Klasse 1A', mailNickname: 'klasse-1a' })),
        upsertCatalogLink: vi.fn()
    };
    const saveMatchState = vi.fn();
    const events = [];
    globalThis.window = {
        dispatchEvent: (event) => events.push(event)
    };
    globalThis.CustomEvent = class {
        constructor(type, init) {
            this.type = type;
            this.detail = init.detail;
        }
    };
    const store = createSchulstrukturMatchStore({
        loadState: vi.fn(() => state),
        loadMatchState: vi.fn(() => ({ links: {} })),
        saveMatchState,
        isStructureTreeRootId: (id) => String(id).startsWith('__root_'),
        mergeStructureTreeRootRow: (id) => ({ id, typ: 'Sammelgruppe' }),
        defaultStructureTreeRootRow: (id) => ({ id }),
        rootIds: ['__root_students__', '__root_teachers__', '__root_admin__'],
        catalogRefForStructureRow: (row) => row && row.typ === 'Gruppe'
            ? { kind: 'group', code: 'G1' }
            : null,
        applyMatchLinkUpdate: (links, id, patch) => ({
            ...links,
            [String(id)]: patch
        }),
        overlayCatalogOnMatchLinks: vi.fn((links, rows) => ({
            links,
            rootIds: rows.filter((row) => String(row.id).startsWith('__root_')).map((row) => row.id)
        })),
        getAppData: () => api
    });
    return { store, state, api, saveMatchState, events };
}

describe('schulstruktur-sync match store', () => {
    it('speichert Match, aktualisiert Directory und feuert Event', () => {
        const { store, api, saveMatchState, events } = createStore();

        const links = store.saveMatchLinkPublic(
            'person-1',
            '',
            'manuell',
            'user-1'
        );

        expect(saveMatchState).toHaveBeenCalledWith(links);
        expect(api.patchSetup).toHaveBeenCalledWith({
            directoryMatchByEmail: {
                'anna@schule.at': {
                    graphUserId: 'user-1',
                    displayName: 'Anna',
                    userPrincipalName: 'anna@schule.at'
                }
            }
        });
        expect(window.__ms365MatchLinks).toBe(links);
        expect(events[0]).toMatchObject({
            type: 'ms365-match-links-changed',
            detail: { links }
        });
    });

    it('overlayt Katalogdaten mit virtuellen Root-Zeilen', () => {
        const { store } = createStore();
        const result = store.effectiveMatchLinksFromStore();

        expect(result.rootIds).toEqual([
            '__root_students__',
            '__root_teachers__',
            '__root_admin__'
        ]);
    });

    it('liefert bei fehlendem App-Data-API den neutralen Setup-Fallback', () => {
        const { store } = createStore();
        const brokenApiStore = createSchulstrukturMatchStore({
            loadState: () => ({ rows: [], settings: {} }),
            loadMatchState: () => ({ links: {} }),
            saveMatchState: vi.fn(),
            isStructureTreeRootId: () => false,
            mergeStructureTreeRootRow: (id) => ({ id }),
            defaultStructureTreeRootRow: (id) => ({ id }),
            rootIds: [],
            catalogRefForStructureRow: () => null,
            applyMatchLinkUpdate: (links) => links,
            overlayCatalogOnMatchLinks: (links) => links,
            getAppData: () => ({
                getSetup: () => {
                    throw new Error('broken');
                }
            })
        });

        expect(store.readCatalogSetup()).toBeTruthy();
        expect(brokenApiStore.readCatalogSetup()).toEqual({
            catalogLinks: [],
            matched: {},
            directoryMatchByEmail: {}
        });
    });
});

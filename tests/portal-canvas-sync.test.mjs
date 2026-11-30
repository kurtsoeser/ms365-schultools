import { describe, expect, it } from 'vitest';
import {
    canvasLayoutUserKey,
    readCanvasLayoutRecord,
    writeCanvasLayout
} from '../src/shared/portal-canvas-layout.js';
import {
    PORTAL_CANVAS_SYNC_SCOPE,
    canvasSyncFileName,
    compareCanvasPayloads,
    pullCanvasFromOneDrive,
    readCanvasSyncMeta,
    syncCanvasWithOneDrive,
    writeCanvasSyncMeta
} from '../src/shared/portal-canvas-sync.js';

function memoryStorage() {
    const data = new Map();
    return {
        getItem(key) {
            return data.has(key) ? data.get(key) : null;
        },
        setItem(key, value) {
            data.set(key, String(value));
        }
    };
}

const IDENTITY = {
    email: 'kurt@schule.at',
    tenantId: 'tenant-123',
    persona: 'lehrer'
};

const TILE = { id: 'termine-liste', x: 0, y: 0, w: 4, h: 3 };

describe('Portal-Canvas OneDrive Sync', () => {
    it('bildet schmale, tenant- und persona-bezogene Dateinamen', () => {
        expect(PORTAL_CANVAS_SYNC_SCOPE).toBe('https://graph.microsoft.com/Files.ReadWrite.AppFolder');
        expect(canvasSyncFileName(IDENTITY)).toBe('portal-canvas-tenant-123-lehrer.json');
        expect(canvasSyncFileName({ ...IDENTITY, persona: 'schueler' })).toMatch(/-schueler\.json$/);
        expect(canvasLayoutUserKey(IDENTITY)).not.toBe(canvasLayoutUserKey({ ...IDENTITY, persona: 'schueler' }));
    });

    it('trennt Synchronisationsstatus nach Mandant und Persona', () => {
        const storage = memoryStorage();
        writeCanvasSyncMeta(storage, IDENTITY, { enabled: true, remoteETag: '"a"', lastSyncedAt: '2026-11-30T10:00:00Z' });
        expect(readCanvasSyncMeta(storage, IDENTITY)).toMatchObject({ enabled: true, remoteETag: '"a"' });
        expect(readCanvasSyncMeta(storage, { ...IDENTITY, persona: 'schueler' }).enabled).toBe(false);
        expect(readCanvasSyncMeta(storage, { ...IDENTITY, tenantId: 'tenant-2' }).enabled).toBe(false);
        expect(readCanvasSyncMeta(storage, { ...IDENTITY, email: 'andere@schule.at' }).enabled).toBe(false);
    });

    it('liest 404 als noch nicht vorhandene Canvas-Datei', async () => {
        const result = await pullCanvasFromOneDrive(IDENTITY, 'token', {
            getItem: async () => {
                const error = new Error('not found');
                error.status = 404;
                throw error;
            }
        });
        expect(result).toEqual({ exists: false, payload: null, eTag: '' });
    });

    it('lehnt eine Datei für einen anderen Mandanten ab', async () => {
        await expect(
            pullCanvasFromOneDrive(IDENTITY, 'token', {
                getItem: async () => ({ eTag: '"a"' }),
                getContent: async () => ({
                    v: 1,
                    tenantId: 'tenant-other',
                    persona: 'lehrer',
                    updatedAt: '2026-11-30T10:00:00Z',
                    tiles: [TILE]
                })
            })
        ).rejects.toThrow(/Mandanten|Profil/);
    });

    it('vergleicht Layouts anhand von Zeit und Inhalt', () => {
        const local = { updatedAt: '2026-11-30T10:00:00Z', tiles: [TILE] };
        const newer = { updatedAt: '2026-11-30T11:00:00Z', tiles: [TILE] };
        expect(compareCanvasPayloads(local, newer)).toBe('use-remote');
        expect(compareCanvasPayloads(newer, local)).toBe('push-local');
        expect(compareCanvasPayloads(local, local)).toBe('unchanged');
        expect(compareCanvasPayloads(
            { ...local, tiles: [TILE] },
            { ...local, tiles: [{ ...TILE, x: 4 }] }
        )).toBe('conflict');
    });

    it('übernimmt beim ersten Gerät den neueren OneDrive-Stand', async () => {
        const storage = memoryStorage();
        writeCanvasLayout(storage, IDENTITY, [TILE], '2026-11-30T09:00:00Z');
        const remote = {
            v: 1,
            tenantId: IDENTITY.tenantId,
            persona: 'lehrer',
            updatedAt: '2026-11-30T10:00:00Z',
            tiles: [{ ...TILE, x: 4 }]
        };
        const result = await syncCanvasWithOneDrive({
            storage,
            identity: IDENTITY,
            token: 'token',
            direction: 'auto',
            io: {
                getItem: async () => ({ eTag: '"remote"' }),
                getContent: async () => remote,
                put: async () => {
                    throw new Error('Soll nicht hochladen');
                }
            }
        });
        expect(result.action).toBe('used-remote');
        expect(readCanvasLayoutRecord(storage, IDENTITY).tiles[0].x).toBe(4);
        expect(result.meta.remoteETag).toBe('"remote"');
    });

    it('erkennt gleichzeitig geänderte lokale und entfernte Stände', async () => {
        const storage = memoryStorage();
        const local = writeCanvasLayout(storage, IDENTITY, [TILE], '2026-11-30T11:00:00Z');
        writeCanvasSyncMeta(storage, IDENTITY, {
            enabled: true,
            remoteETag: '"old"',
            lastSyncedAt: '2026-11-30T10:00:00Z'
        });
        const remote = {
            v: 1,
            tenantId: IDENTITY.tenantId,
            persona: 'lehrer',
            updatedAt: '2026-11-30T10:30:00Z',
            tiles: [{ ...TILE, x: 8 }]
        };
        let uploaded = false;
        const result = await syncCanvasWithOneDrive({
            storage,
            identity: IDENTITY,
            token: 'token',
            direction: 'auto',
            io: {
                getItem: async () => ({ eTag: '"new"' }),
                getContent: async () => remote,
                put: async () => {
                    uploaded = true;
                }
            }
        });
        expect(result.action).toBe('conflict');
        expect(result.record.updatedAt).toBe(local.updatedAt);
        expect(uploaded).toBe(false);
    });

    it('überschreibt bei gleichem Zeitstempel keinen abweichenden Erst-Sync', async () => {
        const storage = memoryStorage();
        writeCanvasLayout(storage, IDENTITY, [TILE], '2026-11-30T10:00:00Z');
        const result = await syncCanvasWithOneDrive({
            storage,
            identity: IDENTITY,
            token: 'token',
            direction: 'auto',
            io: {
                getItem: async () => ({ eTag: '"remote"' }),
                getContent: async () => ({
                    v: 1,
                    tenantId: IDENTITY.tenantId,
                    persona: 'lehrer',
                    updatedAt: '2026-11-30T10:00:00Z',
                    tiles: [{ ...TILE, x: 4 }]
                }),
                put: async () => {
                    throw new Error('Soll nicht überschreiben');
                }
            }
        });
        expect(result.action).toBe('conflict');
    });

    it('sendet den lokalen Stand mit ETag-Schutz an approot', async () => {
        const storage = memoryStorage();
        writeCanvasLayout(storage, IDENTITY, [TILE], '2026-11-30T11:00:00Z');
        const calls = [];
        const result = await syncCanvasWithOneDrive({
            storage,
            identity: IDENTITY,
            token: 'token',
            direction: 'local',
            io: {
                getItem: async () => ({ eTag: '"remote-old"' }),
                getContent: async () => ({
                    v: 1,
                    tenantId: IDENTITY.tenantId,
                    persona: 'lehrer',
                    updatedAt: '2026-11-30T10:00:00Z',
                    tiles: [{ ...TILE, x: 4 }]
                }),
                put: async (...args) => {
                    calls.push(args);
                    return { eTag: '"remote-new"' };
                }
            }
        });
        expect(result.action).toBe('pushed-local');
        expect(calls[0][0]).toBe('PUT');
        expect(calls[0][1]).toContain('/me/drive/special/approot:/portal-canvas-');
        expect(calls[0][4]['If-Match']).toBe('"remote-old"');
        expect(calls[0][5]).toMatchObject({ rawBody: true });
        expect(result.meta.remoteETag).toBe('"remote-new"');
    });

    it('persistiert das angezeigte Default erst nach erfolgreicher Zustimmung', async () => {
        const storage = memoryStorage();
        let uploaded = false;
        const result = await syncCanvasWithOneDrive({
            storage,
            identity: IDENTITY,
            token: 'token',
            direction: 'auto',
            fallbackTiles: [TILE],
            io: {
                getItem: async () => {
                    const error = new Error('not found');
                    error.status = 404;
                    throw error;
                },
                put: async () => {
                    uploaded = true;
                    return { eTag: '"created"' };
                }
            }
        });
        expect(uploaded).toBe(true);
        expect(result.action).toBe('pushed-local');
        expect(readCanvasLayoutRecord(storage, IDENTITY).tiles).toEqual([TILE]);
    });
});

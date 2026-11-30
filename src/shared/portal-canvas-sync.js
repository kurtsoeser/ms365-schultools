import { graphJson, graphRequest } from './graph-client.js';
import { readCanvasLayoutRecord, writeCanvasLayout } from './portal-canvas-layout.js';

export const PORTAL_CANVAS_SYNC_KEY = 'ms365-portal-canvas-sync-v1';
export const PORTAL_CANVAS_SYNC_SCOPE = 'https://graph.microsoft.com/Files.ReadWrite.AppFolder';
export const PORTAL_CANVAS_SYNC_FILE_PREFIX = 'portal-canvas';

function normalizePersona(persona) {
    return String(persona || '').trim().toLowerCase() === 'schueler' ? 'schueler' : 'lehrer';
}

/**
 * @param {{ tenantId?: string, persona?: string }} identity
 */
export function canvasSyncContextKey(identity) {
    const id = identity || {};
    const email = String(id.email || '')
        .trim()
        .toLowerCase() || 'anon';
    return String(id.tenantId || '').trim() + '|' + email + '|' + normalizePersona(id.persona);
}

/**
 * @param {{ tenantId?: string, persona?: string }} identity
 */
export function canvasSyncFileName(identity) {
    const id = identity || {};
    const tenant = encodeURIComponent(String(id.tenantId || '').trim() || 'local');
    return PORTAL_CANVAS_SYNC_FILE_PREFIX + '-' + tenant + '-' + normalizePersona(id.persona) + '.json';
}

/**
 * @param {{ tenantId?: string, persona?: string }} identity
 */
export function canvasSyncContentPath(identity) {
    return '/me/drive/special/approot:/' + canvasSyncFileName(identity) + ':/content';
}

/**
 * @param {{ tenantId?: string, persona?: string }} identity
 */
export function canvasSyncItemPath(identity) {
    return '/me/drive/special/approot:/' + canvasSyncFileName(identity) + ':';
}

function parseMetaBag(raw) {
    try {
        const bag = JSON.parse(String(raw || ''));
        if (bag && bag.contexts && typeof bag.contexts === 'object') {
            return { v: 1, contexts: bag.contexts };
        }
    } catch {
        /* Ungültige Sync-Metadaten werden wie ein deaktivierter Sync behandelt. */
    }
    return { v: 1, contexts: {} };
}

/**
 * @param {{ getItem: (key: string) => string|null }} storage
 * @param {{ tenantId?: string, persona?: string }} identity
 */
export function readCanvasSyncMeta(storage, identity) {
    const bag = parseMetaBag(storage && storage.getItem(PORTAL_CANVAS_SYNC_KEY));
    const key = canvasSyncContextKey(identity);
    const raw = bag.contexts[key];
    return {
        enabled: !!(raw && raw.enabled),
        remoteETag: String((raw && raw.remoteETag) || '').trim(),
        lastSyncedAt: String((raw && raw.lastSyncedAt) || '').trim()
    };
}

/**
 * @param {{ getItem: (key: string) => string|null, setItem: (key: string, value: string) => void }} storage
 * @param {{ tenantId?: string, persona?: string }} identity
 * @param {{ enabled?: boolean, remoteETag?: string, lastSyncedAt?: string }} patch
 */
export function writeCanvasSyncMeta(storage, identity, patch) {
    const bag = parseMetaBag(storage && storage.getItem(PORTAL_CANVAS_SYNC_KEY));
    const current = readCanvasSyncMeta(storage, identity);
    const next = {
        enabled: patch && typeof patch.enabled === 'boolean' ? patch.enabled : current.enabled,
        remoteETag: patch && Object.hasOwn(patch, 'remoteETag') ? String(patch.remoteETag || '').trim() : current.remoteETag,
        lastSyncedAt:
            patch && Object.hasOwn(patch, 'lastSyncedAt')
                ? String(patch.lastSyncedAt || '').trim()
                : current.lastSyncedAt
    };
    bag.contexts[canvasSyncContextKey(identity)] = next;
    storage.setItem(PORTAL_CANVAS_SYNC_KEY, JSON.stringify(bag));
    return next;
}

function validCanvasPayload(payload, identity) {
    if (!payload || typeof payload !== 'object') return false;
    if (!Array.isArray(payload.tiles)) return false;
    if (String(payload.tenantId || '').trim() !== String((identity && identity.tenantId) || '').trim()) return false;
    return normalizePersona(payload.persona) === normalizePersona(identity && identity.persona);
}

/**
 * @param {{ tenantId?: string, persona?: string }} identity
 * @param {string} token
 * @param {{ getItem?: Function, getContent?: Function }} [io]
 */
export async function pullCanvasFromOneDrive(identity, token, io) {
    const getItem = io && io.getItem ? io.getItem : graphJson;
    const getContent = io && io.getContent ? io.getContent : async function (method, path, accessToken, body, headers, opts) {
        if (method !== 'GET') throw new Error('Ungültige Canvas-Leseoperation.');
        return graphRequest(method, path, accessToken, body, headers, opts).then(async (res) => {
            const text = await res.text();
            let data = null;
            try {
                data = text ? JSON.parse(text) : null;
            } catch {
                throw new Error('Die OneDrive-Canvas-Datei enthält kein gültiges JSON.');
            }
            if (!res.ok) {
                const err = new Error('OneDrive-Canvas konnte nicht gelesen werden.');
                err.status = res.status;
                throw err;
            }
            return data;
        });
    };
    let item = null;
    try {
        item = await getItem('GET', canvasSyncItemPath(identity), token);
    } catch (error) {
        if (Number(error && error.status) === 404) return { exists: false, payload: null, eTag: '' };
        throw error;
    }
    const payload = await getContent('GET', canvasSyncContentPath(identity), token);
    if (!validCanvasPayload(payload, identity)) {
        throw new Error('Die OneDrive-Canvas-Datei passt nicht zu diesem Mandanten oder Profil.');
    }
    return {
        exists: true,
        payload,
        eTag: String((item && item.eTag) || '').trim()
    };
}

/**
 * @param {{ tenantId?: string, persona?: string }} identity
 * @param {object} payload
 * @param {string} token
 * @param {string} [expectedETag]
 * @param {{ put?: Function }} [io]
 */
export async function pushCanvasToOneDrive(identity, payload, token, expectedETag, io) {
    if (!validCanvasPayload(payload, identity)) {
        throw new Error('Das lokale Canvas-Layout kann nicht in diesen OneDrive-Kontext synchronisiert werden.');
    }
    const put = io && io.put
        ? io.put
        : function (method, path, accessToken, body, headers, opts) {
              return graphJson(method, path, accessToken, body, headers, opts);
          };
    const headers = { 'Content-Type': 'application/json' };
    if (expectedETag) headers['If-Match'] = expectedETag;
    return put(
        'PUT',
        canvasSyncContentPath(identity),
        token,
        JSON.stringify(payload),
        headers,
        { rawBody: true, maxRetries: 3 }
    );
}

/**
 * @param {{ updatedAt?: string, tiles?: object[] }|null} local
 * @param {{ updatedAt?: string, tiles?: object[] }|null} remote
 */
export function compareCanvasPayloads(local, remote) {
    if (!local && remote) return 'use-remote';
    if (local && !remote) return 'push-local';
    if (!local && !remote) return 'unchanged';
    const localTime = Date.parse(String(local.updatedAt || '')) || 0;
    const remoteTime = Date.parse(String(remote.updatedAt || '')) || 0;
    if (remoteTime > localTime) return 'use-remote';
    if (localTime > remoteTime) return 'push-local';
    const localTiles = JSON.stringify(local.tiles || []);
    const remoteTiles = JSON.stringify(remote.tiles || []);
    return localTiles === remoteTiles ? 'unchanged' : 'conflict';
}

/**
 * @param {{ storage: Storage, identity: object, token: string, direction?: 'auto'|'local'|'remote', fallbackTiles?: object[], io?: object }} opts
 */
export async function syncCanvasWithOneDrive(opts) {
    const o = opts || {};
    if (!o.storage || !o.identity || !o.token) throw new Error('OneDrive-Sync ist nicht vollständig initialisiert.');
    const remote = await pullCanvasFromOneDrive(o.identity, o.token, o.io);
    let local = readCanvasLayoutRecord(o.storage, o.identity);
    if (!local && !remote.exists && Array.isArray(o.fallbackTiles)) {
        local = writeCanvasLayout(o.storage, o.identity, o.fallbackTiles);
    }
    const direction = compareCanvasPayloads(local, remote.payload);
    const meta = readCanvasSyncMeta(o.storage, o.identity);
    const localDirty =
        !!(local && meta.lastSyncedAt) &&
        (Date.parse(local.updatedAt) || 0) > (Date.parse(meta.lastSyncedAt) || 0);
    const remoteChanged =
        !!(remote.exists && meta.remoteETag) && meta.remoteETag !== remote.eTag;

    if (
        o.direction === 'auto' &&
        localDirty &&
        remoteChanged &&
        compareCanvasPayloads(local, remote.payload) !== 'unchanged'
    ) {
        return { action: 'conflict', record: local, remote: remote.payload, meta };
    }

    if (o.direction === 'remote' && !remote.exists) {
        throw new Error('Die OneDrive-Canvas-Datei wurde vor der Auswahl gelöscht. Lokal bleibt unverändert.');
    }

    if (o.direction === 'remote' || (o.direction !== 'local' && direction === 'use-remote')) {
        writeCanvasLayout(o.storage, o.identity, remote.payload.tiles, remote.payload.updatedAt);
        const next = writeCanvasSyncMeta(o.storage, o.identity, {
            enabled: true,
            remoteETag: remote.eTag,
            lastSyncedAt: new Date().toISOString()
        });
        return { action: 'used-remote', record: readCanvasLayoutRecord(o.storage, o.identity), meta: next };
    }

    if (direction === 'unchanged' && o.direction !== 'local') {
        const next = writeCanvasSyncMeta(o.storage, o.identity, {
            enabled: true,
            remoteETag: remote.eTag,
            lastSyncedAt: new Date().toISOString()
        });
        return { action: 'unchanged', record: local, meta: next };
    }

    if (!local) {
        const next = writeCanvasSyncMeta(o.storage, o.identity, {
            enabled: true,
            remoteETag: remote.eTag,
            lastSyncedAt: new Date().toISOString()
        });
        return { action: 'unchanged', record: null, meta: next };
    }

    if (direction === 'conflict' && o.direction !== 'local' && o.direction !== 'remote') {
        return { action: 'conflict', record: local, remote: remote.payload, meta };
    }

    const uploaded = await pushCanvasToOneDrive(
        o.identity,
        local,
        o.token,
        remote.exists ? remote.eTag : '',
        o.io
    );
    const next = writeCanvasSyncMeta(o.storage, o.identity, {
        enabled: true,
        remoteETag: String((uploaded && uploaded.eTag) || '').trim(),
        lastSyncedAt: new Date().toISOString()
    });
    return { action: 'pushed-local', record: local, meta: next };
}

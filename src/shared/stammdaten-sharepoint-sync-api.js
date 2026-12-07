/**
 * Graph-API: Stammdaten-Backup in die IT-Dokumentbibliothek schreiben / lesen.
 * Kein Seiten-DOM – nutzt ms365SpoGraph + ms365BrowserBackup.
 */
import {
    DEFAULT_FOLDER,
    CURRENT_FILE,
    buildDriveRelativePath,
    encodeDriveRootPath,
    normalizeDriveListFolder,
    describeRemoteBackup,
    isItLibraryConfigured,
    normalizeItLibraryMeta,
    buildBackupPickerEntries,
    isLikelyFreshLocalBackup,
    shouldRefuseEmptyLocalPush
} from './stammdaten-sharepoint-sync-logic.js';
import {
    buildConfigBundleFromBackup,
    mergeSchulOrganigrammIntoSchooltoolContainer,
    SCHUL_ORGANIGRAMM_CONFIG_PART_ID,
    isConfigBundleManifest,
    parseConfigBundlePart,
    mergeConfigPartsLocalStorage
} from './stammdaten-sharepoint-config-bundle.js';

const SCOPES_GRAPH = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Sites.ReadWrite.All',
    'https://graph.microsoft.com/Group.Read.All'
];

/** Legacy (ein Mandant pro Browser); wird in Mandanten-Map migriert. */
const IT_META_KEY = 'ms365-stammdaten-it-library-v1';
const SYNC_META_KEY = 'ms365-stammdaten-spo-sync-v1';
const IT_META_BY_TENANT_KEY = 'ms365-stammdaten-it-library-by-tenant-v2';
const SYNC_META_BY_TENANT_KEY = 'ms365-stammdaten-spo-sync-by-tenant-v2';
const FORM_DRAFT_KEY = 'ms365-su-form-draft-v1';

function getG() {
    const G = typeof window !== 'undefined' ? window.ms365SpoGraph : null;
    if (!G) throw new Error('SharePoint-Graph-Helfer nicht geladen (spo-graph-shared.js).');
    return G;
}

function getTenantIdSync() {
    try {
        if (typeof window.ms365AuthGetAccountInfo === 'function') {
            const info = window.ms365AuthGetAccountInfo();
            if (info && info.tenantId) return String(info.tenantId).trim();
        }
    } catch {
        /* ignore */
    }
    return '';
}

function readJsonMap(storageKey) {
    try {
        const raw = localStorage.getItem(storageKey);
        const parsed = raw ? JSON.parse(raw) : {};
        return parsed && typeof parsed === 'object' ? parsed : {};
    } catch {
        return {};
    }
}

function writeJsonMap(storageKey, map) {
    try {
        localStorage.setItem(storageKey, JSON.stringify(map || {}));
    } catch {
        /* ignore */
    }
}

function readLegacyItMeta() {
    try {
        return normalizeItLibraryMeta(JSON.parse(localStorage.getItem(IT_META_KEY) || '{}') || {});
    } catch {
        return {};
    }
}

function readSetupItMeta() {
    try {
        const setup =
            window.ms365AppDataV2 && typeof window.ms365AppDataV2.getSetup === 'function'
                ? window.ms365AppDataV2.getSetup()
                : null;
        if (setup && setup.stammdatenItLibrary && typeof setup.stammdatenItLibrary === 'object') {
            return normalizeItLibraryMeta(setup.stammdatenItLibrary);
        }
    } catch {
        /* ignore */
    }
    return {};
}

export function readItLibraryFormDraft() {
    try {
        const raw = localStorage.getItem(FORM_DRAFT_KEY);
        if (!raw) return {};
        const parsed = JSON.parse(raw);
        return parsed && typeof parsed === 'object' ? parsed : {};
    } catch {
        return {};
    }
}

/**
 * @param {Partial<{ siteUrl: string, libraryTitle: string, itGroup: string, folder: string, keepDated: boolean }>} patch
 */
export function writeItLibraryFormDraft(patch) {
    const cur = readItLibraryFormDraft();
    const next = Object.assign({}, cur, patch || {});
    try {
        localStorage.setItem(FORM_DRAFT_KEY, JSON.stringify(next));
    } catch {
        /* ignore */
    }
    try {
        sessionStorage.setItem(FORM_DRAFT_KEY, JSON.stringify(next));
    } catch {
        /* ignore */
    }
    return next;
}

function mergeItMetaParts() {
    const parts = [readLegacyItMeta(), readSetupItMeta()];
    const out = {};
    parts.forEach(function (p) {
        Object.keys(p).forEach(function (k) {
            const v = p[k];
            if (v != null && v !== '') out[k] = v;
        });
    });
    return normalizeItLibraryMeta(out);
}

function loadItMetaFromTenantStore(tenantId) {
    if (!tenantId) return null;
    const map = readJsonMap(IT_META_BY_TENANT_KEY);
    const entry = map[tenantId];
    if (!entry || typeof entry !== 'object') return null;
    const meta = normalizeItLibraryMeta(entry);
    if (!Object.keys(meta).some(function (k) {
        return meta[k] != null && meta[k] !== '' && meta[k] !== false;
    })) {
        return null;
    }
    return meta;
}

function persistItMetaToTenantStore(tenantId, meta) {
    if (!tenantId) return;
    const map = readJsonMap(IT_META_BY_TENANT_KEY);
    map[tenantId] = normalizeItLibraryMeta(meta);
    writeJsonMap(IT_META_BY_TENANT_KEY, map);
}

function loadSyncMetaFromTenantStore(tenantId) {
    if (!tenantId) return null;
    const map = readJsonMap(SYNC_META_BY_TENANT_KEY);
    const entry = map[tenantId];
    return entry && typeof entry === 'object' ? entry : null;
}

function persistSyncMetaToTenantStore(tenantId, meta) {
    if (!tenantId) return;
    const map = readJsonMap(SYNC_META_BY_TENANT_KEY);
    map[tenantId] = meta || {};
    writeJsonMap(SYNC_META_BY_TENANT_KEY, map);
}

export function loadItMeta() {
    const tenantId = getTenantIdSync();
    let meta = loadItMetaFromTenantStore(tenantId);
    if (meta && isItLibraryConfigured(meta)) {
        return meta;
    }

    const migrated = mergeItMetaParts();
    if (isItLibraryConfigured(migrated)) {
        if (tenantId) persistItMetaToTenantStore(tenantId, migrated);
        return migrated;
    }

    if (
        meta &&
        Object.keys(meta).some(function (k) {
            return meta[k] != null && meta[k] !== '' && meta[k] !== false;
        })
    ) {
        return meta;
    }
    if (Object.keys(migrated).length) return migrated;
    return {};
}

export function saveItMeta(meta) {
    const m = normalizeItLibraryMeta(meta || {});
    const tenantId = getTenantIdSync();
    if (tenantId) {
        persistItMetaToTenantStore(tenantId, m);
    }
    try {
        localStorage.setItem(IT_META_KEY, JSON.stringify(m));
    } catch {
        /* ignore */
    }
    try {
        if (window.ms365AppDataV2 && typeof window.ms365AppDataV2.patchSetup === 'function') {
            window.ms365AppDataV2.patchSetup({ stammdatenItLibrary: m });
        }
    } catch {
        /* ignore */
    }
}

export function loadLocalSyncMeta() {
    const tenantId = getTenantIdSync();
    const fromTenant = loadSyncMetaFromTenantStore(tenantId);
    if (fromTenant) return fromTenant;
    try {
        return JSON.parse(localStorage.getItem(SYNC_META_KEY) || '{}') || {};
    } catch {
        return {};
    }
}

export function saveLocalSyncMeta(meta) {
    const m = meta || {};
    const tenantId = getTenantIdSync();
    if (tenantId) {
        persistSyncMetaToTenantStore(tenantId, m);
    }
    try {
        localStorage.setItem(SYNC_META_KEY, JSON.stringify(m));
    } catch {
        /* ignore */
    }
}

/**
 * Lokale Änderungen als „noch nicht auf SharePoint“ markieren.
 * @param {boolean} [dirty=true]
 */
export function setLocalDirty(dirty) {
    const cur = loadLocalSyncMeta();
    const next = Object.assign({}, cur, {
        dirty: dirty !== false,
        pendingError: dirty === false ? null : cur.pendingError || null
    });
    saveLocalSyncMeta(next);
    return next;
}

export function isLocalDirty() {
    const m = loadLocalSyncMeta();
    return !!(m && m.dirty);
}

export function isReady() {
    return isItLibraryConfigured(loadItMeta());
}

/**
 * Relativer Pfad zur Übergabe-/Einrichtungsseite.
 * @param {string} [fromPath] document.location.pathname
 */
export function setupPageHref(fromPath) {
    const p = String(fromPath || (typeof location !== 'undefined' ? location.pathname : '') || '');
    const inTools = /\/tools\//i.test(p) || /\\tools\\/i.test(p);
    return (inTools ? 'stammdaten-uebergabe.html' : 'tools/stammdaten-uebergabe.html') + '#setup';
}

export function requireItLibrary() {
    const it = loadItMeta();
    if (!isItLibraryConfigured(it)) {
        const err = new Error('IT-Bibliothek noch nicht eingerichtet.');
        err.code = 'IT_LIBRARY_MISSING';
        throw err;
    }
    return it;
}

async function ensureGraphToken() {
    return getG().getGraphToken(SCOPES_GRAPH);
}

export async function getJsonAtDrivePath(driveId, relativePath, token) {
    const G = getG();
    const enc = encodeDriveRootPath(relativePath);
    const url = G.graphBase('v1.0') + '/drives/' + encodeURIComponent(driveId) + '/' + enc + '/content';
    const res = await fetch(url, { method: 'GET', headers: { Authorization: 'Bearer ' + token } });
    if (res.status === 404) return null;
    const text = await res.text();
    if (!res.ok) {
        throw new Error('Download fehlgeschlagen (' + relativePath + '): HTTP ' + res.status);
    }
    if (!text) return null;
    try {
        return JSON.parse(text);
    } catch {
        throw new Error('Ungültiges JSON: ' + relativePath);
    }
}

/**
 * @param {object} payload Vollbackup
 * @param {{ tenantId?: string, backupsFolder?: string }} [opts]
 */
export async function uploadConfigBundle(payload, opts) {
    const options = opts || {};
    const it = requireItLibrary();
    const token = await ensureGraphToken();
    const backupsFolder = String(options.backupsFolder || DEFAULT_FOLDER).trim() || DEFAULT_FOLDER;
    const monolithPath = buildDriveRelativePath(backupsFolder, CURRENT_FILE);
    const bundle = buildConfigBundleFromBackup(payload, {
        tenantId: options.tenantId || getTenantIdSync(),
        monolithPath: monolithPath
    });
    for (let i = 0; i < bundle.files.length; i++) {
        const f = bundle.files[i];
        await putJsonOnDrive(it.driveId, f.path, JSON.stringify(f.body, null, 2), token);
    }
    await putJsonOnDrive(
        it.driveId,
        bundle.manifestPath,
        JSON.stringify(bundle.manifest, null, 2),
        token
    );
    return bundle;
}

/**
 * @returns {Promise<{ manifest: object|null, parts: object[], manifestPath: string }>}
 */
export async function downloadConfigBundle(_opts) {
    const it = requireItLibrary();
    const token = await ensureGraphToken();
    const bundle = buildConfigBundleFromBackup({ localStorage: {} });
    const manifestPath = bundle.manifestPath;
    const manifest = await getJsonAtDrivePath(it.driveId, manifestPath, token);
    if (!isConfigBundleManifest(manifest)) {
        return { manifest: null, parts: [], manifestPath: manifestPath };
    }
    /** @type {object[]} */
    const parts = [];
    const files = Array.isArray(manifest.files) ? manifest.files : [];
    for (let i = 0; i < files.length; i++) {
        const entry = files[i] || {};
        const path = String(entry.path || '').trim();
        const id = String(entry.id || '').trim();
        if (!path || !id) continue;
        const raw = await getJsonAtDrivePath(it.driveId, path, token);
        const parsed = parseConfigBundlePart(raw, id);
        if (parsed) parts.push(parsed);
    }
    return { manifest: manifest, parts: parts, manifestPath: manifestPath };
}

/**
 * @param {{ reload?: boolean, syncMeta?: object }} [opts]
 */
export async function applyConfigBundleFromSharePoint(opts) {
    const options = opts || {};
    const downloaded = await downloadConfigBundle();
    if (!downloaded.manifest || !downloaded.parts.length) {
        return { applied: false, reason: 'no-manifest' };
    }
    const patch = mergeConfigPartsLocalStorage(downloaded.parts);
    const orgPart = (downloaded.parts || []).find(function (p) {
        return (
            p &&
            String(p.bundlePart || '') === SCHUL_ORGANIGRAMM_CONFIG_PART_ID &&
            p.schulOrganigramm &&
            typeof p.schulOrganigramm === 'object'
        );
    });
    if (orgPart && orgPart.schulOrganigramm) {
        try {
            const raw = patch['ms365-schooltool-data-v2'];
            let container = null;
            if (raw != null && raw !== '') {
                container = typeof raw === 'object' ? raw : JSON.parse(String(raw));
            } else if (typeof localStorage !== 'undefined') {
                const cur = localStorage.getItem('ms365-schooltool-data-v2');
                if (cur) container = JSON.parse(cur);
            }
            if (container) {
                const merged = mergeSchulOrganigrammIntoSchooltoolContainer(
                    container,
                    orgPart.schulOrganigramm
                );
                patch['ms365-schooltool-data-v2'] =
                    typeof merged === 'string' ? merged : JSON.stringify(merged);
            }
        } catch {
            /* Organigramm-Merge optional */
        }
    }
    const bb = window.ms365BrowserBackup;
    if (!bb || typeof bb.mergeLocalStoragePatch !== 'function') {
        throw new Error('Backup-Modul fehlt (mergeLocalStoragePatch).');
    }
    const result = bb.mergeLocalStoragePatch(patch);
    const meta =
        options.syncMeta ||
        Object.assign({}, loadLocalSyncMeta(), {
            at: new Date().toISOString(),
            direction: 'pull',
            dirty: false,
            pendingError: null,
            configBundleAppliedAt: new Date().toISOString(),
            configManifestFingerprint: String(downloaded.manifest.contentFingerprint || ''),
            configPartCount: downloaded.parts.length
        });
    saveLocalSyncMeta(meta);
    try {
        window.dispatchEvent(
            new CustomEvent('ms365-tenant-settings-changed', {
                detail: { source: 'spo-config-bundle-import' }
            })
        );
    } catch {
        /* ignore */
    }
    if (options.reload !== false) {
        window.setTimeout(function () {
            window.location.reload();
        }, 80);
    }
    return { applied: true, manifest: downloaded.manifest, result: result, meta: meta };
}

export async function putJsonOnDrive(driveId, relativePath, jsonText, token) {
    const G = getG();
    const enc = encodeDriveRootPath(relativePath);
    const url = G.graphBase('v1.0') + '/drives/' + encodeURIComponent(driveId) + '/' + enc + '/content';
    const res = await fetch(url, {
        method: 'PUT',
        headers: {
            Authorization: 'Bearer ' + token,
            'Content-Type': 'application/json; charset=utf-8'
        },
        body: jsonText
    });
    const text = await res.text();
    let data = null;
    try {
        data = text ? JSON.parse(text) : {};
    } catch {
        data = { raw: text };
    }
    if (!res.ok) {
        const msg =
            data && data.error && data.error.message ? data.error.message : text || String(res.status);
        throw new Error('Upload fehlgeschlagen: ' + msg);
    }
    return data;
}

export async function listDriveFolder(driveId, folder, token) {
    const G = getG();
    const rel = normalizeDriveListFolder(folder);
    const select =
        'id,name,size,lastModifiedDateTime,eTag,cTag,webUrl,file,folder,parentReference';
    let path;
    if (!rel) {
        path =
            '/drives/' +
            encodeURIComponent(driveId) +
            '/root/children?$select=' +
            select +
            '&$top=200';
    } else {
        const enc = encodeDriveRootPath(rel);
        path =
            '/drives/' +
            encodeURIComponent(driveId) +
            '/' +
            enc +
            '/children?$select=' +
            select +
            '&$top=200';
    }
    try {
        return await G.graphJson('GET', path, token, undefined, 'v1.0');
    } catch (e) {
        const msg = e && e.message ? String(e.message) : String(e);
        if (/itemNotFound|404|not found/i.test(msg)) return { value: [] };
        throw e;
    }
}

/**
 * Löscht genau ein Drive-Item in der IT-Bibliothek.
 * @param {string} driveId
 * @param {string} itemId
 * @param {string} token
 * @returns {Promise<{ deleted: boolean, itemId: string }>}
 */
export async function deleteDriveItem(driveId, itemId, token) {
    const G = getG();
    const id = String(itemId || '').trim();
    if (!id) throw new Error('Keine Datei ausgewählt.');
    const path =
        '/drives/' +
        encodeURIComponent(driveId) +
        '/items/' +
        encodeURIComponent(id);
    const res = await G.graphJson('DELETE', path, token, undefined, 'v1.0');
    return { deleted: true, itemId: id, result: res || null };
}

/**
 * @returns {Promise<{ blob: Blob, contentType: string }>}
 */
export async function downloadDriveItemBlob(driveId, itemId, token) {
    const G = getG();
    const url =
        G.graphBase('v1.0') +
        '/drives/' +
        encodeURIComponent(driveId) +
        '/items/' +
        encodeURIComponent(itemId) +
        '/content';
    const res = await fetch(url, { method: 'GET', headers: { Authorization: 'Bearer ' + token } });
    if (!res.ok) {
        const errText = await res.text().catch(function () {
            return '';
        });
        throw new Error('Download fehlgeschlagen: HTTP ' + res.status + (errText ? ' – ' + errText.slice(0, 120) : ''));
    }
    const blob = await res.blob();
    const contentType = res.headers.get('content-type') || blob.type || 'application/octet-stream';
    return { blob: blob, contentType: contentType };
}

export async function downloadDriveItem(driveId, itemId, token) {
    const G = getG();
    const url =
        G.graphBase('v1.0') +
        '/drives/' +
        encodeURIComponent(driveId) +
        '/items/' +
        encodeURIComponent(itemId) +
        '/content';
    const res = await fetch(url, { method: 'GET', headers: { Authorization: 'Bearer ' + token } });
    const text = await res.text();
    if (!res.ok) throw new Error('Download fehlgeschlagen: HTTP ' + res.status);
    return JSON.parse(text);
}

async function buildPayloadJson() {
    const bb = window.ms365BrowserBackup;
    if (!bb || (typeof bb.buildBackupAsync !== 'function' && typeof bb.buildBackup !== 'function')) {
        throw new Error('Browser-Backup-Modul fehlt.');
    }
    const payload =
        typeof bb.buildBackupAsync === 'function' ? await bb.buildBackupAsync() : bb.buildBackup();
    return { payload: payload, text: JSON.stringify(payload, null, 2) };
}

/**
 * @param {{ folder?: string, keepDated?: boolean, siteUrl?: string, force?: boolean, checkConflict?: boolean }} [opts]
 * keepDated: Standard true – zusätzlich zur aktuellen Datei eine datierte Kopie im gleichen Ordner.
 * checkConflict: bei abweichendem Remote-Stand nicht blind überschreiben (außer force).
 */
export async function uploadCurrentBackup(opts) {
    const options = opts || {};
    const it = requireItLibrary();
    const folder = String(options.folder || DEFAULT_FOLDER).trim() || DEFAULT_FOLDER;
    const keepDated = options.keepDated !== false;
    const built = await buildPayloadJson();
    const token = await ensureGraphToken();
    const currentPath = buildDriveRelativePath(folder, CURRENT_FILE);

    if (options.checkConflict !== false && options.force !== true) {
        const localMeta = loadLocalSyncMeta();
        const knownLm = localMeta && String(localMeta.remoteLastModified || '').trim();
        const knownFp = localMeta && String(localMeta.contentFingerprint || '').trim();
        // Leerer lokaler Stand darf eine volle SharePoint-Sicherung nie überschreiben
        // (auch wenn Meta „same-modified“ sagt – z. B. nach lokalem Datenverlust).
        if (isLikelyFreshLocalBackup(built.payload)) {
            try {
                const remoteProbe = await getCurrentBackupRemoteInfo({ folder: folder });
                if (remoteProbe && remoteProbe.exists) {
                    let remotePayload = null;
                    try {
                        const preview = await downloadCurrentBackup({
                            folder: folder,
                            apply: false,
                            recordMeta: false
                        });
                        remotePayload = preview.payload || null;
                    } catch {
                        remotePayload = null;
                    }
                    const refuseByContent = !!(
                        remotePayload && shouldRefuseEmptyLocalPush(built.payload, remotePayload)
                    );
                    const refuseBySize = !remotePayload && Number(remoteProbe.size || 0) > 50 * 1024;
                    if (refuseByContent || refuseBySize) {
                        const err = new Error(
                            'Lokaler Stand ist leer – SharePoint-Sicherung wurde nicht überschrieben. Bitte zuerst von SharePoint laden.'
                        );
                        err.code = 'spo-refuse-empty-push';
                        err.remotePayload = remotePayload;
                        err.remoteItem = remoteProbe;
                        throw err;
                    }
                }
            } catch (e) {
                if (e && e.code === 'spo-refuse-empty-push') throw e;
                /* Probe optional */
            }
        }
        if (knownLm) {
            const remoteInfo = await getCurrentBackupRemoteInfo({ folder: folder });
            const remoteLm =
                remoteInfo && remoteInfo.exists ? String(remoteInfo.lastModifiedDateTime || '').trim() : '';
            if (remoteInfo && remoteInfo.exists && remoteLm && remoteLm !== knownLm) {
                const localFp = String((built.payload && built.payload.contentFingerprint) || '').trim();
                // Remote-Zeitstempel weicht ab – Inhalt prüfen, bevor wir blockieren oder überschreiben.
                if (knownFp && localFp && localFp === knownFp) {
                    // Lokal unverändert: Remote nicht mit altem Stand überschreiben.
                    const metaSkip = Object.assign({}, localMeta, {
                        remoteLastModified: remoteLm,
                        remoteETag: remoteInfo.eTag || localMeta.remoteETag || '',
                        dirty: false,
                        pendingError: null
                    });
                    saveLocalSyncMeta(metaSkip);
                    return {
                        item: remoteInfo,
                        meta: metaSkip,
                        payload: built.payload,
                        skipped: true,
                        reason: 'remote-newer'
                    };
                }
                if (knownFp && localFp && localFp !== knownFp) {
                    let remoteFp = '';
                    let remotePayload = null;
                    let remoteItem = remoteInfo;
                    try {
                        const preview = await downloadCurrentBackup({
                            folder: folder,
                            apply: false,
                            recordMeta: false
                        });
                        remotePayload = preview.payload || null;
                        remoteItem = preview.item || remoteInfo;
                        remoteFp = String(
                            (remotePayload && remotePayload.contentFingerprint) || ''
                        ).trim();
                    } catch {
                        /* Download fehlgeschlagen → vorsichtig Konflikt melden */
                    }
                    if (remoteFp && remoteFp === localFp) {
                        // Gleicher Inhalt, nur Zeitstempel anders → Meta nachziehen, kein Upload nötig.
                        const metaSame = Object.assign({}, localMeta, {
                            remoteLastModified:
                                (remoteItem && remoteItem.lastModifiedDateTime) || remoteLm,
                            remoteETag:
                                (remoteItem && (remoteItem.eTag || remoteItem.cTag)) ||
                                remoteInfo.eTag ||
                                localMeta.remoteETag ||
                                '',
                            remoteExportedAt: (remotePayload && remotePayload.exportedAt) || '',
                            contentFingerprint: localFp,
                            dirty: false,
                            pendingError: null
                        });
                        saveLocalSyncMeta(metaSame);
                        return {
                            item: remoteItem,
                            meta: metaSame,
                            payload: built.payload,
                            skipped: true,
                            reason: 'same-content'
                        };
                    }
                    if (remoteFp && remoteFp === knownFp) {
                        // Remote-Inhalt noch der bekannte Stand; nur lokal geändert → Push ist sicher.
                    } else {
                        const err = new Error(
                            'Konflikt: SharePoint-Sicherung und lokaler Stand wurden beide geändert. Bitte abgleichen – nichts wurde überschrieben.'
                        );
                        err.code = 'spo-push-conflict';
                        err.remotePayload = remotePayload;
                        err.remoteItem = remoteItem;
                        throw err;
                    }
                }
            }
        }
    }

    const item = await putJsonOnDrive(it.driveId, currentPath, built.text, token);
    const configManifestFingerprint = '';
    let datedName = '';
    if (keepDated && window.ms365BrowserBackup && typeof window.ms365BrowserBackup.backupFilename === 'function') {
        datedName = window.ms365BrowserBackup.backupFilename(new Date());
        await putJsonOnDrive(it.driveId, buildDriveRelativePath(folder, datedName), built.text, token);
    }
    let verifiedPayload = null;
    try {
        verifiedPayload = await getJsonAtDrivePath(it.driveId, currentPath, token);
    } catch (e) {
        throw new Error(
            'Upload abgeschlossen, aber die vollständige Sicherungsdatei konnte nicht verifiziert werden: ' +
                (e && e.message ? e.message : String(e))
        );
    }
    const localSerialized = JSON.stringify(built.payload);
    const remoteSerialized = JSON.stringify(verifiedPayload);
    const remoteFingerprint = String(
        (verifiedPayload && verifiedPayload.contentFingerprint) || ''
    ).trim();
    const localFingerprint = String((built.payload && built.payload.contentFingerprint) || '').trim();
    if (
        !verifiedPayload ||
        remoteSerialized !== localSerialized ||
        (localFingerprint && remoteFingerprint !== localFingerprint)
    ) {
        const err = new Error(
            'Upload nicht vollständig verifiziert: Die SharePoint-Datei weicht vom erzeugten Browser-Backup ab.'
        );
        err.code = 'spo-upload-verification-failed';
        err.remotePayload = verifiedPayload;
        throw err;
    }
    if (datedName) {
        try {
            const verifiedDated = await getJsonAtDrivePath(
                it.driveId,
                buildDriveRelativePath(folder, datedName),
                token
            );
            if (!verifiedDated || JSON.stringify(verifiedDated) !== localSerialized) {
                throw new Error('Datierte Kopie weicht ab.');
            }
        } catch (e) {
            throw new Error(
                'Aktuelle Sicherung wurde hochgeladen, aber die datierte Kopie konnte nicht verifiziert werden: ' +
                    (e && e.message ? e.message : String(e))
            );
        }
    }
    const webUrl = (item && item.webUrl) || it.webUrl || '';
    const meta = {
        at: new Date().toISOString(),
        direction: 'push',
        fileName: CURRENT_FILE,
        folder: folder,
        webUrl: webUrl,
        siteUrl: options.siteUrl || it.siteUrl || '',
        driveId: it.driveId,
        summary: describeRemoteBackup(built.payload),
        remoteETag: (item && (item.eTag || item.cTag)) || '',
        remoteLastModified: (item && item.lastModifiedDateTime) || '',
        remoteExportedAt: (built.payload && built.payload.exportedAt) || '',
        contentFingerprint: (built.payload && built.payload.contentFingerprint) || '',
        configManifestFingerprint: configManifestFingerprint,
        dirty: false,
        pendingError: null
    };
    saveLocalSyncMeta(meta);
    try {
        localStorage.setItem('ms365-last-backup-export-at', new Date().toISOString());
        localStorage.setItem('ms365-onboarding-backup-verified-v1', '1');
    } catch {
        /* ignore */
    }
    return { item: item, meta: meta, payload: built.payload, datedName: datedName || '' };
}

/**
 * Metadaten der aktuellen Backup-Datei (ohne Inhalt).
 * @param {{ folder?: string }} [opts]
 * @returns {Promise<{ exists: boolean, id?: string, name?: string, lastModifiedDateTime?: string, eTag?: string, size?: number, webUrl?: string }>}
 */
export async function getCurrentBackupRemoteInfo(opts) {
    const options = opts || {};
    try {
        const cur = await findCurrentBackupItem(options);
        return {
            exists: true,
            id: cur.id,
            name: cur.name,
            lastModifiedDateTime: cur.lastModifiedDateTime || '',
            eTag: cur.eTag || cur.cTag || '',
            size: cur.size,
            webUrl: cur.webUrl || ''
        };
    } catch (e) {
        const msg = e && e.message ? String(e.message) : String(e);
        if (/nicht gefunden|itemNotFound|404|not found/i.test(msg)) {
            return { exists: false };
        }
        throw e;
    }
}

/**
 * @param {{ folder?: string }} [opts]
 * @returns {Promise<{ id: string, name: string }>}
 */
export async function findCurrentBackupItem(opts) {
    const options = opts || {};
    const it = requireItLibrary();
    const folder = String(options.folder || DEFAULT_FOLDER).trim() || DEFAULT_FOLDER;
    const token = await ensureGraphToken();
    const data = await listDriveFolder(it.driveId, folder, token);
    const items = (data && data.value) || [];
    const cur = items.find(function (i) {
        return i && i.file && String(i.name || '') === CURRENT_FILE;
    });
    if (!cur) throw new Error('Datei „' + CURRENT_FILE + '“ nicht gefunden.');
    return cur;
}

/**
 * Listet importierbare Backup-JSON-Dateien im IT-Ordner (Standard: Backups).
 * @param {{ folder?: string }} [opts]
 * @returns {Promise<import('./stammdaten-sharepoint-sync-logic.js').BackupPickerEntry[]>}
 */
export async function listImportableBackupFiles(opts) {
    const options = opts || {};
    const it = requireItLibrary();
    const folder = String(options.folder || DEFAULT_FOLDER).trim() || DEFAULT_FOLDER;
    const token = await ensureGraphToken();
    const data = await listDriveFolder(it.driveId, folder, token);
    return buildBackupPickerEntries((data && data.value) || [], { folder: folder });
}

/**
 * Lädt ein Backup per Drive-Item-ID (oder die aktuelle Datei, wenn keine ID).
 * @param {{ folder?: string, apply?: boolean, recordMeta?: boolean, itemId?: string, item?: { id?: string, name?: string, webUrl?: string, lastModifiedDateTime?: string, eTag?: string, cTag?: string }, fileName?: string }} [opts]
 * apply=false: nur laden/prüfen, nicht importieren.
 */
export async function downloadBackupByItem(opts) {
    const options = opts || {};
    const it = requireItLibrary();
    const folder = String(options.folder || DEFAULT_FOLDER).trim() || DEFAULT_FOLDER;
    const token = await ensureGraphToken();
    let cur = options.item || null;
    const itemId = String((cur && cur.id) || options.itemId || '').trim();
    if (!itemId) {
        cur = await findCurrentBackupItem({ folder: folder });
    } else if (!cur || !cur.name) {
        const listed = await listDriveFolder(it.driveId, folder, token);
        const items = (listed && listed.value) || [];
        cur =
            items.find(function (i) {
                return i && String(i.id || '') === itemId;
            }) || { id: itemId, name: options.fileName || CURRENT_FILE };
    }
    const obj = await downloadDriveItem(it.driveId, cur.id, token);
    const bb = window.ms365BrowserBackup;
    if (!bb || typeof bb.isBackupPayload !== 'function') throw new Error('Backup-Modul fehlt.');
    if (!bb.isBackupPayload(obj) && !bb.isLegacyAppDataPayload(obj)) {
        throw new Error('Datei ist kein erkanntes MS365-Browser-Backup.');
    }
    if (options.apply !== false) {
        if (typeof bb.importPayload === 'function') {
            await bb.importPayload(obj);
        } else if (typeof bb.applyBackupAsync === 'function') {
            await bb.applyBackupAsync(obj);
        } else {
            bb.applyBackup(obj);
        }
    }
    const fileName = String(cur.name || options.fileName || CURRENT_FILE).trim() || CURRENT_FILE;
    const meta = {
        at: new Date().toISOString(),
        direction: 'pull',
        fileName: fileName,
        folder: folder,
        webUrl: (cur && cur.webUrl) || it.webUrl || '',
        siteUrl: it.siteUrl || '',
        driveId: it.driveId,
        summary: describeRemoteBackup(obj),
        remoteETag: (cur && (cur.eTag || cur.cTag)) || '',
        remoteLastModified: (cur && cur.lastModifiedDateTime) || '',
        remoteExportedAt: (obj && obj.exportedAt) || '',
        contentFingerprint: (obj && obj.contentFingerprint) || '',
        dirty: false,
        pendingError: null
    };
    if (options.apply !== false || options.recordMeta) {
        saveLocalSyncMeta(meta);
    }
    return { payload: obj, item: cur, meta: meta };
}

/**
 * @param {{ folder?: string, apply?: boolean, recordMeta?: boolean }} [opts]
 * apply=false: nur laden/prüfen, nicht importieren.
 */
export async function downloadCurrentBackup(opts) {
    return downloadBackupByItem(opts || {});
}

export default {
    SCOPES_GRAPH,
    loadItMeta,
    saveItMeta,
    loadLocalSyncMeta,
    saveLocalSyncMeta,
    setLocalDirty,
    isLocalDirty,
    isReady,
    setupPageHref,
    requireItLibrary,
    putJsonOnDrive,
    listDriveFolder,
    deleteDriveItem,
    downloadDriveItemBlob,
    downloadDriveItem,
    uploadCurrentBackup,
    getCurrentBackupRemoteInfo,
    findCurrentBackupItem,
    listImportableBackupFiles,
    downloadBackupByItem,
    downloadCurrentBackup,
    getJsonAtDrivePath,
    uploadConfigBundle,
    downloadConfigBundle,
    applyConfigBundleFromSharePoint
};

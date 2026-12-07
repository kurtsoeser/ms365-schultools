/**
 * Automatischer Stammdaten-Abgleich mit SharePoint (IT-Bibliothek).
 *
 * Phase 1: einmaliger Pull nach Login (pro Tab-Session)
 * Phase 2: debounced Push nach lokalen Änderungen + Flush beim Verlassen
 * Phase 3: Versionsvergleich (lastModified / exportedAt) + Status-Events
 *
 * Voraussetzung: IT-Bibliothek eingerichtet, User angemeldet.
 *
 * Lokal-First-Umbau: bei isSpoNetworkSyncAllowed() === false startet nichts
 * und Push/Pull sind no-ops (siehe stammdaten-local-first.js).
 */
import {
    isSpoNetworkSyncAllowed,
    localFirstStatusMessage,
    localFirstShortLabel
} from './stammdaten-local-first.js';
import { bootstrapSchoolSiteFromLicense } from './tenant-school-site-bootstrap.js';
import {
    DEFAULT_FOLDER,
    IT_LIBRARY_TITLE,
    isItLibraryConfigured,
    compareBackupPayloads,
    isAutoSyncIgnoredChangeSource,
    isLikelyFreshLocalBackup,
    shouldApplyRemoteBackup,
    formatSyncStatusDe,
    formatItLibraryLinkSkipDe
} from './stammdaten-sharepoint-sync-logic.js';
import {
    isReady,
    loadItMeta,
    loadLocalSyncMeta,
    saveLocalSyncMeta,
    setLocalDirty,
    isLocalDirty,
    setupPageHref,
    getCurrentBackupRemoteInfo,
    downloadCurrentBackup,
    uploadCurrentBackup
} from './stammdaten-sharepoint-sync-api.js';
import { tryAutoLinkItLibrary } from './stammdaten-sharepoint-auto-link.js';
import {
    shouldPromptForMissingItLibrary,
    promptForMissingItLibrary
} from './stammdaten-sharepoint-it-library-prompt.js';
import { resolveSharePointImportChoice } from './stammdaten-sharepoint-import-prompt.js';
import {
    applySharePointBackupLocally,
    applySharePointSelectiveImportLocally
} from './stammdaten-sharepoint-pull-apply.js';
import { isCurrentItStorageAdmin } from './stammdaten-it-admin-policy.js';

const SESSION_PULL_KEY_PREFIX = 'ms365-spo-auto-pull-done-v1';
const SESSION_LINK_FAIL_TOAST_PREFIX = 'ms365-spo-link-fail-toast-v1';
const PUSH_DEBOUNCE_MS = 3000;
const FOLDER = DEFAULT_FOLDER;

/** @type {{ phase: string, error: string, lastPullAt: string, lastPushAt: string, message: string }} */
let live = {
    phase: 'idle',
    error: '',
    lastPullAt: '',
    lastPushAt: '',
    message: ''
};

let started = false;
let pushTimer = null;
let pushInFlight = null;
let pullInFlight = null;
let suppressPushUntil = 0;
let retryTimer = null;
let retryCount = 0;

function toast(m, opts) {
    if (!isCurrentItStorageAdmin()) return;
    if (typeof window.ms365ShowToast === 'function') {
        window.ms365ShowToast(m, opts || {});
        return;
    }
    if (typeof window.ms365ToastOrAlert === 'function') window.ms365ToastOrAlert(m);
}

function sessionLinkFailToastKey() {
    let tid = '';
    try {
        if (typeof window.ms365AuthGetAccountInfo === 'function') {
            const info = window.ms365AuthGetAccountInfo();
            tid = info && info.tenantId ? String(info.tenantId).trim() : '';
        }
    } catch {
        /* ignore */
    }
    return SESSION_LINK_FAIL_TOAST_PREFIX + (tid ? ':' + tid : '');
}

function wasLinkFailToastShown() {
    try {
        return sessionStorage.getItem(sessionLinkFailToastKey()) === '1';
    } catch {
        return false;
    }
}

function markLinkFailToastShown() {
    try {
        sessionStorage.setItem(sessionLinkFailToastKey(), '1');
    } catch {
        /* ignore */
    }
}

/**
 * Einmal pro Sitzung: sichtbarer Hinweis inkl. Link zur Einrichtung.
 * @param {{ skipped?: string, linked?: boolean }|null|undefined} linkResult
 */
function notifyItLibraryLinkFailure(linkResult) {
    if (!linkResult || linkResult.linked) return;
    if (!isCurrentItStorageAdmin()) return;
    const skipped = String(linkResult.skipped || '');
    if (
        !skipped ||
        skipped === 'already-configured' ||
        skipped === 'prompt-declined' ||
        skipped === 'prompt-already-done' ||
        skipped === 'prompt-cancelled' ||
        skipped === 'goto-setup' ||
        skipped === 'invalid-url'
    ) {
        return;
    }
    if (wasLinkFailToastShown()) return;
    markLinkFailToastShown();

    const detail = formatItLibraryLinkSkipDe(skipped);
    const href = setupPageHref();
    const msg =
        (detail || 'IT-Sicherungsbibliothek noch nicht verknüpft.') +
        ' → Stammdaten-Übergabe öffnen (' +
        href +
        ')';
    setLive({
        phase: 'idle',
        error: skipped,
        message: (detail || formatSyncStatusDe({ ready: false })) + ' · Einrichtung: ' + href
    });
    toast(msg, { kind: 'warning', title: 'IT-Sicherung', durationMs: 12000 });
}

function isLoggedIn() {
    try {
        return typeof window.ms365AuthIsLoggedIn === 'function' && !!window.ms365AuthIsLoggedIn();
    } catch {
        return false;
    }
}

function sessionPullKey() {
    let tid = '';
    try {
        if (typeof window.ms365AuthGetAccountInfo === 'function') {
            const info = window.ms365AuthGetAccountInfo();
            tid = info && info.tenantId ? String(info.tenantId).trim() : '';
        }
    } catch {
        /* ignore */
    }
    return SESSION_PULL_KEY_PREFIX + (tid ? ':' + tid : '');
}

function sessionPullDone() {
    try {
        return sessionStorage.getItem(sessionPullKey()) === '1';
    } catch {
        return false;
    }
}

function markSessionPullDone() {
    try {
        sessionStorage.setItem(sessionPullKey(), '1');
    } catch {
        /* ignore */
    }
}

function liveStatusSig(status) {
    const s = status && typeof status === 'object' ? status : {};
    return [
        s.phase || '',
        s.dirty ? '1' : '0',
        s.error || '',
        s.message || '',
        s.shortLabel || '',
        s.lastAt || '',
        s.lastDirection || ''
    ].join('|');
}

let lastSpoStatusSig = '';

function setLive(partial) {
    live = Object.assign({}, live, partial || {});
    let detail;
    try {
        detail = getStatus();
    } catch {
        detail = null;
    }
    const sig = liveStatusSig(detail);
    if (sig === lastSpoStatusSig) return;
    lastSpoStatusSig = sig;
    try {
        window.dispatchEvent(
            new CustomEvent('ms365-spo-sync-status', {
                detail: detail
            })
        );
    } catch {
        /* ignore */
    }
}

export function getStatus() {
    if (!isSpoNetworkSyncAllowed()) {
        return {
            ready: false,
            phase: 'local-first',
            dirty: false,
            error: '',
            lastAt: '',
            lastDirection: '',
            lastPullAt: '',
            lastPushAt: '',
            libraryTitle: IT_LIBRARY_TITLE,
            localFirst: true,
            message: localFirstStatusMessage(),
            shortLabel: localFirstShortLabel()
        };
    }
    const meta = loadLocalSyncMeta();
    const it = loadItMeta();
    const ready = isReady();
    const dirty = !!(meta && meta.dirty) || live.phase === 'pushing';
    const lastAt = meta && meta.at ? meta.at : live.lastPushAt || live.lastPullAt || '';
    const lastDirection = (meta && meta.direction) || '';
    return {
        ready: ready,
        phase: live.phase,
        dirty: !!dirty,
        error: live.error || (meta && meta.pendingError) || '',
        lastAt: lastAt,
        lastDirection: lastDirection,
        lastPullAt: live.lastPullAt,
        lastPushAt: live.lastPushAt,
        libraryTitle: (it && it.listTitle) || IT_LIBRARY_TITLE,
        localFirst: false,
        message: live.message || formatSyncStatusDe({
            ready: ready,
            phase: live.phase,
            dirty: !!dirty,
            lastAt: lastAt,
            lastDirection: lastDirection,
            error: live.error,
            libraryTitle: (it && it.listTitle) || IT_LIBRARY_TITLE
        })
    };
}

function canRunNetworkSync() {
    if (!isSpoNetworkSyncAllowed()) return false;
    return isReady() && isLoggedIn();
}

function preferNoReloadOnSpoApply() {
    try {
        const p = String((window.location && window.location.pathname) || '');
        return /freistellung-planer\.html/i.test(p);
    } catch {
        return false;
    }
}

/**
 * Phase 1: SharePoint → lokal (einmal pro Tab-Session).
 * @param {{ force?: boolean, reloadOnApply?: boolean }} [opts]
 */
function getLocalBackupOrNull() {
    try {
        const bb = window.ms365BrowserBackup;
        if (bb && typeof bb.buildBackup === 'function') return bb.buildBackup();
    } catch {
        /* ignore */
    }
    return null;
}

function hasUnsyncedLocalChanges() {
    // Leerer Browser / leere Stammdaten-Shell: Fingerprint-Drift darf Pull nicht blockieren
    // und keinen leeren Push auslösen (sonst bleibt SharePoint ungenutzt bzw. wird überschrieben).
    try {
        if (isLikelyFreshLocalBackup(getLocalBackupOrNull())) return false;
    } catch {
        /* ignore */
    }
    if (isLocalDirty()) return true;
    // Fingerprint nur werten, wenn wir schon einmal mit SharePoint abgeglichen haben.
    // Sonst würde „nie gesynct“ jeden Session-Pull blockieren (leerer Browser käme nie zu SPO).
    const meta = loadLocalSyncMeta();
    if (!meta || !String(meta.contentFingerprint || '').trim()) return false;
    return fingerprintChanged();
}

export async function runSessionPull(opts) {
    const options = opts || {};
    if (!isCurrentItStorageAdmin()) return { skipped: true, reason: 'not-it-admin' };
    if (!isSpoNetworkSyncAllowed()) return { skipped: true, reason: 'local-first' };
    if (!options.force && sessionPullDone()) return { skipped: true, reason: 'session-done' };
    if (!canRunNetworkSync()) return { skipped: true, reason: 'not-ready' };
    if (pullInFlight) return pullInFlight;

    pullInFlight = (async function () {
        setLive({ phase: 'pulling', error: '', message: 'Lade Stammdaten von SharePoint …' });
        try {
            // Push zuerst abwarten – sonst Race (Pull überschreibt, was gerade hochgeladen wird).
            if (pushInFlight) {
                try {
                    await pushInFlight;
                } catch {
                    /* Push-Fehler: unten Dirty prüfen */
                }
            }

            if (hasUnsyncedLocalChanges()) {
                // Lokale Änderungen / Drift nicht überschreiben – zuerst pushen.
                if (!isLocalDirty()) setLocalDirty(true);
                markSessionPullDone();
                setLive({ phase: 'idle', message: '' });
                schedulePush(0);
                return { skipped: true, reason: 'local-dirty' };
            }

            const remote = await getCurrentBackupRemoteInfo({ folder: FOLDER });
            const localMeta = loadLocalSyncMeta();
            const decision = shouldApplyRemoteBackup({
                remoteExists: !!(remote && remote.exists),
                remoteLastModified: remote && remote.lastModifiedDateTime,
                remoteExportedAt: '',
                localDirty: false,
                localRemoteLastModified: localMeta && localMeta.remoteLastModified,
                localRemoteExportedAt: localMeta && localMeta.remoteExportedAt
            });

            if (!remote.exists) {
                markSessionPullDone();
                setLive({ phase: 'idle', message: 'Noch kein Backup auf SharePoint' });
                return { skipped: true, reason: 'missing' };
            }

            const localSnapEarly = getLocalBackupOrNull();
            const localFresh = isLikelyFreshLocalBackup(localSnapEarly);

            if (!decision.apply && decision.reason !== 'never-synced') {
                // Bei same-modified fertig – außer lokal ist leer: Meta kann noch auf die
                // volle SharePoint-Datei zeigen, obwohl der Browser-Inhalt weg ist.
                if (
                    (decision.reason === 'same-modified' || decision.reason === 'local-current') &&
                    !localFresh
                ) {
                    markSessionPullDone();
                    setLive({ phase: 'idle', message: '' });
                    return { skipped: true, reason: decision.reason };
                }
            }

            const preview = await downloadCurrentBackup({
                folder: FOLDER,
                apply: false,
                recordMeta: false
            });
            const payload = preview.payload || {};
            const item = preview.item || {};
            const decision2 = shouldApplyRemoteBackup({
                remoteExists: true,
                remoteLastModified: item.lastModifiedDateTime || remote.lastModifiedDateTime,
                remoteExportedAt: payload.exportedAt || '',
                localDirty: false,
                localRemoteLastModified: localFresh
                    ? ''
                    : localMeta && localMeta.remoteLastModified,
                localRemoteExportedAt: localFresh ? '' : localMeta && localMeta.remoteExportedAt
            });

            const syncMetaFromRemote = {
                at: new Date().toISOString(),
                direction: 'pull',
                fileName: item.name || 'ms365-stammdaten-aktuell.json',
                folder: FOLDER,
                webUrl: item.webUrl || remote.webUrl || '',
                siteUrl: (loadItMeta() && loadItMeta().siteUrl) || '',
                driveId: (loadItMeta() && loadItMeta().driveId) || '',
                summary: payload.schoolName || payload.domain || '',
                remoteETag: item.eTag || item.cTag || remote.eTag || '',
                remoteLastModified: item.lastModifiedDateTime || remote.lastModifiedDateTime || '',
                remoteExportedAt: payload.exportedAt || '',
                contentFingerprint: payload.contentFingerprint || '',
                dirty: false,
                pendingError: null
            };

            const cmp = compareBackupPayloads(localSnapEarly || getLocalBackupOrNull(), payload);

            if (cmp.identical && !localFresh) {
                saveLocalSyncMeta(
                    Object.assign({}, loadLocalSyncMeta(), {
                        remoteETag: syncMetaFromRemote.remoteETag,
                        remoteLastModified: syncMetaFromRemote.remoteLastModified,
                        remoteExportedAt: syncMetaFromRemote.remoteExportedAt,
                        contentFingerprint: syncMetaFromRemote.contentFingerprint,
                        dirty: false
                    })
                );
                markSessionPullDone();
                setLive({ phase: 'idle', message: '' });
                return { skipped: true, reason: 'identical' };
            }

            if (!decision2.apply && options.auto !== false && !localFresh) {
                saveLocalSyncMeta(
                    Object.assign({}, loadLocalSyncMeta(), {
                        remoteETag: syncMetaFromRemote.remoteETag,
                        remoteLastModified: syncMetaFromRemote.remoteLastModified,
                        remoteExportedAt: syncMetaFromRemote.remoteExportedAt,
                        dirty: false
                    })
                );
                markSessionPullDone();
                setLive({ phase: 'idle', message: '' });
                return { skipped: true, reason: decision2.reason };
            }

            const choice = await resolveSharePointImportChoice(payload, {
                auto: options.auto !== false,
                remoteLastModified: syncMetaFromRemote.remoteLastModified
            });

            if (choice === 'skip') {
                saveLocalSyncMeta(
                    Object.assign({}, loadLocalSyncMeta(), {
                        remoteETag: syncMetaFromRemote.remoteETag,
                        remoteLastModified: syncMetaFromRemote.remoteLastModified,
                        remoteExportedAt: syncMetaFromRemote.remoteExportedAt,
                        dirty: false
                    })
                );
                markSessionPullDone();
                setLive({ phase: 'idle', message: '' });
                return { skipped: true, reason: 'identical' };
            }

            markSessionPullDone();

            if (choice === 'keep-local') {
                setLive({ phase: 'idle', message: 'Lokaler Stand behalten (SharePoint unverändert).' });
                return { skipped: true, reason: 'keep-local' };
            }

            if (choice === 'push-local') {
                suppressPushUntil = Date.now() + 5000;
                await uploadCurrentBackup({ folder: FOLDER, force: true, checkConflict: false });
                setLive({ phase: 'idle', message: 'Lokaler Stand nach SharePoint gesichert.' });
                toast('Lokaler Stand nach SharePoint gesichert.');
                return { pushed: true };
            }

            // Direkt vor dem Überschreiben nochmals prüfen (Edits während Download/Dialog).
            if (hasUnsyncedLocalChanges()) {
                if (!isLocalDirty()) setLocalDirty(true);
                setLive({
                    phase: 'idle',
                    message: 'Lokale Änderungen erkannt – SharePoint-Import abgebrochen.'
                });
                toast('Lokale Änderungen erkannt – Import abgebrochen, Ihre Daten bleiben erhalten.', {
                    kind: 'warning'
                });
                schedulePush(0);
                return { skipped: true, reason: 'local-changed-during-pull' };
            }

            if (choice && typeof choice === 'object' && choice.action === 'import-selective') {
                suppressPushUntil = Date.now() + 5000;
                live.lastPullAt = syncMetaFromRemote.at;
                applySharePointSelectiveImportLocally(
                    payload,
                    choice.selectedIds || [],
                    syncMetaFromRemote,
                    { reload: options.reloadOnApply !== false }
                );
                setLive({ phase: 'idle', error: '', message: 'Auswahl aus SharePoint übernommen' });
                toast('Auswahl aus SharePoint übernommen.');
                return { applied: true, selective: true, payload: payload };
            }

            suppressPushUntil = Date.now() + 5000;
            live.lastPullAt = syncMetaFromRemote.at;
            setLive({ phase: 'idle', error: '', message: 'Schul-/App-Daten von SharePoint übernommen' });
            await applySharePointBackupLocally(payload, syncMetaFromRemote, {
                reload: options.reloadOnApply !== false
            });
            toast('Vollständiges Schul-/App-Backup von SharePoint übernommen.');
            return { applied: true, payload: payload, monolith: true, configBundle: false };
        } catch (e) {
            const msg = e && e.message ? String(e.message) : String(e);
            // Einmal pro Session markieren, damit Login-Seiten nicht in einer Fehler-Schleife landen
            markSessionPullDone();
            setLive({ phase: 'error', error: msg, message: msg });
            return { error: msg };
        } finally {
            pullInFlight = null;
            if (live.phase === 'pulling') setLive({ phase: 'idle' });
        }
    })();

    return pullInFlight;
}

let conflictResolveInFlight = null;

function backupComparePageHref() {
    try {
        const p = String((window.location && window.location.pathname) || '');
        const inTools = /\/tools\//i.test(p) || /\\tools\\/i.test(p);
        return (inTools ? '' : 'tools/') + 'stammdaten-backup-abgleich.html?run=1';
    } catch {
        return 'tools/stammdaten-backup-abgleich.html?run=1';
    }
}

/**
 * Push-Konflikt: Vergleichsdialog – Nutzer wählt Import / lokal behalten / hochladen.
 * @param {{ remotePayload?: object|null, remoteItem?: object|null }} conflict
 */
async function resolvePushConflict(conflict) {
    if (conflictResolveInFlight) return conflictResolveInFlight;
    conflictResolveInFlight = (async function () {
        const info = conflict || {};
        let payload = info.remotePayload;
        let item = info.remoteItem || {};
        if (!payload) {
            const preview = await downloadCurrentBackup({
                folder: FOLDER,
                apply: false,
                recordMeta: false
            });
            payload = preview.payload || {};
            item = preview.item || item;
        }
        setLive({
            phase: 'idle',
            message: 'Sync-Konflikt – bitte lokal und SharePoint abgleichen.'
        });
        toast('Lokal und SharePoint weichen ab – bitte entscheiden, welcher Stand gilt.', {
            kind: 'warning'
        });
        const choice = await resolveSharePointImportChoice(payload, {
            auto: false,
            remoteLastModified: item.lastModifiedDateTime || ''
        });

        if (choice === 'skip' || choice === 'keep-local') {
            toast('Lokaler Stand behalten. Hochladen später über Backup-Abgleich möglich.');
            return { skipped: true, reason: 'conflict-keep-local' };
        }
        if (choice === 'push-local') {
            const result = await uploadCurrentBackup({
                folder: FOLDER,
                force: true,
                checkConflict: false
            });
            live.lastPushAt = new Date().toISOString();
            setLive({ phase: 'idle', error: '', message: 'Lokaler Stand nach SharePoint gesichert.' });
            toast('Lokaler Stand nach SharePoint gesichert.');
            return { ok: true, result: result, resolved: 'push-local' };
        }
        if (choice && typeof choice === 'object' && choice.action === 'import-selective') {
            suppressPushUntil = Date.now() + 5000;
            applySharePointSelectiveImportLocally(payload, choice.selectedIds || [], null, {
                reload: true
            });
            toast('Auswahl aus SharePoint übernommen.');
            return { applied: true, selective: true, resolved: 'import-selective' };
        }
        if (choice === 'import') {
            suppressPushUntil = Date.now() + 5000;
            const syncMeta = {
                at: new Date().toISOString(),
                direction: 'pull',
                fileName: (item && item.name) || 'ms365-stammdaten-aktuell.json',
                folder: FOLDER,
                webUrl: (item && item.webUrl) || '',
                remoteETag: (item && (item.eTag || item.cTag)) || '',
                remoteLastModified: (item && item.lastModifiedDateTime) || '',
                remoteExportedAt: (payload && payload.exportedAt) || '',
                contentFingerprint: (payload && payload.contentFingerprint) || '',
                dirty: false,
                pendingError: null
            };
            await applySharePointBackupLocally(payload, syncMeta, { reload: true });
            toast('SharePoint-Stand übernommen.');
            return { applied: true, resolved: 'import' };
        }
        return { skipped: true, reason: 'conflict-unresolved' };
    })()
        .catch(function (e) {
            const msg = e && e.message ? String(e.message) : String(e);
            toast(
                'Abgleich nicht möglich: ' +
                    msg +
                    ' – öffne Backup-Abgleich manuell.',
                { kind: 'warning' }
            );
            try {
                window.location.href = backupComparePageHref();
            } catch {
                /* ignore */
            }
            return { error: msg, reason: 'conflict-resolve-failed' };
        })
        .finally(function () {
            conflictResolveInFlight = null;
        });
    return conflictResolveInFlight;
}

/**
 * Phase 2: lokal → SharePoint.
 * @param {{ keepDated?: boolean, reason?: string, force?: boolean, checkConflict?: boolean, resolveConflict?: boolean }} [opts]
 */
export async function runPush(opts) {
    const options = opts || {};
    if (!isCurrentItStorageAdmin()) return { skipped: true, reason: 'not-it-admin' };
    if (!isSpoNetworkSyncAllowed()) return { skipped: true, reason: 'local-first' };
    if (!canRunNetworkSync()) return { skipped: true, reason: 'not-ready' };
    if (Date.now() < suppressPushUntil) return { skipped: true, reason: 'suppressed' };
    if (pullInFlight) return { skipped: true, reason: 'pull-in-flight' };
    if (conflictResolveInFlight) return { skipped: true, reason: 'conflict-resolve-in-flight' };
    if (pushInFlight) return pushInFlight;

    pushInFlight = (async function () {
        setLive({ phase: 'pushing', error: '', message: 'Sichere Stammdaten nach SharePoint …' });
        try {
            const result = await uploadCurrentBackup({
                folder: FOLDER,
                keepDated: options.keepDated,
                force: options.force === true,
                checkConflict: options.checkConflict !== false
            });
            retryCount = 0;
            if (retryTimer) {
                clearTimeout(retryTimer);
                retryTimer = null;
            }
            live.lastPushAt = new Date().toISOString();
            setLive({ phase: 'idle', error: '', message: '' });
            return { ok: true, result: result };
        } catch (e) {
            const msg = e && e.message ? String(e.message) : String(e);
            const isConflict = e && (e.code === 'spo-push-conflict' || /Konflikt/i.test(msg));
            const isEmptyPush = e && e.code === 'spo-refuse-empty-push';
            try {
                const cur = loadLocalSyncMeta();
                // Leerer Push: Dirty nicht festnageln – sonst blockiert jeder Reload den Pull erneut.
                saveLocalSyncMeta(
                    Object.assign({}, cur, {
                        dirty: isEmptyPush ? false : true,
                        pendingError: isEmptyPush ? null : msg
                    })
                );
            } catch {
                /* ignore */
            }
            setLive({ phase: 'error', error: msg, message: msg });
            if (isEmptyPush && options.resolveConflict !== false && e.remotePayload) {
                pushInFlight = null;
                toast(msg, { kind: 'warning', title: 'SharePoint-Sicherung' });
                try {
                    const choice = await resolveSharePointImportChoice(e.remotePayload, {
                        auto: false,
                        remoteLastModified:
                            (e.remoteItem && e.remoteItem.lastModifiedDateTime) || ''
                    });
                    if (choice === 'import') {
                        await applySharePointBackupLocally(e.remotePayload, null, { reload: true });
                        return { applied: true, reason: 'empty-push-recovered' };
                    }
                    if (choice && typeof choice === 'object' && choice.action === 'import-selective') {
                        applySharePointSelectiveImportLocally(
                            e.remotePayload,
                            choice.selectedIds || [],
                            null,
                            { reload: true }
                        );
                        return { applied: true, selective: true, reason: 'empty-push-recovered' };
                    }
                } catch {
                    /* Dialog optional */
                }
                return { skipped: true, reason: 'refuse-empty-push' };
            }
            if (isConflict && options.resolveConflict !== false) {
                // pushInFlight freigeben, damit Resolve pushen/importieren darf
                pushInFlight = null;
                return await resolvePushConflict({
                    remotePayload: e.remotePayload || null,
                    remoteItem: e.remoteItem || null
                });
            }
            if (!isConflict && retryCount < 3) {
                retryCount += 1;
                const delay = 15000 * retryCount;
                if (retryTimer) clearTimeout(retryTimer);
                retryTimer = setTimeout(function () {
                    retryTimer = null;
                    runPush({ reason: 'retry-' + retryCount, resolveConflict: false }).catch(function () {
                        /* Fehler bleibt über loadLocalSyncMeta/getStatus sichtbar */
                    });
                }, delay);
            }
            if (isConflict) {
                toast(msg + ' Öffne: Backup-Abgleich.', { kind: 'warning' });
            }
            return { error: msg };
        } finally {
            pushInFlight = null;
            if (live.phase === 'pushing') setLive({ phase: 'idle' });
        }
    })();

    return pushInFlight;
}

export function schedulePush(delayMs) {
    if (!canRunNetworkSync()) return;
    if (Date.now() < suppressPushUntil) return;
    const ms = delayMs == null ? PUSH_DEBOUNCE_MS : Math.max(0, Number(delayMs) || 0);
    if (pushTimer) {
        clearTimeout(pushTimer);
        pushTimer = null;
    }
    setLocalDirty(true);
    // Kein Status-Broadcast bei jedem Debounce-Reset (Header-Flackern)
    if (live && live.message) setLive({ message: '' });
    pushTimer = setTimeout(function () {
        pushTimer = null;
        runPush({ reason: 'debounce' }).then(function () {
            try {
                const detail = getStatus();
                const sig = liveStatusSig(detail);
                if (sig === lastSpoStatusSig) return;
                lastSpoStatusSig = sig;
                window.dispatchEvent(new CustomEvent('ms365-spo-sync-status', { detail: detail }));
            } catch {
                /* ignore */
            }
        });
    }, ms);
}

/** Offene Änderungen sofort schreiben (Tab-Wechsel / Schließen). */
export function flushPush() {
    if (pushTimer) {
        clearTimeout(pushTimer);
        pushTimer = null;
    }
    if (!canRunNetworkSync()) return Promise.resolve({ skipped: true });
    if (!isLocalDirty() && !fingerprintChanged() && live.phase !== 'pushing') {
        return Promise.resolve({ skipped: true });
    }
    return runPush({ reason: 'flush' });
}

function onTenantSettingsChanged(ev) {
    const detail = (ev && ev.detail) || {};
    const src = detail.source || detail.reason || '';
    if (!isCurrentItStorageAdmin()) return;
    if (isAutoSyncIgnoredChangeSource(src)) return;
    if (!canRunNetworkSync()) return;
    schedulePush(PUSH_DEBOUNCE_MS);
}

function onLocalDataChanged(ev) {
    const detail = (ev && ev.detail) || {};
    const src = detail.source || '';
    if (!isCurrentItStorageAdmin()) return;
    if (isAutoSyncIgnoredChangeSource(src)) return;
    if (!canRunNetworkSync()) return;
    schedulePush(PUSH_DEBOUNCE_MS);
}

function localFingerprint() {
    try {
        const bb = window.ms365BrowserBackup;
        if (bb && typeof bb.contentFingerprint === 'function') return bb.contentFingerprint();
    } catch {
        /* ignore */
    }
    return '';
}

function fingerprintChanged() {
    const meta = loadLocalSyncMeta();
    const fp = localFingerprint();
    if (!fp) return isLocalDirty();
    if (!meta || !meta.contentFingerprint) return true;
    return String(meta.contentFingerprint) !== String(fp);
}

let authBootstrapInFlight = null;

function onAuthReady() {
    if (!isLoggedIn()) return;
    if (authBootstrapInFlight) return;
    if (!isCurrentItStorageAdmin()) return;
    authBootstrapInFlight = (async function () {
        try {
            if (!isItLibraryConfigured(loadItMeta())) {
                setLive({ phase: 'linking', message: 'Suche IT-Sicherungsbibliothek …' });
                let linkResult = await tryAutoLinkItLibrary({ allowDiscover: true });
                if ((!linkResult || !linkResult.linked) && shouldPromptForMissingItLibrary(linkResult)) {
                    try {
                        const prompted = await promptForMissingItLibrary(linkResult || {});
                        if (prompted && prompted.linked) linkResult = prompted;
                    } catch {
                        /* Prompt optional */
                    }
                }
                if (linkResult && linkResult.linked) {
                    const title = loadItMeta().listTitle || IT_LIBRARY_TITLE;
                    const via =
                        linkResult.via === 'site-search' || linkResult.via === 'discover'
                            ? ' im Tenant gefunden und'
                            : linkResult.via === 'prompt'
                              ? ' per Site-URL'
                              : '';
                    const msg = 'IT-Sicherungsbibliothek' + via + ' verknüpft („' + title + '“).';
                    setLive({ phase: 'idle', error: '', message: msg });
                    toast(msg, { kind: 'success', title: 'IT-Sicherung' });
                } else {
                    notifyItLibraryLinkFailure(linkResult);
                }
            }
        } catch {
            /* Auto-Verknüpfung optional */
        }
        await runSessionPull({ reloadOnApply: !preferNoReloadOnSpoApply() });
        try {
            window.dispatchEvent(new CustomEvent('ms365-spo-sync-status', { detail: getStatus() }));
        } catch {
            /* ignore */
        }
    })().finally(function () {
        authBootstrapInFlight = null;
    });
}

function onVisibilityFlush() {
    if (document.visibilityState === 'hidden') {
        flushPush();
    }
}

function onLicenseChanged(ev) {
    const detail = (ev && ev.detail) || {};
    if (!detail.allowed) return;
    const result = detail.result || null;
    bootstrapSchoolSiteFromLicense(result)
        .then(function (r) {
            if (r && r.ok) {
                toast('Stammdaten von der Schul-SharePoint geladen.', {
                    kind: 'ok',
                    title: 'Schul-Site'
                });
                setLive({
                    phase: 'idle',
                    message: 'Bootstrap von Schul-Site OK'
                });
            } else if (r && r.reason === 'it-library-not-ready' && r.url) {
                setLive({
                    phase: 'idle',
                    message:
                        'Site-Zeiger gesetzt. IT-Bibliothek (MS365-IT-Stammdaten) noch einrichten.'
                });
            }
        })
        .catch(function () {
            /* still */
        });
}

/**
 * Listener + einmaliger Session-Pull starten (idempotent).
 */
export function start() {
    if (started) return getStatus();
    started = true;

    // Immer: Lizenz → Site-Zeiger + Bootstrap-Pull bei leerem Browser
    window.addEventListener('ms365-license-changed', onLicenseChanged);

    if (!isSpoNetworkSyncAllowed()) {
        setLive({
            phase: 'local-first',
            error: '',
            message: localFirstStatusMessage()
        });
        return getStatus();
    }

    window.addEventListener('ms365-tenant-settings-changed', onTenantSettingsChanged);
    window.addEventListener('ms365-local-data-changed', onLocalDataChanged);
    window.addEventListener('ms365-auth-widget-ready', onAuthReady);
    window.addEventListener('ms365-auth-state-changed', onAuthReady);
    window.addEventListener('ms365-dashboard-persona-ready', onAuthReady);
    document.addEventListener('visibilitychange', onVisibilityFlush);
    window.addEventListener('pagehide', function () {
        flushPush();
    });

    // Falls Auth schon da ist
    if (isLoggedIn()) {
        onAuthReady();
    } else {
        // kurze Nachversuche nach MSAL-Init
        let tries = 0;
        const t = setInterval(function () {
            tries += 1;
            if (isLoggedIn() || tries > 20) {
                clearInterval(t);
                if (isLoggedIn()) onAuthReady();
            }
        }, 500);
    }

    return getStatus();
}

export default {
    start: start,
    getStatus: getStatus,
    runSessionPull: runSessionPull,
    runPush: runPush,
    schedulePush: schedulePush,
    flushPush: flushPush
};

// Auto-Start, wenn als Modul geladen
start();

window.ms365StammdatenSpoAutoSync = {
    start: start,
    getStatus: getStatus,
    runSessionPull: runSessionPull,
    runPush: runPush,
    schedulePush: schedulePush,
    flushPush: flushPush,
    bootstrapSchoolSiteFromLicense: bootstrapSchoolSiteFromLicense
};

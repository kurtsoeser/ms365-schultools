/**
 * SharePoint-Backup lokal anwenden (nach Nutzerentscheidung).
 */
import { saveLocalSyncMeta } from './stammdaten-sharepoint-sync-api.js';
import { applySelectiveLocalStoragePatch } from './stammdaten-sharepoint-selective-import.js';
import { schooltoolV2HasMeaningfulContent } from './stammdaten-sharepoint-sync-logic.js';

function saveSyncMetaClean(syncMeta) {
    if (!syncMeta) return;
    saveLocalSyncMeta(
        Object.assign({}, syncMeta, {
            dirty: false,
            pendingError: null
        })
    );
}

function readLocalSchooltoolRaw() {
    try {
        return localStorage.getItem('ms365-schooltool-data-v2');
    } catch {
        return null;
    }
}

function localSchooltoolLooksRestored() {
    const raw = readLocalSchooltoolRaw();
    if (!raw) return false;
    try {
        return schooltoolV2HasMeaningfulContent(JSON.parse(raw));
    } catch {
        return false;
    }
}

function scheduleReload() {
    window.setTimeout(function () {
        window.location.reload();
    }, 80);
}

/**
 * @param {object} payload Backup-JSON
 * @param {object} syncMeta Sync-Metadaten für localStorage
 * @param {{ reload?: boolean }} [opts]
 */
export async function applySharePointBackupLocally(payload, syncMeta, opts) {
    const options = opts || {};
    const bb = window.ms365BrowserBackup;
    if (!bb || typeof bb.importPayload !== 'function') {
        throw new Error('Backup-Modul fehlt.');
    }
    try {
        await bb.importPayload(payload);
    } catch (e) {
        // Verifikation kann an Sitzungs-/Neben-Keys scheitern, obwohl Stammdaten schon liegen.
        if (localSchooltoolLooksRestored()) {
            saveSyncMetaClean(syncMeta);
            try {
                window.dispatchEvent(
                    new CustomEvent('ms365-tenant-settings-changed', {
                        detail: { source: 'spo-backup-import' }
                    })
                );
            } catch {
                /* ignore */
            }
            if (options.reload !== false) scheduleReload();
            const soft = new Error(
                (e && e.message ? String(e.message) : 'Verifikation unvollständig') +
                    ' – Stammdaten waren aber geschrieben; Seite wird neu geladen.'
            );
            soft.code = 'spo-restore-soft-ok';
            soft.cause = e;
            soft.details = e && e.details;
            // Kein throw: Aufrufer soll Erfolgstoast zeigen können
            console.warn(soft.message, e);
            return { softOk: true, warning: soft.message };
        }
        throw e;
    }
    saveSyncMetaClean(syncMeta);
    try {
        window.dispatchEvent(
            new CustomEvent('ms365-tenant-settings-changed', {
                detail: { source: 'spo-backup-import' }
            })
        );
    } catch {
        /* ignore */
    }
    if (options.reload !== false) {
        scheduleReload();
    }
    return { ok: true };
}

/**
 * Nur ausgewählte Bereiche aus dem SharePoint-Backup übernehmen.
 * @param {object} payload Backup-JSON
 * @param {string[]} selectedIds Bereichs-IDs aus buildSelectiveImportPlan
 * @param {object|null} syncMeta
 * @param {{ reload?: boolean, localPayload?: object }} [opts]
 */
export function applySharePointSelectiveImportLocally(payload, selectedIds, syncMeta, opts) {
    const options = opts || {};
    const applied = applySelectiveLocalStoragePatch(payload, selectedIds, {
        localPayload: options.localPayload
    });
    saveSyncMetaClean(syncMeta);
    if (options.reload === true) {
        scheduleReload();
    }
    return applied;
}

/** Diagnose im Browser: ms365DiagnoseLocalStammdaten() */
export function diagnoseLocalStammdaten() {
    let raw = null;
    try {
        raw = localStorage.getItem('ms365-schooltool-data-v2');
    } catch {
        raw = null;
    }
    if (!raw) {
        return { ok: false, present: false, message: 'Kein ms365-schooltool-data-v2 im localStorage.' };
    }
    try {
        const data = JSON.parse(raw);
        const meaningful = schooltoolV2HasMeaningfulContent(data);
        const core = data.core || {};
        const year = data.years && data.years.current;
        const bucket =
            year && data.years.byLabel && data.years.byLabel[year] ? data.years.byLabel[year] : null;
        return {
            ok: meaningful,
            present: true,
            schoolName: core.schoolName || '',
            domain: core.domain || '',
            teachers: Array.isArray(core.teachers) ? core.teachers.length : 0,
            subjects: Array.isArray(core.subjects) ? core.subjects.length : 0,
            students: bucket && Array.isArray(bucket.students) ? bucket.students.length : 0,
            classes: bucket && Array.isArray(bucket.classes) ? bucket.classes.length : 0,
            schoolYear: year || '',
            bytes: raw.length,
            message: meaningful
                ? 'Stammdaten liegen lokal – Seite neu laden bzw. Reiter öffnen.'
                : 'Key vorhanden, aber ohne erkennbare Schuldaten (leere Shell).'
        };
    } catch (e) {
        return { ok: false, present: true, message: 'JSON kaputt: ' + (e && e.message) };
    }
}

if (typeof window !== 'undefined') {
    window.ms365DiagnoseLocalStammdaten = diagnoseLocalStammdaten;
}

export default {
    applySharePointBackupLocally,
    applySharePointSelectiveImportLocally,
    diagnoseLocalStammdaten
};

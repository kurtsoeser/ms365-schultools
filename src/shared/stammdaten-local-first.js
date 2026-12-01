/**
 * Stammdaten Lokal-First (Umbau): kanonisch lokal im Browser.
 *
 * Phase 4: manuelle IT-Sicherungsbibliothek (Einrichten + Sichern + Laden)
 * ist erlaubt. Auto-Sync/Abgleich bleibt aus.
 *
 * Phase 5: manueller Intranet-Listen-Export (Lehrerinnen, Klassen, …)
 * ist wieder erlaubt – damit Schultools Live-Listen aus SharePoint lesen können.
 *
 * Siehe docs/stammdaten-local-first.md
 */
export const STAMMDATEN_LOCAL_FIRST = false;

/** Manuelles Einrichten/Sichern/Laden in die IT-Bibliothek (ohne Auto-Sync). */
export const STAMMDATEN_IT_MANUAL_BACKUP = true;

/** Manueller Export der Intranet-Stammdaten-Listen nach SharePoint (ohne Auto-Sync). */
export const STAMMDATEN_INTRANET_MANUAL_EXPORT = true;

export const LOCAL_FIRST_BANNER = (() => {
    const parts = ['Lokal speichern.'];
    if (STAMMDATEN_IT_MANUAL_BACKUP) {
        parts.push('IT-Sicherungsbibliothek: Browserdaten sichern und laden (mit Versionierung).');
    }
    if (STAMMDATEN_INTRANET_MANUAL_EXPORT) {
        parts.push('Intranet-Listen: manuell abgleichen (z. B. „Intranet: Lehrerinnen“).');
    } else {
        parts.push('Intranet-Listen-Export pausiert.');
    }
    parts.push('Lokale Änderungen werden nach Anmeldung automatisch synchronisiert.');
    return parts.join(' ');
})();

export function isStammdatenLocalFirst() {
    return STAMMDATEN_LOCAL_FIRST === true;
}

/** Manuelles Upload/Load/Setup der IT-Sicherungsbibliothek. */
export function isSpoManualBackupAllowed() {
    if (STAMMDATEN_IT_MANUAL_BACKUP === true) return true;
    return !isStammdatenLocalFirst();
}

/** Auto-Push/Pull und Konflikt-/Abgleich-Logik. */
export function isSpoNetworkSyncAllowed() {
    return !isStammdatenLocalFirst();
}

/** Intranet-Stammdaten-Listen nach SharePoint schreiben (manuell). */
export function isIntranetExportAllowed() {
    if (STAMMDATEN_INTRANET_MANUAL_EXPORT === true) return true;
    return !isStammdatenLocalFirst();
}

export function localFirstStatusMessage() {
    return LOCAL_FIRST_BANNER;
}

export function localFirstShortLabel() {
    if (STAMMDATEN_IT_MANUAL_BACKUP && STAMMDATEN_INTRANET_MANUAL_EXPORT) {
        return 'Lokal speichern · IT + Intranet';
    }
    if (STAMMDATEN_IT_MANUAL_BACKUP) return 'Lokal speichern · IT-Synchronisierung';
    if (STAMMDATEN_INTRANET_MANUAL_EXPORT) return 'Lokal speichern · Intranet manuell';
    return 'Lokal speichern';
}

/**
 * UI für manuelle SPO-Aktionen nur sperren, wenn Phase-4-Manual aus ist.
 * @param {ParentNode|Document|null|undefined} [root]
 */
export function applyLocalFirstSpoUi(root) {
    if (isSpoManualBackupAllowed()) return;
    const doc = root && root.querySelectorAll ? root : typeof document !== 'undefined' ? document : null;
    if (!doc) return;
    const nodes = doc.querySelectorAll(
        '[data-ms365-spo-sync="upload"], [data-ms365-spo-sync="load"], [data-ms365-spo-sync="setup"]'
    );
    nodes.forEach(function (el) {
        if (!el || el.dataset.localFirstDisabled === '1') return;
        el.dataset.localFirstDisabled = '1';
        el.setAttribute('aria-disabled', 'true');
        el.title = LOCAL_FIRST_BANNER;
        if (el.tagName === 'BUTTON' || el.tagName === 'INPUT') {
            el.disabled = true;
        } else if (el.tagName === 'A') {
            el.addEventListener(
                'click',
                function (ev) {
                    ev.preventDefault();
                    ev.stopPropagation();
                    if (typeof window.ms365ShowToast === 'function') {
                        window.ms365ShowToast(LOCAL_FIRST_BANNER, { kind: 'info', title: 'Lokal-First' });
                    } else if (typeof window.ms365ToastOrAlert === 'function') {
                        window.ms365ToastOrAlert(LOCAL_FIRST_BANNER);
                    }
                },
                true
            );
            el.style.pointerEvents = 'none';
            el.style.opacity = '0.55';
        }
    });
}

/**
 * Abgleich-/Auto-Sync-UI während Lokal-First ausblenden.
 * @param {ParentNode|Document|null|undefined} [root]
 */
export function applyLocalFirstCompareUi(root) {
    if (!isStammdatenLocalFirst()) return;
    const doc = root && root.querySelectorAll ? root : typeof document !== 'undefined' ? document : null;
    if (!doc) return;
    doc.querySelectorAll('[data-local-first-hide="spo-compare"]').forEach(function (el) {
        el.hidden = true;
        el.setAttribute('aria-hidden', 'true');
    });
    // Fallback: Abgleich-Blöcke ohne data-Attribut
    doc.querySelectorAll('.ms365-backup-panel__block').forEach(function (block) {
        const label = block.querySelector('.ms365-backup-panel__label');
        const t = label ? String(label.textContent || '') : '';
        if (/Abgleich/i.test(t)) {
            block.hidden = true;
            block.setAttribute('aria-hidden', 'true');
        }
    });
}

/**
 * Intranet-Sync-Buttons deaktivieren, solange manueller Export gesperrt ist.
 * @param {ParentNode|Document|null|undefined} [root]
 */
export function applyLocalFirstIntranetUi(root) {
    if (isIntranetExportAllowed()) return;
    const doc = root && root.querySelectorAll ? root : typeof document !== 'undefined' ? document : null;
    if (!doc) return;
    doc.querySelectorAll('[data-tenant-intranet-sync], [data-tenant-intranet-create]').forEach(function (btn) {
        if (!btn || btn.dataset.localFirstDisabled === '1') return;
        btn.dataset.localFirstDisabled = '1';
        btn.disabled = true;
        btn.title = LOCAL_FIRST_BANNER;
        btn.setAttribute('aria-disabled', 'true');
    });
}

if (typeof window !== 'undefined') {
    window.ms365StammdatenLocalFirst = {
        STAMMDATEN_LOCAL_FIRST,
        STAMMDATEN_IT_MANUAL_BACKUP,
        STAMMDATEN_INTRANET_MANUAL_EXPORT,
        LOCAL_FIRST_BANNER,
        isStammdatenLocalFirst,
        isSpoManualBackupAllowed,
        isSpoNetworkSyncAllowed,
        isIntranetExportAllowed,
        localFirstStatusMessage,
        localFirstShortLabel,
        applyLocalFirstSpoUi,
        applyLocalFirstCompareUi,
        applyLocalFirstIntranetUi
    };
}

export default {
    STAMMDATEN_LOCAL_FIRST,
    STAMMDATEN_IT_MANUAL_BACKUP,
    STAMMDATEN_INTRANET_MANUAL_EXPORT,
    LOCAL_FIRST_BANNER,
    isStammdatenLocalFirst,
    isSpoManualBackupAllowed,
    isSpoNetworkSyncAllowed,
    isIntranetExportAllowed,
    localFirstStatusMessage,
    localFirstShortLabel,
    applyLocalFirstSpoUi,
    applyLocalFirstCompareUi,
    applyLocalFirstIntranetUi
};

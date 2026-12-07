/**
 * Gruppentyp einer Klassengruppen-Verknüpfung (M365 Unified vs. E-Mail-Sicherheitsgruppe).
 * Phase 1: MESG nur verknüpfen + Mitglieder einlesen, kein Write-back.
 */

/** @typedef {'unified'|'mailSecurity'|'security'|'distribution'|''} ClassGroupKind */

/**
 * @param {unknown} raw
 * @returns {ClassGroupKind}
 */
export function normalizeClassGroupKind(raw) {
    const k = String(raw || '')
        .trim()
        .toLowerCase()
        .replace(/[_-\s]+/g, '');
    if (!k) return '';
    if (k === 'unified' || k === 'm365' || k === 'microsoft365' || k === 'o365') return 'unified';
    if (k === 'mailsecurity' || k === 'mesg' || k === 'mailenabledsecurity') return 'mailSecurity';
    if (k === 'security' || k === 'sg' || k === 'securitygroup') return 'security';
    if (k === 'distribution' || k === 'dl' || k === 'verteiler' || k === 'mailenabled') return 'distribution';
    return '';
}

/**
 * @param {object|null|undefined} g Graph-Gruppe oder Match-Eintrag
 * @returns {ClassGroupKind}
 */
export function inferClassGroupKind(g) {
    if (!g || typeof g !== 'object') return '';
    const stored = normalizeClassGroupKind(g.groupKind);
    if (stored) return stored;
    const gt = g.groupTypes;
    if (Array.isArray(gt) && gt.indexOf('Unified') !== -1) return 'unified';
    if (g.securityEnabled && g.mailEnabled) return 'mailSecurity';
    if (g.securityEnabled && !g.mailEnabled) return 'security';
    if (g.mailEnabled) return 'distribution';
    return '';
}

/**
 * Write-back Stammdaten → Entra nur für Unified-M365-Gruppen.
 * @param {ClassGroupKind|string} kind
 */
export function classGroupKindAllowsWriteBack(kind) {
    return normalizeClassGroupKind(kind) === 'unified' || normalizeClassGroupKind(kind) === '';
}

/**
 * @param {ClassGroupKind|string} kind
 */
export function classGroupKindIsImportOnly(kind) {
    const k = normalizeClassGroupKind(kind);
    return k === 'mailSecurity' || k === 'security' || k === 'distribution';
}

/**
 * @param {ClassGroupKind|string} kind
 */
export function classGroupKindLabel(kind) {
    const k = normalizeClassGroupKind(kind);
    if (k === 'mailSecurity') return 'E-Mail-Sicherheitsgruppe';
    if (k === 'security') return 'Sicherheitsgruppe';
    if (k === 'distribution') return 'Verteilerliste';
    if (k === 'unified') return 'Microsoft 365-Gruppe';
    return 'Microsoft 365-Gruppe';
}

export default {
    normalizeClassGroupKind,
    inferClassGroupKind,
    classGroupKindAllowsWriteBack,
    classGroupKindIsImportOnly,
    classGroupKindLabel
};

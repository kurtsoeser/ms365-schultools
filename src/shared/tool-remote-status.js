/**
 * Gemeinsame Klassifizierung für Remote-/SharePoint-/Bookings-/Calendar-Fehler.
 * Die Meldung bleibt tool-spezifisch konfigurierbar; Erkennung und Statusmodell sind zentral.
 */

import {
    isAdminConsentRequiredError,
    resolvePlaybookConsentHref,
    teacherAdminConsentHint
} from './org-admin-consent.js';

export function readToolRemoteErrorText(error) {
    if (error == null) return '';
    if (typeof error === 'string') return error.trim();
    const nested =
        error.error && typeof error.error === 'object'
            ? error.error.message || error.error.code || ''
            : '';
    return String(
        error.message ||
            nested ||
            error.statusText ||
            error.code ||
            ''
    ).trim();
}

export function classifyToolRemoteError(error) {
    const raw = readToolRemoteErrorText(error);
    const status =
        Number(
            error && (
                error.status ||
                error.statusCode ||
                (error.response && error.response.status)
            )
        ) || 0;
    const text = raw.toLowerCase();

    if (isAdminConsentRequiredError(error) || isAdminConsentRequiredError({ message: raw })) {
        return { kind: 'admin_consent_required', status, text: raw };
    }
    if (
        status === 401 ||
        status === 403 ||
        /403|401|forbidden|access denied|accessdenied|zugriff verweigert|authorization_requestdenied|erroraccessdenied/i.test(raw)
    ) {
        return { kind: 'access_denied', status: status || (status === 403 ? 403 : 0), text: raw };
    }
    if (
        /login|anmeld|interaction required|aadsts|authentication|auth required|not signed in/i.test(text)
    ) {
        return { kind: 'auth_required', status, text: raw };
    }
    if (
        /license|lizenz|entitlement|not licensed|not entitled|feature.*not enabled/i.test(text)
    ) {
        return { kind: 'license_required', status, text: raw };
    }
    if (
        status === 404 ||
        /404|not found|nicht gefunden|unbekannte liste|list.*does not exist/i.test(text)
    ) {
        return { kind: 'not_found', status: status || 404, text: raw };
    }
    if (
        status === 429 ||
        /429|too many requests|rate limit|throttl/i.test(text)
    ) {
        return { kind: 'throttled', status: status || 429, text: raw };
    }
    if (
        status >= 500 ||
        /502|503|504|service unavailable|temporarily unavailable|server error/i.test(text)
    ) {
        return { kind: 'unavailable', status: status || 503, text: raw };
    }
    if (
        /network|offline|failed to fetch|fetch failed|networkerror|econnreset|etimedout|timeout|zeitüberschreitung/i.test(text)
    ) {
        return { kind: 'offline', status, text: raw };
    }
    return { kind: 'unknown', status, text: raw };
}

export function isToolAccessDeniedError(error) {
    return classifyToolRemoteError(error).kind === 'access_denied';
}

export function toolRemoteSoftError(error, options) {
    const opts = options && typeof options === 'object' ? options : {};
    const classified = classifyToolRemoteError(error);
    if (classified.kind === 'access_denied') {
        return opts.accessDeniedMessage ||
            'Kein Zugriff auf die Datenquelle – vorhandener lokaler Stand bleibt erhalten.';
    }
    if (classified.kind === 'admin_consent_required') {
        if (opts.adminConsentMessage) return opts.adminConsentMessage;
        const hint = teacherAdminConsentHint(
            typeof location !== 'undefined' ? location.pathname : ''
        );
        return (
            hint.message +
            ' Link für die Schul-IT: ' +
            resolvePlaybookConsentHref(
                typeof location !== 'undefined' ? location.pathname : ''
            )
        );
    }
    if (classified.kind === 'auth_required') {
        return opts.authMessage ||
            'Bitte oben anmelden und die Datenquelle danach erneut laden.';
    }
    if (classified.kind === 'license_required') {
        return opts.licenseMessage ||
            'Lizenz oder Berechtigung fehlt – Systemadministrator prüfen.';
    }
    if (classified.kind === 'not_found') {
        return opts.notFoundMessage ||
            'Die konfigurierte Liste oder Datenquelle wurde nicht gefunden – Setup prüfen.';
    }
    if (classified.kind === 'throttled') {
        return opts.throttledMessage ||
            'Die Datenquelle ist gerade ausgelastet – später erneut laden.';
    }
    if (classified.kind === 'unavailable') {
        return opts.unavailableMessage ||
            'Die Datenquelle ist vorübergehend nicht erreichbar – vorhandener lokaler Stand bleibt erhalten.';
    }
    if (classified.kind === 'offline') {
        return opts.offlineMessage ||
            'Keine Verbindung zur Datenquelle – vorhandener lokaler Stand bleibt erhalten.';
    }
    return opts.unknownMessage ||
        classified.text ||
        'Datenquelle konnte nicht geladen werden – vorhandener lokaler Stand bleibt erhalten.';
}

export function buildToolRemoteStatusModel(input) {
    const o = input && typeof input === 'object' ? input : {};
    if (o.loading) {
        return {
            label: 'Verbindung wird geprüft',
            tone: 'warn',
            detail: 'Die Datenquelle wird gerade geladen.',
            preserveLocalData: !!(o.localDemoOnly || o.itemCount || o.preserveLocalData)
        };
    }
    if (o.localDemoOnly) {
        return {
            label: 'Demo lokal',
            tone: 'warn',
            detail: 'Die angezeigten Daten werden nicht als Live-Daten gespeichert.',
            preserveLocalData: true
        };
    }
    if (o.error) {
        return {
            label: 'Fehler',
            tone: 'bad',
            detail: String(o.error),
            preserveLocalData: !!(o.itemCount || o.preserveLocalData)
        };
    }
    if (o.softError) {
        return {
            label: 'Eingeschränkt',
            tone: 'warn',
            detail: String(o.softError),
            preserveLocalData: !!(o.itemCount || o.preserveLocalData)
        };
    }
    if (
        o.connected ||
        o.source === 'live' ||
        o.source === 'sharepoint'
    ) {
        return {
            label: 'Verbunden',
            tone: 'ok',
            detail: 'Die Datenquelle wurde aktuell geladen.',
            preserveLocalData: true
        };
    }
    if (o.source === 'cache' || o.source === 'local') {
        return {
            label: 'Lokaler Stand',
            tone: 'warn',
            detail: 'Vorhandene lokale Daten bleiben bis zur erneuten Verbindung sichtbar.',
            preserveLocalData: true
        };
    }
    if (o.siteUrl) {
        return {
            label: 'URL gesetzt – noch nicht geladen',
            tone: 'warn',
            detail: 'Die Datenquelle muss erneut geprüft werden.',
            preserveLocalData: !!(o.itemCount || o.preserveLocalData)
        };
    }
    return {
        label: 'Nicht verbunden',
        tone: 'warn',
        detail: 'Keine Datenquelle für den Live-Betrieb hinterlegt.',
        preserveLocalData: !!(o.itemCount || o.preserveLocalData)
    };
}

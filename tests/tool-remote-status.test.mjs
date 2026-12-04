import { describe, expect, it } from 'vitest';
import {
    buildToolRemoteStatusModel,
    classifyToolRemoteError,
    isToolAccessDeniedError,
    toolRemoteSoftError
} from '../src/shared/tool-remote-status.js';

describe('tool-remote-status', () => {
    it('erkennt 403 und AccessDenied über unterschiedliche Fehlermodelle', () => {
        expect(classifyToolRemoteError({ status: 403 }).kind).toBe('access_denied');
        expect(classifyToolRemoteError({ message: 'Forbidden' }).kind).toBe('access_denied');
        expect(classifyToolRemoteError({ code: 'Authorization_RequestDenied' }).kind).toBe('access_denied');
        expect(isToolAccessDeniedError({ message: 'Zugriff verweigert' })).toBe(true);
    });

    it('unterscheidet Anmeldung, Lizenz, Offline und nicht gefundene Datenquelle', () => {
        expect(classifyToolRemoteError({ message: 'AADSTS7000215 Anmeldung' }).kind).toBe('auth_required');
        expect(classifyToolRemoteError({ message: 'Lizenz fehlt für dieses Modul' }).kind).toBe('license_required');
        expect(classifyToolRemoteError({ message: 'Failed to fetch' }).kind).toBe('offline');
        expect(classifyToolRemoteError({ status: 404 }).kind).toBe('not_found');
    });

    it('erkennt fehlende Organisations-Zustimmung und verweist auf die Blaupause', () => {
        expect(classifyToolRemoteError({ errorCode: 'consent_required' }).kind).toBe(
            'admin_consent_required'
        );
        expect(classifyToolRemoteError({ message: 'AADSTS65001 The user or administrator has not consented' }).kind).toBe(
            'admin_consent_required'
        );
        expect(toolRemoteSoftError({ message: 'AADSTS65001 consent' })).toMatch(/Blaupause|freigeben|Administratorgenehmigung/i);
    });

    it('liefert tool-spezifisch konfigurierbare ruhige 403-Meldungen', () => {
        expect(toolRemoteSoftError(
            { status: 403 },
            { accessDeniedMessage: 'Für Freistellungen fehlt der Listenzugriff.' }
        )).toBe('Für Freistellungen fehlt der Listenzugriff.');
        expect(toolRemoteSoftError(
            { message: 'Failed to fetch' },
            { offlineMessage: 'SharePoint ist gerade nicht erreichbar.' }
        )).toBe('SharePoint ist gerade nicht erreichbar.');
    });

    it('liefert eindeutig unterscheidbare Live-, Demo-, Fehler- und lokale Statusmodelle', () => {
        expect(buildToolRemoteStatusModel({ loading: true }).label).toBe('Verbindung wird geprüft');
        expect(buildToolRemoteStatusModel({ localDemoOnly: true }).label).toBe('Demo lokal');
        expect(buildToolRemoteStatusModel({ connected: true, source: 'sharepoint' }).tone).toBe('ok');
        expect(buildToolRemoteStatusModel({ source: 'cache', itemCount: 4 }).label).toBe('Lokaler Stand');
        expect(buildToolRemoteStatusModel({ error: 'Zugriff verweigert', itemCount: 4 }).tone).toBe('bad');
        expect(buildToolRemoteStatusModel({ softError: 'Demo bleibt erhalten', itemCount: 4 }).preserveLocalData).toBe(true);
        expect(buildToolRemoteStatusModel({ itemCount: 0 }).label).toBe('Nicht verbunden');
    });
});

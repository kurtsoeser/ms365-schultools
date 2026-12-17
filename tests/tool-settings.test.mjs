import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildIdentity, toolPermissionsForIdentity } from '../src/shared/identity-resolver.js';
import {
    canOpenToolSettings,
    defaultDraftForTool,
    draftFromSettings,
    previewToolSettings,
    renderToolSettingsHtml,
    settingsFromDraft,
    warningsForDraft
} from '../src/shared/tool-settings.js';
import {
    TOOL_SETTINGS_STORAGE_KEY,
    loadToolPermissionSettings,
    mergeToolSettings,
    normalizeToolSettings,
    resetToolPermissionSettings,
    saveToolPermissionSettings
} from '../src/shared/tool-settings-store.js';

function fakeStorage() {
    const map = new Map();
    return {
        getItem: (k) => (map.has(k) ? map.get(k) : null),
        setItem: (k, v) => map.set(k, String(v)),
        removeItem: (k) => map.delete(k)
    };
}
const itIdentity = () => buildIdentity({ loggedIn: true, globalAdmin: true });

describe('IT-Einstellungs-UI pro Tool', () => {
    it('sichere Defaults aus der Berechtigungsmatrix', () => {
        const draft = defaultDraftForTool('freistellungen');
        expect(draft.entscheiden).toEqual(expect.arrayContaining(['direktion', 'kv']));
        expect(draft.entscheiden).not.toContain('verwaltung');
        expect(draft.entscheiden).not.toContain('schueler');
        expect(draft.sehen).not.toContain('verwaltung');
        expect(warningsForDraft('freistellungen', draft)).toEqual([]);
        expect(warningsForDraft('krankmeldungen', defaultDraftForTool('krankmeldungen'))).toEqual([]);
    });

    it('Vorschau zeigt jede Rolle im Trockenlauf', () => {
        const rows = previewToolSettings('freistellungen', defaultDraftForTool('freistellungen'));
        const byRole = Object.fromEntries(rows.map((r) => [r.role, r]));
        expect(byRole.schueler.allowed).not.toContain('entscheiden');
        expect(byRole.schueler.text).toContain('nur eigene Einträge');
        expect(byRole.lehrer.allowed).not.toContain('entscheiden');
        expect(byRole.kv.allowed).toContain('entscheiden');
        expect(byRole.kv.text).toContain('nur eigene Klasse');
        expect(byRole.direktion.allowed).toContain('entscheiden');
        expect(byRole.verwaltung.allowed).toEqual([]);
        expect(byRole.verwaltung.text).toContain('Sieht dieses Werkzeug nicht');
        const krank = previewToolSettings('krankmeldungen', defaultDraftForTool('krankmeldungen'));
        expect(krank.find((r) => r.role === 'direktion').text).toContain('nur die Anzahl');
    });

    it('warnt bei gefährlichen Rechten', () => {
        const draft = defaultDraftForTool('freistellungen');
        draft.entscheiden = [...draft.entscheiden, 'verwaltung', 'schueler', 'lehrer'];
        const warnings = warningsForDraft('freistellungen', draft).join(' ');
        expect(warnings).toContain('Verwaltung darf Freistellungen genehmigen');
        expect(warnings).toContain('Schüler:innen dürfen entscheiden');
        expect(warnings).toContain('Lehrkräfte ohne KV');
        const krank = defaultDraftForTool('krankmeldungen');
        krank.bearbeiten = [...krank.bearbeiten, 'direktion'];
        expect(warningsForDraft('krankmeldungen', krank).join(' ')).toContain('nur die Anzahl');
        const leer = { sehen: [], erstellen: [], entscheiden: [], bearbeiten: [], admin: [] };
        expect(warningsForDraft('freistellungen', leer).join(' ')).toContain('Niemand darf entscheiden');
    });

    it('speichern und zurücksetzen über die Einstellungsquelle', () => {
        const storage = fakeStorage();
        const draft = defaultDraftForTool('freistellungen');
        draft.entscheiden = ['direktion'];
        saveToolPermissionSettings('freistellungen', settingsFromDraft('freistellungen', draft).freistellungen, storage);
        const loaded = loadToolPermissionSettings(storage);
        expect(loaded.freistellungen.entscheiden.roles).toEqual(['direktion']);
        expect(draftFromSettings(loaded, 'freistellungen').entscheiden).toEqual(['direktion']);
        resetToolPermissionSettings('freistellungen', storage);
        expect(loadToolPermissionSettings(storage)).toEqual({});
        expect(JSON.parse(storage.getItem(TOOL_SETTINGS_STORAGE_KEY))).toEqual({});
    });

    it('Resolver respektiert die Einstellung, Planer-Gruppen bleiben', () => {
        const kv = buildIdentity({
            loggedIn: true,
            stammdaten: { teacher: true, kvClasses: ['5AHK'] }
        });
        const settings = mergeToolSettings(
            { freistellungen: { entscheiden: { roles: ['direktion', 'kv'], groups: ['gruppe-kv'] } } },
            settingsFromDraft('freistellungen', {
                ...defaultDraftForTool('freistellungen'),
                entscheiden: ['direktion']
            })
        );
        expect(settings.freistellungen.entscheiden.groups).toContain('gruppe-kv');
        const perms = toolPermissionsForIdentity(kv, settings);
        expect(perms.freistellungen.entscheiden).toBe(false);
        const byGroup = toolPermissionsForIdentity(
            { roles: [], groups: ['gruppe-kv'], user: {} },
            settings
        );
        expect(byGroup.freistellungen.entscheiden).toBe(true);
    });

    it('nur IT/Tool-Admin darf öffnen, andere Kein Zugriff', () => {
        expect(canOpenToolSettings(itIdentity())).toBe(true);
        const schueler = buildIdentity({
            loggedIn: true,
            stammdaten: { student: true, studentClass: '5AHK' }
        });
        const direktion = buildIdentity({ loggedIn: true, personRoles: { direktion: true } });
        const unbekannt = buildIdentity({ loggedIn: true });
        for (const id of [schueler, direktion, unbekannt, null]) {
            expect(canOpenToolSettings(id)).toBe(false);
            const html = renderToolSettingsHtml({ identity: id, tool: 'freistellungen' });
            expect(html).toContain('Kein Zugriff');
            expect(html).not.toContain('data-ts-save');
        }
    });

    it('UI zeigt Problem/Werkzeug/Ergebnis, Vorschau und Warn-Bestätigung', () => {
        const draft = defaultDraftForTool('freistellungen');
        draft.entscheiden = [...draft.entscheiden, 'verwaltung'];
        const html = renderToolSettingsHtml({ identity: itIdentity(), tool: 'freistellungen', draft });
        expect(html).toContain('Problem:');
        expect(html).toContain('Werkzeug:');
        expect(html).toContain('Ergebnis:');
        expect(html).toContain('Vorschau: So wirkt es nach dem Speichern');
        expect(html).toContain('data-ts-ack');
        expect(html).toContain('Auf sichere Defaults zurücksetzen');
        const css = readFileSync(new URL('../src/shared/tool-settings.css', import.meta.url), 'utf8');
        expect(css).toContain('min-height: 48px');
        expect(css).toContain('max-width: 100%');
        expect(css).toContain('@media (max-width: 380px)');
    });

    it('unbekannte Rollen/Aktionen werden verworfen (fail-closed)', () => {
        const normalized = normalizeToolSettings({
            freistellungen: {
                entscheiden: { roles: ['direktion', 'hacker'] },
                loeschen: { roles: ['schueler'] }
            }
        });
        expect(normalized.freistellungen.entscheiden.roles).toEqual(['direktion']);
        expect(normalized.freistellungen.loeschen).toBeUndefined();
    });
});

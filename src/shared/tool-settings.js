/**
 * Generische IT-Einstellungs-UI pro Tool.
 *
 * Problem -> Werkzeug -> Ergebnis, Klartext für IT-Verantwortliche mit
 * wenig MS365-Wissen. Keine Änderung ohne Vorschau: Die Rollen-Vorschau
 * (Trockenlauf) zeigt vor dem Speichern, was Schülerin, Lehrkraft, KV,
 * Direktion, Verwaltung und IT danach sehen/dürfen. Gefährliche Rechte
 * warnen und brauchen eine ausdrückliche Bestätigung.
 *
 * Nur IT/Tool-Admin darf öffnen (fail-closed). Gespeichert wird über
 * tool-settings-store.js; der zentrale Resolver führt das mit den
 * bestehenden Planer-Konfigurationen zusammen. UI-Rechte ersetzen keine
 * SharePoint-/Graph-Rechte im Tenant.
 */
import {
    DEFAULT_TOOL_PERMISSIONS,
    IDENTITY_ROLES,
    identityCan,
    identityDiagnosis,
    identityHasRole,
    toolPermissionsForIdentity
} from './identity-resolver.js';
import {
    TOOL_SETTING_ACTIONS,
    loadToolPermissionSettings,
    normalizeToolSettings,
    resetToolPermissionSettings,
    saveToolPermissionSettings
} from './tool-settings-store.js';

export const TOOL_LABELS = {
    freistellungen: 'Freistellungen',
    krankmeldungen: 'Krankmeldungen',
    matura: 'Matura-Anmeldung',
    elternbrief: 'Elternbrief',
    einsammler: 'Einsammler / Einwilligungen',
    elternsprechtag: 'Elternsprechtag',
    schulaktivitaeten: 'Schulaktivitäten',
    projekttage: 'Projekttage',
    schularbeiten: 'Schularbeiten-Planer',
    aufgaben: 'Aufgaben & Termine',
    kursteams: 'Kursteams',
    schulwahl: 'Schulwahl',
    it: 'IT-Werkzeuge'
};
export const ACTION_LABELS = {
    sehen: 'Sehen',
    erstellen: 'Erstellen / einreichen',
    entscheiden: 'Entscheiden / genehmigen',
    bearbeiten: 'Bearbeiten',
    admin: 'Einrichten (Admin)'
};
export const ACTION_HELP = {
    sehen: 'Einträge in diesem Werkzeug ansehen.',
    erstellen: 'Neue Einträge anlegen, z. B. einen Antrag stellen.',
    entscheiden: 'Anträge genehmigen oder ablehnen. Pädagogische Entscheidung!',
    bearbeiten: 'Vorhandene Einträge ändern oder als erledigt markieren.',
    admin: 'Werkzeug einrichten. Nur für IT/Tool-Admin gedacht.'
};
export const ROLE_LABELS = {
    direktion: 'Direktion',
    kv: 'Klassenvorstand (KV)',
    lehrer: 'Lehrkraft ohne KV',
    schueler: 'Schüler:in',
    verwaltung: 'Verwaltung / Sekretariat',
    it: 'IT / Tool-Admin'
};
const SCOPE_LABELS = {
    alle: 'alle Einträge der Schule',
    'eigene-klasse': 'nur eigene Klasse',
    eigene: 'nur eigene Einträge',
    anzahl: 'nur die Anzahl, keine Details',
    'eigene-klasse-ohne-lesestatus': 'eigene Klasse, ohne Lesestatus anderer',
    'eigene-stimme': 'nur eigene Stimme',
    ergebnis: 'nur Ergebnis',
    einrichtung: 'nur Einrichtung, keine Inhalte',
    keine: 'nichts'
};

function esc(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

/** Nur IT oder Tool-Admin (admin-Recht in einem Tool) darf öffnen. */
export function canOpenToolSettings(identity) {
    if (!identity || identity.unknown) return false;
    if (identityHasRole(identity, 'it')) return true;
    return Object.keys(DEFAULT_TOOL_PERMISSIONS).some((tool) =>
        identityCan(identity, tool, 'admin')
    );
}

/** Sichere Defaults als Entwurf: Aktion -> Rollen. */
export function defaultDraftForTool(tool) {
    const defaults = DEFAULT_TOOL_PERMISSIONS[tool] || {};
    const draft = {};
    for (const action of TOOL_SETTING_ACTIONS) {
        draft[action] = IDENTITY_ROLES.filter(
            (role) => defaults[role] && defaults[role][action]
        );
    }
    return draft;
}

/** Entwurf aus gespeicherter Einstellung, sonst sichere Defaults. */
export function draftFromSettings(settings, tool) {
    const normalized = normalizeToolSettings(settings);
    const saved = normalized[tool];
    if (!saved) return defaultDraftForTool(tool);
    const draft = defaultDraftForTool(tool);
    for (const action of TOOL_SETTING_ACTIONS) {
        if (saved[action]) draft[action] = saved[action].roles.slice();
    }
    return draft;
}

export function settingsFromDraft(tool, draft) {
    const actions = {};
    for (const action of TOOL_SETTING_ACTIONS) {
        actions[action] = { roles: ((draft && draft[action]) || []).slice() };
    }
    return normalizeToolSettings({ [tool]: actions });
}

/**
 * Trockenlauf: Was darf jede Rolle nach dieser Einstellung?
 * KV ist immer auch Lehrkraft (wie im Resolver).
 */
export function previewToolSettings(tool, draft) {
    const settings = settingsFromDraft(tool, draft);
    return ['schueler', 'lehrer', 'kv', 'direktion', 'verwaltung', 'it'].map((role) => {
        const roles = role === 'kv' ? ['kv', 'lehrer'] : [role];
        const perms = toolPermissionsForIdentity({ roles, groups: [], user: {} }, settings)[tool];
        const allowed = TOOL_SETTING_ACTIONS.filter((a) => perms[a]);
        return {
            role,
            label: ROLE_LABELS[role],
            allowed,
            scope: perms.scope,
            text: allowed.length
                ? allowed.map((a) => ACTION_LABELS[a]).join(', ') +
                  ' – ' +
                  (SCOPE_LABELS[perms.scope] || perms.scope)
                : 'Sieht dieses Werkzeug nicht.'
        };
    });
}

/** Gefährliche oder unsinnige Rechte in Klartext warnen. */
export function warningsForDraft(tool, draft) {
    const d = draft || {};
    const has = (action, role) => ((d[action] || []).includes(role));
    const warnings = [];
    if (has('entscheiden', 'schueler')) {
        warnings.push('Schüler:innen dürfen entscheiden/genehmigen. Das ist fast immer falsch.');
    }
    if (has('admin', 'schueler') || has('admin', 'lehrer') || has('admin', 'kv')) {
        warnings.push('Einrichten (Admin) ist an Lehrkräfte/Schüler:innen vergeben. Nur IT/Tool-Admin sollte einrichten.');
    }
    if (tool === 'freistellungen' && has('entscheiden', 'verwaltung')) {
        warnings.push('Verwaltung darf Freistellungen genehmigen. Genehmigen ist eine pädagogische Entscheidung (KV/Direktion).');
    }
    if (tool === 'freistellungen' && has('sehen', 'verwaltung')) {
        warnings.push('Verwaltung sieht Freistellungs-Details. Standard ist: keine Details für die Verwaltung.');
    }
    if (tool === 'freistellungen' && has('entscheiden', 'lehrer')) {
        warnings.push('Lehrkräfte ohne KV dürfen Freistellungen entscheiden. Standard: nur KV (eigene Klasse) und Direktion.');
    }
    if (tool === 'krankmeldungen' && (has('bearbeiten', 'direktion') || has('entscheiden', 'direktion'))) {
        warnings.push('Direktion darf Krankmeldungen bearbeiten. Standard: Direktion sieht nur die Anzahl, Details nur Verwaltung/IT.');
    }
    if (tool === 'matura' && has('entscheiden', 'verwaltung')) {
        warnings.push('Verwaltung darf Matura-Anmeldungen entscheiden. Prüfen/Entscheiden ist Aufgabe von KV/Direktion.');
    }
    if ((tool === 'freistellungen' || tool === 'matura') && has('entscheiden', 'it')) {
        warnings.push('IT darf pädagogisch entscheiden. IT richtet ein, entscheidet aber keine Anträge.');
    }
    if (!(d.sehen || []).length) {
        warnings.push('Niemand darf sehen. Das Werkzeug wäre für alle unsichtbar.');
    }
    if (
        (tool === 'freistellungen' || tool === 'matura') &&
        !(d.entscheiden || []).length
    ) {
        warnings.push('Niemand darf entscheiden. Anträge blieben für immer offen.');
    }
    return warnings;
}

export function renderToolSettingsHtml(opts) {
    const o = opts || {};
    if (!canOpenToolSettings(o.identity)) {
        const diag = identityDiagnosis(o.identity);
        const roleText = diag.roles.length
            ? diag.roles
                  .map(
                      (r) =>
                          '<li><strong>' + esc(r.label) + '</strong>' +
                          (r.sources.length ? ' – ' + esc(r.sources.join(', ')) : '') +
                          '</li>'
                  )
                  .join('')
            : '<li>Noch keine Rolle erkannt.</li>';
        return (
            '<section class="ts-card ts-card--denied" role="alert">' +
            '<h2>Kein Zugriff</h2>' +
            '<p>Tool-Einstellungen darf nur die IT oder ein Tool-Admin öffnen.</p>' +
            '<h3>Warum sehe ich das?</h3>' +
            '<p>' +
            (diag.loggedIn
                ? 'Angemeldet als ' + esc(diag.email || 'Microsoft-365-Konto') + '. Erkannte Rolle(n):'
                : 'Sie sind nicht mit einem Microsoft-365-Konto angemeldet.') +
            '</p><ul>' + roleText + '</ul>' +
            '<p>IT wird erkannt als Globaler Administrator, eingetragener ' +
            'IT-Kontakt der Schule, Betreiber oder Mitglied der IT-/Admin-Gruppe. ' +
            'Wenn Sie IT sind: kurz warten und erneut prüfen – die Prüfung ' +
            'braucht manchmal einen Moment nach der Anmeldung.</p>' +
            '<button type="button" class="ts-btn ts-btn--primary" data-ts-retry>' +
            'Rolle erneut prüfen</button></section>'
        );
    }
    const tool = TOOL_LABELS[o.tool] ? o.tool : 'freistellungen';
    const draft = o.draft || defaultDraftForTool(tool);
    const preview = previewToolSettings(tool, draft);
    const warnings = warningsForDraft(tool, draft);
    const toolOptions = Object.keys(TOOL_LABELS)
        .map(
            (t) =>
                '<option value="' + esc(t) + '"' + (t === tool ? ' selected' : '') + '>' +
                esc(TOOL_LABELS[t]) + '</option>'
        )
        .join('');
    const actionCards = TOOL_SETTING_ACTIONS.map((action) => {
        const boxes = IDENTITY_ROLES.map((role) => {
            const checked = (draft[action] || []).includes(role) ? ' checked' : '';
            return (
                '<label class="ts-check"><input type="checkbox" data-ts-action="' +
                esc(action) + '" data-ts-role="' + esc(role) + '"' + checked + '> ' +
                '<span>' + esc(ROLE_LABELS[role]) + '</span></label>'
            );
        }).join('');
        return (
            '<fieldset class="ts-card"><legend>' + esc(ACTION_LABELS[action]) + '</legend>' +
            '<p class="ts-help">' + esc(ACTION_HELP[action]) + '</p>' +
            '<div class="ts-checks">' + boxes + '</div></fieldset>'
        );
    }).join('');
    const previewRows = preview
        .map(
            (row) =>
                '<li class="ts-preview-row"><strong>' + esc(row.label) + '</strong>' +
                '<span>' + esc(row.text) + '</span></li>'
        )
        .join('');
    const warningHtml = warnings.length
        ? '<div class="ts-warnings" role="alert"><strong>Bitte prüfen:</strong><ul>' +
          warnings.map((w) => '<li>' + esc(w) + '</li>').join('') +
          '</ul><label class="ts-check"><input type="checkbox" data-ts-ack> ' +
          '<span>Ich habe die Warnungen gelesen und will das so speichern.</span></label></div>'
        : '<p class="ts-ok">Keine Warnungen. Diese Einstellung entspricht den sicheren Regeln.</p>';
    return (
        '<section class="ts-root">' +
        '<h2>Tool-Rechte einstellen</h2>' +
        '<p><strong>Problem:</strong> Wer darf in einem Werkzeug was sehen und tun? ' +
        '<strong>Werkzeug:</strong> Hier legen Sie es je Rolle fest. Gruppen aus den ' +
        'Planer-Einstellungen bleiben zusätzlich gültig. ' +
        '<strong>Ergebnis:</strong> Jede Person sieht nach der Anmeldung nur ihre ' +
        'eigenen Aufgaben – geprüft in der Vorschau, bevor Sie speichern.</p>' +
        '<p class="ts-help">Rolle heißt: Aufgabe in der Schule (z. B. Klassenvorstand). ' +
        'Die Rolle kommt automatisch aus Microsoft 365 Gruppen und Stammdaten. ' +
        'Hier ändern Sie keine Gruppen und keine Personen.</p>' +
        '<label class="ts-toolpick"><span>Werkzeug</span>' +
        '<select data-ts-tool>' + toolOptions + '</select></label>' +
        actionCards +
        '<section class="ts-card ts-preview"><h3>Vorschau: So wirkt es nach dem Speichern</h3>' +
        '<ul>' + previewRows + '</ul>' + warningHtml + '</section>' +
        '<div class="ts-actions">' +
        '<button type="button" class="ts-btn ts-btn--primary" data-ts-save>Speichern</button>' +
        '<button type="button" class="ts-btn" data-ts-reset>Auf sichere Defaults zurücksetzen</button>' +
        '</div>' +
        '<p class="ts-help" data-ts-status aria-live="polite">' +
        esc(o.status || 'Noch nichts gespeichert. Erst Vorschau prüfen, dann speichern.') +
        '</p></section>'
    );
}

/**
 * In eine Seite einhängen. Speichern erst nach Vorschau; bei Warnungen
 * erst nach ausdrücklicher Bestätigung. Kein Tenant-Schreibzugriff.
 */
export function mountToolSettings(root, opts) {
    const o = opts || {};
    if (!root) return null;
    let tool = TOOL_LABELS[o.tool] ? o.tool : 'freistellungen';
    let settings = loadToolPermissionSettings(o.storage);
    let draft = draftFromSettings(settings, tool);
    let status = '';

    function render() {
        root.innerHTML = renderToolSettingsHtml({
            identity: o.identity,
            tool,
            draft,
            status
        });
        wire();
    }
    function wire() {
        const retry = root.querySelector('[data-ts-retry]');
        if (retry) {
            retry.addEventListener('click', async () => {
                retry.disabled = true;
                retry.textContent = 'Prüfe …';
                if (typeof o.onRetry === 'function') {
                    const next = await o.onRetry().catch(() => null);
                    if (next) o.identity = next;
                }
                render();
            });
        }
        const select = root.querySelector('[data-ts-tool]');
        if (select) {
            select.addEventListener('change', () => {
                tool = select.value;
                draft = draftFromSettings(settings, tool);
                status = 'Werkzeug gewechselt. Vorschau prüfen, dann speichern.';
                render();
            });
        }
        root.querySelectorAll('input[data-ts-action]').forEach((box) => {
            box.addEventListener('change', () => {
                const action = box.getAttribute('data-ts-action');
                const role = box.getAttribute('data-ts-role');
                const roles = new Set(draft[action] || []);
                if (box.checked) roles.add(role);
                else roles.delete(role);
                draft = { ...draft, [action]: [...roles] };
                status = 'Vorschau aktualisiert. Noch nicht gespeichert.';
                render();
            });
        });
        const save = root.querySelector('[data-ts-save]');
        if (save) {
            save.addEventListener('click', () => {
                const warnings = warningsForDraft(tool, draft);
                const ack = root.querySelector('[data-ts-ack]');
                if (warnings.length && !(ack && ack.checked)) {
                    status = 'Bitte zuerst die Warnungen bestätigen.';
                    render();
                    return;
                }
                const actions = settingsFromDraft(tool, draft)[tool];
                settings = saveToolPermissionSettings(tool, actions, o.storage);
                status =
                    'Gespeichert. Änderung steht im Aktionsprotokoll. ' +
                    'SharePoint-Rechte im Tenant müssen dieselbe Grenze haben.';
                if (typeof o.onSave === 'function') o.onSave(tool, settings);
                render();
            });
        }
        const reset = root.querySelector('[data-ts-reset]');
        if (reset) {
            reset.addEventListener('click', () => {
                settings = resetToolPermissionSettings(tool, o.storage);
                draft = defaultDraftForTool(tool);
                status = 'Auf sichere Defaults zurückgesetzt.';
                if (typeof o.onSave === 'function') o.onSave(tool, settings);
                render();
            });
        }
    }
    render();
    return {
        getTool: () => tool,
        getDraft: () => draft
    };
}

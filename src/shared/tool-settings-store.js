/**
 * Speicher für generische Tool-Rechte (IT-Einstellungen pro Tool).
 *
 * Eine Quelle neben den bestehenden Planer-Konfigurationen:
 * Planer-Gruppen (Freistellung/Schularbeiten) bleiben bestehen und werden
 * im Resolver mit diesen Rollen-Einstellungen zusammengeführt
 * (mergeToolSettings: Rollen aus der IT-UI, Gruppen/Personen als Union).
 * Keine Tenant-Schreibzugriffe – localStorage wie die Planer-Configs.
 */
export const TOOL_SETTINGS_STORAGE_KEY = 'ms365-tool-permissions-v1';

export const TOOL_SETTING_ACTIONS = ['sehen', 'erstellen', 'entscheiden', 'bearbeiten', 'admin'];
export const TOOL_SETTING_ROLES = ['direktion', 'kv', 'lehrer', 'schueler', 'verwaltung', 'it'];

function norm(v) {
    return String(v || '').trim().toLowerCase();
}
function uniq(list) {
    return [...new Set((list || []).map((x) => String(x || '').trim()).filter(Boolean))];
}

/** Nur bekannte Aktionen/Rollen übernehmen, Rest fail-closed verwerfen. */
export function normalizeToolSettings(raw) {
    const src = raw && typeof raw === 'object' ? raw : {};
    const out = {};
    for (const [tool, actions] of Object.entries(src)) {
        if (!actions || typeof actions !== 'object') continue;
        const toolOut = {};
        for (const action of TOOL_SETTING_ACTIONS) {
            const rule = actions[action];
            if (!rule || typeof rule !== 'object') continue;
            toolOut[action] = {
                roles: uniq((rule.roles || []).map(norm)).filter((r) =>
                    TOOL_SETTING_ROLES.includes(r)
                ),
                groups: uniq(rule.groups || []),
                users: uniq((rule.users || []).map(norm))
            };
        }
        if (Object.keys(toolOut).length) out[norm(tool)] = toolOut;
    }
    return out;
}

/**
 * Planer-Konfiguration (Basis) + IT-UI-Einstellung (Overlay).
 * Rollen: Overlay ersetzt, wenn gesetzt. Gruppen/Personen: Union,
 * damit eingerichtete Planer-Gruppen nicht verloren gehen.
 */
export function mergeToolSettings(base, overlay) {
    const b = normalizeToolSettings(base);
    const o = normalizeToolSettings(overlay);
    const out = {};
    for (const tool of uniq([...Object.keys(b), ...Object.keys(o)])) {
        out[tool] = {};
        for (const action of TOOL_SETTING_ACTIONS) {
            const br = b[tool] && b[tool][action];
            const or = o[tool] && o[tool][action];
            if (!br && !or) continue;
            out[tool][action] = {
                roles: or ? or.roles : br.roles,
                groups: uniq([...((br && br.groups) || []), ...((or && or.groups) || [])]),
                users: uniq([...((br && br.users) || []), ...((or && or.users) || [])])
            };
        }
    }
    return out;
}

function defaultStorage(storage) {
    if (storage) return storage;
    try {
        return typeof localStorage !== 'undefined' ? localStorage : null;
    } catch {
        return null;
    }
}

export function loadToolPermissionSettings(storage) {
    const store = defaultStorage(storage);
    if (!store) return {};
    try {
        return normalizeToolSettings(JSON.parse(store.getItem(TOOL_SETTINGS_STORAGE_KEY) || '{}'));
    } catch {
        return {};
    }
}

function audit(entry) {
    try {
        if (typeof window !== 'undefined' && window.ms365ActionLog) {
            window.ms365ActionLog.append(entry);
        }
    } catch {
        /* Audit darf Speichern nicht blockieren */
    }
}

/** Ein Tool speichern (andere Tools bleiben), mit Audit-Hinweis. */
export function saveToolPermissionSettings(tool, actions, storage) {
    const store = defaultStorage(storage);
    const all = loadToolPermissionSettings(store);
    const normalized = normalizeToolSettings({ [tool]: actions });
    if (normalized[norm(tool)]) all[norm(tool)] = normalized[norm(tool)];
    else delete all[norm(tool)];
    if (store) {
        try {
            store.setItem(TOOL_SETTINGS_STORAGE_KEY, JSON.stringify(all));
        } catch {
            /* ignore */
        }
    }
    audit({
        tool: 'it-einstellungen',
        action: 'tool-rechte-speichern',
        target: norm(tool),
        summary: 'Tool-Rechte für ' + norm(tool) + ' gespeichert (Vorschau geprüft).'
    });
    return all;
}

/** Ein Tool auf sichere Defaults zurücksetzen (= Einstellung entfernen). */
export function resetToolPermissionSettings(tool, storage) {
    const store = defaultStorage(storage);
    const all = loadToolPermissionSettings(store);
    delete all[norm(tool)];
    if (store) {
        try {
            store.setItem(TOOL_SETTINGS_STORAGE_KEY, JSON.stringify(all));
        } catch {
            /* ignore */
        }
    }
    audit({
        tool: 'it-einstellungen',
        action: 'tool-rechte-zuruecksetzen',
        target: norm(tool),
        summary: 'Tool-Rechte für ' + norm(tool) + ' auf sichere Defaults zurückgesetzt.'
    });
    return all;
}

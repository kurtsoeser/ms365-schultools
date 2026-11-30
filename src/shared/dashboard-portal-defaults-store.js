/**
 * Schul-Portal-Standard (IT): angeheftete Home-Apps und Portal-Navigation.
 * Persönliche Favoriten bleiben getrennt (ms365-dashboard-favorites-v1).
 */
import { notifyAppLocalDataChanged } from './app-local-data-notify.js';
import {
    DASHBOARD_LEHRER_SCHUELER_APPS,
    DASHBOARD_PORTAL_SECTIONS_BY_VIEW
} from './dashboard-audience-catalog.js';

export const DASHBOARD_PORTAL_DEFAULTS_STORAGE_KEY = 'ms365-dashboard-portal-defaults-v1';
export const DASHBOARD_PORTAL_DEFAULTS_VERSION = 2;

/**
 * @typedef {{
 *   id: string,
 *   label: string,
 *   icon: string,
 *   visible: boolean,
 *   toolIds: string[]
 * }} PortalSectionDefaults
 *
 * @typedef {{
 *   homePinned: string[],
 *   sections: PortalSectionDefaults[],
 *   sectionOrder: string[]
 * }} PortalPersonaDefaults
 *
 * @typedef {{
 *   version: number,
 *   lehrer: PortalPersonaDefaults,
 *   schueler: PortalPersonaDefaults
 * }} DashboardPortalDefaultsConfig
 */

function safeParse(raw) {
    try {
        return JSON.parse(String(raw));
    } catch {
        return null;
    }
}

/** @returns {Storage|null} */
function defaultStorage() {
    try {
        return typeof localStorage !== 'undefined' ? localStorage : null;
    } catch {
        return null;
    }
}

/**
 * @param {unknown} list
 * @returns {string[]}
 */
export function normalizeToolIdList(list) {
    if (!Array.isArray(list)) return [];
    const out = [];
    const seen = new Set();
    for (const raw of list) {
        const id = String(raw || '').trim();
        if (!id || seen.has(id)) continue;
        if (!DASHBOARD_LEHRER_SCHUELER_APPS.includes(id)) continue;
        seen.add(id);
        out.push(id);
    }
    return out;
}

/**
 * @param {unknown} value
 * @param {string} fallback
 * @returns {string}
 */
function normalizeSectionLabel(value, fallback) {
    const label = String(value ?? '')
        .replace(/\s+/g, ' ')
        .trim()
        .slice(0, 60);
    return label || fallback;
}

/**
 * @param {unknown} value
 * @param {string} fallback
 * @returns {string}
 */
function normalizeSectionIcon(value, fallback) {
    const raw = String(value || '').trim();
    if (/^bi bi-[a-z0-9-]+$/i.test(raw)) return raw;
    if (/^bi-[a-z0-9-]+$/i.test(raw)) return 'bi ' + raw;
    return fallback;
}

/**
 * Gibt den Produktstandard als neue, veränderbare Datenstruktur zurück.
 * @param {'lehrer'|'schueler'} view
 * @returns {PortalSectionDefaults[]}
 */
export function defaultPortalSections(view) {
    const key = view === 'schueler' ? 'schueler' : 'lehrer';
    return (DASHBOARD_PORTAL_SECTIONS_BY_VIEW[key] || []).map((section) => ({
        id: String(section.id || '').trim(),
        label: String(section.label || section.id || '').trim(),
        icon: normalizeSectionIcon(section.icon, 'bi bi-grid'),
        visible: true,
        toolIds: normalizeToolIdList(section.toolIds)
    }));
}

/**
 * @param {'lehrer'|'schueler'} view
 * @param {unknown} list
 * @returns {string[]}
 */
export function normalizeSectionOrder(view, list) {
    const known = (DASHBOARD_PORTAL_SECTIONS_BY_VIEW[view] || []).map((s) => s.id);
    const knownSet = new Set(known);
    if (!Array.isArray(list)) return [];
    const out = [];
    const seen = new Set();
    for (const raw of list) {
        const id = String(raw || '').trim();
        if (!id || seen.has(id) || !knownSet.has(id)) continue;
        seen.add(id);
        out.push(id);
    }
    return out;
}

/**
 * @template {{ id: string }} T
 * @param {T[]} sections
 * @param {string[]} [sectionOrder]
 * @returns {T[]}
 */
export function applyPortalSectionOrder(sections, sectionOrder) {
    const list = Array.isArray(sections) ? sections.slice() : [];
    const order = Array.isArray(sectionOrder) ? sectionOrder.filter(Boolean) : [];
    if (!order.length || !list.length) return list;
    const byId = new Map(list.map((s) => [s.id, s]));
    /** @type {T[]} */
    const ordered = [];
    const seen = new Set();
    for (const id of order) {
        const sec = byId.get(id);
        if (sec && !seen.has(id)) {
            ordered.push(sec);
            seen.add(id);
        }
    }
    for (const sec of list) {
        if (!seen.has(sec.id)) ordered.push(sec);
    }
    return ordered;
}

/**
 * Vollständige v2-Sektionen mit sicheren Bezeichnungen, Icons und eindeutigen Tool-IDs.
 * Nicht vorhandene bekannte Sektionen werden mit dem Produktstandard ergänzt.
 * @param {'lehrer'|'schueler'} view
 * @param {unknown} sections
 * @returns {PortalSectionDefaults[]}
 */
export function normalizePortalSections(view, sections) {
    const defaults = defaultPortalSections(view);
    if (!Array.isArray(sections) || !sections.length) return defaults;
    const byId = new Map(defaults.map((section) => [section.id, section]));
    const custom = [];
    const customIds = new Set();

    for (const raw of sections) {
        if (!raw || typeof raw !== 'object') continue;
        const source = /** @type {Record<string, unknown>} */ (raw);
        const id = String(source.id || '').trim();
        const fallback = byId.get(id);
        if (!fallback || customIds.has(id)) continue;
        customIds.add(id);
        custom.push({
            id,
            label: normalizeSectionLabel(source.label, fallback.label),
            icon: normalizeSectionIcon(source.icon, fallback.icon),
            visible: source.visible === false ? false : true,
            toolIds: Object.prototype.hasOwnProperty.call(source, 'toolIds')
                ? normalizeToolIdList(source.toolIds)
                : fallback.toolIds.slice()
        });
    }

    const complete = custom.concat(defaults.filter((section) => !customIds.has(section.id)));
    const usedTools = new Set();
    return complete.map((section) => ({
        ...section,
        toolIds: (section.toolIds || []).filter((id) => {
            if (usedTools.has(id)) return false;
            usedTools.add(id);
            return true;
        })
    }));
}

/**
 * @param {'lehrer'|'schueler'} view
 * @param {unknown} block
 * @returns {PortalPersonaDefaults}
 */
function normalizePersonaDefaults(view, block) {
    const defaults = defaultPortalSections(view);
    if (!block || typeof block !== 'object') {
        return {
            homePinned: [],
            sections: defaults,
            sectionOrder: defaults.map((section) => section.id)
        };
    }
    const source = /** @type {Record<string, unknown>} */ (block);
    let sections;
    if (Array.isArray(source.sections) && source.sections.length) {
        sections = normalizePortalSections(view, source.sections);
    } else {
        const legacyOrder = normalizeSectionOrder(view, source.sectionOrder);
        sections = applyPortalSectionOrder(defaults, legacyOrder);
    }
    return {
        homePinned: normalizeToolIdList(source.homePinned),
        sections,
        sectionOrder: sections.map((section) => section.id)
    };
}

/** @returns {DashboardPortalDefaultsConfig} */
export function emptyPortalDefaultsConfig() {
    const lehrer = normalizePersonaDefaults('lehrer', null);
    const schueler = normalizePersonaDefaults('schueler', null);
    return {
        version: DASHBOARD_PORTAL_DEFAULTS_VERSION,
        lehrer,
        schueler
    };
}

/**
 * @param {unknown} data
 * @returns {DashboardPortalDefaultsConfig}
 */
export function normalizePortalDefaultsConfig(data) {
    const base = emptyPortalDefaultsConfig();
    if (!data || typeof data !== 'object') return base;
    const src = /** @type {Record<string, unknown>} */ (data);
    for (const view of /** @type {const} */ (['lehrer', 'schueler'])) {
        base[view] = normalizePersonaDefaults(view, src[view]);
    }
    return base;
}

/**
 * @param {Storage} [storage]
 * @returns {DashboardPortalDefaultsConfig}
 */
export function loadPortalDefaultsConfig(storage) {
    try {
        const target = storage || defaultStorage();
        if (!target) return emptyPortalDefaultsConfig();
        const raw = target.getItem(DASHBOARD_PORTAL_DEFAULTS_STORAGE_KEY);
        const data = safeParse(raw);
        return normalizePortalDefaultsConfig(data);
    } catch {
        return emptyPortalDefaultsConfig();
    }
}

/**
 * @param {DashboardPortalDefaultsConfig} config
 * @param {Storage} [storage]
 */
export function savePortalDefaultsConfig(config, storage) {
    const payload = normalizePortalDefaultsConfig(config);
    try {
        const target = storage || defaultStorage();
        if (target) target.setItem(DASHBOARD_PORTAL_DEFAULTS_STORAGE_KEY, JSON.stringify(payload));
    } catch {
        /* ignore */
    }
    try {
        window.dispatchEvent(new CustomEvent('ms365-dashboard-portal-defaults-changed'));
    } catch {
        /* ignore */
    }
    notifyAppLocalDataChanged('dashboard-portal-defaults');
    return payload;
}

export function resetPortalDefaultsConfig(storage) {
    return savePortalDefaultsConfig(emptyPortalDefaultsConfig(), storage);
}

/**
 * @param {'lehrer'|'schueler'} view
 * @param {string[]} homePinned
 * @param {DashboardPortalDefaultsConfig} [base]
 * @param {Storage} [storage]
 */
export function setPortalHomePinned(view, homePinned, base, storage) {
    const cfg = base || loadPortalDefaultsConfig(storage);
    const next = normalizePortalDefaultsConfig(cfg);
    if (view !== 'lehrer' && view !== 'schueler') return next;
    next[view] = {
        ...next[view],
        homePinned: normalizeToolIdList(homePinned)
    };
    return savePortalDefaultsConfig(next, storage);
}

/**
 * @param {'lehrer'|'schueler'} view
 * @param {string[]} sectionOrder
 * @param {DashboardPortalDefaultsConfig} [base]
 * @param {Storage} [storage]
 */
export function setPortalSectionOrder(view, sectionOrder, base, storage) {
    const cfg = base || loadPortalDefaultsConfig(storage);
    const next = normalizePortalDefaultsConfig(cfg);
    if (view !== 'lehrer' && view !== 'schueler') return next;
    next[view] = {
        ...next[view],
        sections: applyPortalSectionOrder(
            next[view].sections,
            normalizeSectionOrder(view, sectionOrder)
        )
    };
    return savePortalDefaultsConfig(next, storage);
}

/**
 * Speichert die vollständige Sektionsdefinition einer Persona.
 * @param {'lehrer'|'schueler'} view
 * @param {PortalSectionDefaults[]} sections
 * @param {DashboardPortalDefaultsConfig} [base]
 * @param {Storage} [storage]
 */
export function setPortalSections(view, sections, base, storage) {
    const cfg = base || loadPortalDefaultsConfig(storage);
    const next = normalizePortalDefaultsConfig(cfg);
    if (view !== 'lehrer' && view !== 'schueler') return next;
    next[view] = {
        ...next[view],
        sections: normalizePortalSections(view, sections)
    };
    return savePortalDefaultsConfig(next, storage);
}

/**
 * Ändert sichere Metadaten einer bestehenden Portal-Sektion.
 * @param {'lehrer'|'schueler'} view
 * @param {string} sectionId
 * @param {{ label?: unknown, icon?: unknown, visible?: boolean }} patch
 * @param {DashboardPortalDefaultsConfig} [base]
 * @param {Storage} [storage]
 */
export function updatePortalSection(view, sectionId, patch, base, storage) {
    const cfg = base || loadPortalDefaultsConfig(storage);
    const next = normalizePortalDefaultsConfig(cfg);
    if (view !== 'lehrer' && view !== 'schueler') return next;
    const id = String(sectionId || '').trim();
    next[view] = {
        ...next[view],
        sections: next[view].sections.map((section) => {
            if (section.id !== id) return section;
            return {
                ...section,
                label: Object.prototype.hasOwnProperty.call(patch || {}, 'label')
                    ? patch.label
                    : section.label,
                icon: Object.prototype.hasOwnProperty.call(patch || {}, 'icon')
                    ? patch.icon
                    : section.icon,
                visible:
                    patch && typeof patch.visible === 'boolean'
                        ? patch.visible
                        : section.visible
            };
        })
    };
    return savePortalDefaultsConfig(next, storage);
}

/**
 * Ordnet ein Werkzeug einer bekannten Sektion zu; leer entfernt es aus der Leiste.
 * @param {'lehrer'|'schueler'} view
 * @param {string} toolId
 * @param {string} sectionId
 * @param {DashboardPortalDefaultsConfig} [base]
 * @param {Storage} [storage]
 */
export function movePortalToolToSection(view, toolId, sectionId, base, storage) {
    const cfg = base || loadPortalDefaultsConfig(storage);
    const next = normalizePortalDefaultsConfig(cfg);
    if (view !== 'lehrer' && view !== 'schueler') return next;
    const id = String(toolId || '').trim();
    const targetId = String(sectionId || '').trim();
    if (!DASHBOARD_LEHRER_SCHUELER_APPS.includes(id)) return next;
    const targetExists =
        !targetId || next[view].sections.some((section) => section.id === targetId);
    if (!targetExists) return next;

    next[view] = {
        ...next[view],
        sections: next[view].sections.map((section) => ({
            ...section,
            toolIds: (section.toolIds || []).filter((tool) => tool !== id)
        }))
    };
    if (targetId) {
        next[view].sections = next[view].sections.map((section) =>
            section.id === targetId
                ? { ...section, toolIds: [...section.toolIds, id] }
                : section
        );
    }
    return savePortalDefaultsConfig(next, storage);
}

/**
 * Verschiebt ein Werkzeug innerhalb seiner aktuellen Sektion.
 * @param {'lehrer'|'schueler'} view
 * @param {string} sectionId
 * @param {string} toolId
 * @param {-1|1|number} direction
 * @param {DashboardPortalDefaultsConfig} [base]
 * @param {Storage} [storage]
 */
export function movePortalToolWithinSection(
    view,
    sectionId,
    toolId,
    direction,
    base,
    storage
) {
    const cfg = base || loadPortalDefaultsConfig(storage);
    const next = normalizePortalDefaultsConfig(cfg);
    if (view !== 'lehrer' && view !== 'schueler') return next;
    const delta = Number(direction) < 0 ? -1 : 1;
    next[view] = {
        ...next[view],
        sections: next[view].sections.map((section) => {
            if (section.id !== sectionId) return section;
            const toolIds = (section.toolIds || []).slice();
            const index = toolIds.indexOf(String(toolId || '').trim());
            const target = index + delta;
            if (index < 0 || target < 0 || target >= toolIds.length) return section;
            [toolIds[index], toolIds[target]] = [toolIds[target], toolIds[index]];
            return { ...section, toolIds };
        })
    };
    return savePortalDefaultsConfig(next, storage);
}

/**
 * Löst die finalen, bereits nach Schulkonfiguration geordneten Portal-Sektionen auf.
 * Die Aufrufer liefern die aktuelle Rollen-/Lizenzsichtbarkeit als reine Funktion.
 * @param {'lehrer'|'schueler'} view
 * @param {{
 *   config?: DashboardPortalDefaultsConfig,
 *   isToolVisible?: (toolId: string) => boolean
 * }} [opts]
 * @returns {PortalSectionDefaults[]}
 */
export function resolvePortalSections(view, opts) {
    const key = view === 'schueler' ? 'schueler' : 'lehrer';
    const config = normalizePortalDefaultsConfig(
        opts && opts.config ? opts.config : loadPortalDefaultsConfig()
    );
    const isVisible =
        opts && typeof opts.isToolVisible === 'function'
            ? opts.isToolVisible
            : function () {
                  return true;
              };

    return config[key].sections
        .filter((section) => section.visible)
        .map((section) => ({
            ...section,
            toolIds: (section.toolIds || []).filter((id) => isVisible(id))
        }))
        .filter((section) => section.toolIds.length);
}

/**
 * Home-Apps: Schul-Pins zuerst, dann persönliche Favoriten, dann Fallback-Priorität.
 * Nur IDs, die in visibleIds liegen.
 *
 * @param {{
 *   visibleIds: string[],
 *   schoolPinned?: string[],
 *   personalFavorites?: string[],
 *   fallbackPriority?: string[],
 *   max?: number
 * }} opts
 * @returns {string[]}
 */
export function resolvePortalHomeToolIds(opts) {
    const visible = new Set((opts.visibleIds || []).map(String));
    const max = Math.max(1, Number(opts.max) || 6);
    /** @type {string[]} */
    const out = [];
    const push = (id) => {
        const t = String(id || '').trim();
        if (!t || out.includes(t) || !visible.has(t)) return;
        if (out.length < max) out.push(t);
    };
    (opts.schoolPinned || []).forEach(push);
    (opts.personalFavorites || []).forEach(push);
    (opts.fallbackPriority || []).forEach(push);
    (opts.visibleIds || []).forEach(push);
    return out;
}

/**
 * Einstellungen Teams-Antrag (Freigeber-Gruppe + Extra-Mails, Nomenklatur).
 */

import { resolveSchoolToolSiteUrl } from '../../shared/school-tool-sites.js';

const KEY = 'ms365-teams-antrag-settings-v1';
export const SP_SETTINGS_KEY = 'ms365-teams-antrag-sp-settings-v1';
export const TEAMS_ANTRAG_LIST_TITLE = 'TeamAntraege';

/**
 * @returns {{
 *   freigeberMails: string[],
 *   freigeberGroupId: string,
 *   freigeberGroupName: string,
 *   nomenklaturHinweis: string,
 *   schuelerDuertenBeantragen: boolean
 * }}
 */
export function defaultSettings() {
    return {
        freigeberMails: [],
        freigeberGroupId: '',
        freigeberGroupName: '',
        nomenklaturHinweis:
            'Präfixe: ag-, fg-, prj-, kl- + Schuljahr + Kurzname. Keine Umlaute im Alias.',
        schuelerDuertenBeantragen: true
    };
}

/**
 * @param {unknown} raw
 */
export function normalizeSettings(raw) {
    const d = defaultSettings();
    const r = raw && typeof raw === 'object' ? raw : {};
    const mails = Array.isArray(r.freigeberMails)
        ? r.freigeberMails
        : String(r.freigeberMails || '')
              .split(/[\n;,]+/)
              .map((s) => s.trim());
    const groupId = String(r.freigeberGroupId || '').trim();
    return {
        freigeberMails: mails
            .map((s) => String(s || '').trim().toLowerCase())
            .filter((s) => s.includes('@')),
        freigeberGroupId: /^[0-9a-f-]{36}$/i.test(groupId) ? groupId : '',
        freigeberGroupName: String(r.freigeberGroupName || '').trim().slice(0, 200),
        nomenklaturHinweis: String(
            r.nomenklaturHinweis != null ? r.nomenklaturHinweis : d.nomenklaturHinweis
        ),
        schuelerDuertenBeantragen: r.schuelerDuertenBeantragen === false ? false : true
    };
}

export function loadTeamsAntragSettings() {
    try {
        if (typeof localStorage === 'undefined') return defaultSettings();
        const raw = localStorage.getItem(KEY);
        if (!raw) return defaultSettings();
        return normalizeSettings(JSON.parse(raw));
    } catch {
        return defaultSettings();
    }
}

/**
 * @param {Partial<ReturnType<typeof defaultSettings>>} partial
 */
export function saveTeamsAntragSettings(partial) {
    const next = normalizeSettings({ ...loadTeamsAntragSettings(), ...(partial || {}) });
    try {
        if (typeof localStorage !== 'undefined') {
            localStorage.setItem(KEY, JSON.stringify(next));
        }
    } catch {
        /* ignore */
    }
    return next;
}

export function loadTeamsAntragSpSettings() {
    try {
        const raw = localStorage.getItem(SP_SETTINGS_KEY);
        const o = raw ? JSON.parse(raw) : {};
        return {
            siteUrl: String((o && o.siteUrl) || '').trim(),
            listAntraege:
                String((o && o.listAntraege) || TEAMS_ANTRAG_LIST_TITLE).trim() ||
                TEAMS_ANTRAG_LIST_TITLE
        };
    } catch {
        return { siteUrl: '', listAntraege: TEAMS_ANTRAG_LIST_TITLE };
    }
}

export function saveTeamsAntragSpSettings(partial) {
    const cur = loadTeamsAntragSpSettings();
    const next = {
        siteUrl:
            partial && partial.siteUrl != null
                ? String(partial.siteUrl).trim()
                : cur.siteUrl,
        listAntraege:
            partial && partial.listAntraege != null
                ? String(partial.listAntraege).trim() || cur.listAntraege
                : cur.listAntraege
    };
    try {
        localStorage.setItem(SP_SETTINGS_KEY, JSON.stringify(next));
    } catch {
        /* ignore */
    }
    return next;
}

export function resolveTeamsAntragSiteUrl() {
    return resolveSchoolToolSiteUrl('teamsAntrag') || '';
}

/**
 * App-Rollen Förderkurse (Demo-Override + Setup-Koordinator).
 */
import { loadKoordinatorEmails, normalizeRole, persistRole } from './foerderkurse-planer-state.js';
import { emailsMatch } from './foerderkurse-planer-logic.js';

export function isFkDemoRoleUiEnabled() {
    try {
        return /(?:\?|&)demoRole=1(?:&|$)/.test(String(window.location.search || ''));
    } catch {
        return false;
    }
}

export function readDemoRoleOverrideFromUrl() {
    try {
        const u = new URL(window.location.href);
        const r = String(u.searchParams.get('role') || '').toLowerCase();
        if (r === 'koordinator' || r === 'trainingslehrer' || r === 'admin' || r === 'einreicher') {
            return r;
        }
    } catch {
        /* ignore */
    }
    return '';
}

/**
 * @param {object} state
 * @param {string} accountEmail
 */
export function applyFkRoleFromSetup(state, accountEmail) {
    const email = String(accountEmail || '')
        .trim()
        .toLowerCase();
    const demo = isFkDemoRoleUiEnabled();
    const urlRole = readDemoRoleOverrideFromUrl();
    if (demo && urlRole) {
        state.role = normalizeRole(urlRole);
        state.demoRoleOverride = true;
        persistRole(state.role);
        state.roleHint = 'Demo-Rolle per URL';
        return state;
    }
    const koords = loadKoordinatorEmails();
    if (email && koords.some((k) => emailsMatch(k, email))) {
        state.role = 'koordinator';
        state.roleHint = 'Koordination (Setup)';
        persistRole('koordinator');
        return state;
    }
    // Sonst Einreicher – TL-Inbox filtert über Item-Zuordnung
    if (!state.demoRoleOverride) {
        state.role = normalizeRole(state.role || 'einreicher');
        if (state.role === 'koordinator' && (!email || !koords.some((k) => emailsMatch(k, email)))) {
            state.role = 'einreicher';
        }
    }
    return state;
}

export function shellPreferredFkRole(state) {
    return normalizeRole(state && state.role);
}

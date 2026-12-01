/**
 * Berechtigungen für die optionale SharePoint-Liste Elternsprechtag-Termine.
 */

export const ELTERNSPRECHTAG_PERMISSIONS_KEY = 'ms365-elternsprechtag-permissions-v1';

export function normalizeElternsprechtagPermissions(raw) {
    const r = raw && typeof raw === 'object' ? raw : {};
    return {
        adminGroups: Array.isArray(r.adminGroups) ? r.adminGroups.filter(Boolean) : [],
        adminUsers: Array.isArray(r.adminUsers) ? r.adminUsers.filter(Boolean) : [],
        readGroups: Array.isArray(r.readGroups) ? r.readGroups.filter(Boolean) : [],
        readUsers: Array.isArray(r.readUsers) ? r.readUsers.filter(Boolean) : [],
        ownUsers: Array.isArray(r.ownUsers) ? r.ownUsers.filter(Boolean) : [],
        ownItemLevel: r.ownItemLevel !== false
    };
}

export function loadElternsprechtagPermissions() {
    try {
        return normalizeElternsprechtagPermissions(
            JSON.parse(localStorage.getItem(ELTERNSPRECHTAG_PERMISSIONS_KEY) || '{}')
        );
    } catch {
        return normalizeElternsprechtagPermissions({});
    }
}

export function saveElternsprechtagPermissions(patch) {
    const next = normalizeElternsprechtagPermissions({
        ...loadElternsprechtagPermissions(),
        ...(patch && typeof patch === 'object' ? patch : {})
    });
    try {
        localStorage.setItem(ELTERNSPRECHTAG_PERMISSIONS_KEY, JSON.stringify(next));
    } catch {
        /* ignore */
    }
    return next;
}

export function summarizeElternsprechtagPermissions(perms) {
    const p = normalizeElternsprechtagPermissions(perms);
    return {
        adminCount: p.adminGroups.length + p.adminUsers.length,
        readCount: p.readGroups.length + p.readUsers.length,
        ownCount: p.ownUsers.length,
        ownItemLevel: p.ownItemLevel
    };
}

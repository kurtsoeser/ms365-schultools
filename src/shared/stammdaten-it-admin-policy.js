/**
 * Sichtbarkeit und Pop-ups der IT-Sicherungsbibliothek.
 * Nur Schul-IT / IT-Admins dürfen Speicher-Status, Einrichtung und Konflikte sehen.
 */

export function isItStorageAdminPersona(personas) {
    if (!personas || !personas.loggedIn) return false;
    return !!(
        personas.isIt ||
        personas.designatedSchoolIt ||
        personas.globalAdmin ||
        personas.operator
    );
}

export function isCurrentItStorageAdmin() {
    if (typeof window === 'undefined') return false;
    try {
        if (isItStorageAdminPersona(window.__ms365DashboardPersonasLast)) return true;
    } catch {
        /* ignore */
    }
    try {
        const raw = sessionStorage.getItem('ms365-dashboard-persona-cache-v2');
        if (raw) {
            const parsed = JSON.parse(raw);
            if (isItStorageAdminPersona(parsed && parsed.personas)) return true;
        }
    } catch {
        /* ignore */
    }
    try {
        if (
            window.ms365OperatorAccess &&
            typeof window.ms365OperatorAccess.isCurrentUserOperator === 'function' &&
            window.ms365OperatorAccess.isCurrentUserOperator()
        ) {
            return true;
        }
    } catch {
        /* ignore */
    }
    return false;
}

export default {
    isItStorageAdminPersona,
    isCurrentItStorageAdmin
};

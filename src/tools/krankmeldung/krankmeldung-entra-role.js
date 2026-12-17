/**
 * Krankmeldung: Verwaltung/IT sehen Details, Direktion nur Anzahl,
 * KV nur eigene Klasse (docs/demo-berechtigungen.md).
 */
import {
    resolveAblaufAdminAccess,
    resolveIsAblaufKvMember
} from '../../shared/ablauf-admin-entra.js';
import { getKrankmeldungAccount, resolveKvKlassenForEmail } from './krankmeldung-klassen.js';
import { announceStaffAccess } from '../../shared/app-role-chrome.js';

/** @type {{ email: string, isAdmin: boolean, isDirektion: boolean, roles: string[], isKv: boolean, sources: string[], demo: boolean, resolved: boolean }} */
let cache = {
    email: '',
    isAdmin: false,
    isDirektion: false,
    roles: [],
    isKv: false,
    sources: [],
    demo: false,
    resolved: false
};

/**
 * @param {string} [email]
 */
export async function resolveKrankmeldungRoles(email) {
    const acc = getKrankmeldungAccount();
    const em = String(email || acc.email || '')
        .trim()
        .toLowerCase();
    const admin = await resolveAblaufAdminAccess(em, {
        includeIt: true,
        includeVerwaltung: true
    });
    const kvKlassen = resolveKvKlassenForEmail(em);
    let isKv = !!(kvKlassen && kvKlassen.length);
    if (!isKv) {
        try {
            isKv = await resolveIsAblaufKvMember();
        } catch {
            /* ignore */
        }
    }
    const roles = admin.roles || [];
    cache = {
        email: em,
        // Detail-Inbox nur Verwaltung/IT/Tool-Admin; Direktion allein = Anzahl.
        isAdmin: roles.some((r) => ['verwaltung', 'it', 'admin'].includes(r)),
        isDirektion: roles.includes('direktion'),
        roles: roles.slice(),
        isKv,
        sources: admin.sources || [],
        demo: !!admin.demo,
        resolved: true
    };
    announceStaffAccess('krankmeldung', {
        email: em,
        isAdmin: cache.isAdmin,
        isDirektion: cache.isDirektion,
        roles: cache.roles,
        isKv: cache.isKv,
        sources: cache.sources
    });
    return {
        isAdmin: cache.isAdmin,
        isDirektion: cache.isDirektion,
        canSeeCount: cache.isAdmin || cache.isDirektion || cache.isKv,
        roles: cache.roles.slice(),
        isKv: cache.isKv,
        sources: cache.sources.slice(),
        demo: cache.demo,
        kvKlassen: kvKlassen || []
    };
}

export function getKrankmeldungRoleCache() {
    return {
        email: cache.email,
        isAdmin: cache.isAdmin,
        isDirektion: cache.isDirektion,
        roles: cache.roles.slice(),
        isKv: cache.isKv,
        sources: cache.sources.slice(),
        demo: cache.demo,
        resolved: cache.resolved
    };
}

export function isKrankmeldungAdminCached(email) {
    const em = String(email || '')
        .trim()
        .toLowerCase();
    if (cache.resolved && cache.email === em) return cache.isAdmin;
    return false;
}

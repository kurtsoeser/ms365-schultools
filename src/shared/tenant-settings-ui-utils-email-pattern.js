/**
 * School e-mail pattern helpers for tenant-settings-ui (Lehrer / Schüler getrennt).
 */
import { normStr } from './tenant-settings-ui-utils-dialog.js';

function schoolDomainForEmail() {
    if (typeof window.ms365GetSchoolDomainNoAt === 'function') {
        return normStr(window.ms365GetSchoolDomainNoAt()).replace(/^@+/, '');
    }
    return '';
}

function emailPatternFromSelect(id, fallback) {
    const el = document.getElementById(id);
    const v = el ? normStr(el.value) : '';
    return v || fallback || 'vorname.nachname';
}

/** @returns {'first'|'all'} */
function emailFirstNameModeFromSelect(id, fallback) {
    const el = document.getElementById(id);
    const raw = el ? normStr(el.value).toLowerCase() : '';
    const api = window.ms365PersonEmailFromName;
    if (api && typeof api.resolveFirstNameMode === 'function') {
        return api.resolveFirstNameMode(raw || fallback || 'first');
    }
    if (raw === 'all' || raw === 'alle') return 'all';
    if (raw === 'first' || raw === 'erster') return 'first';
    const fb = String(fallback || 'first').toLowerCase();
    return fb === 'all' ? 'all' : 'first';
}

/**
 * @param {'teachers'|'students'} role
 * @returns {{ patternId: string, firstNameMode: 'first'|'all' } | null}
 */
function emailPatternBundleFromLocalStorage(role) {
    try {
        const raw =
            localStorage.getItem('ms365-tenant-school-email-pattern-v1') ||
            localStorage.getItem('ms365-tenant-teachers-email-pattern-v1') ||
            '';
        if (!raw) return null;
        try {
            const obj = JSON.parse(raw);
            if (obj && typeof obj === 'object' && !Array.isArray(obj)) {
                if (obj.teachers || obj.students) {
                    const slice = role === 'students' ? obj.students : obj.teachers;
                    if (slice && typeof slice === 'object') {
                        return {
                            patternId: String(slice.patternId || slice.pattern || 'vorname.nachname'),
                            firstNameMode: emailFirstNameModeFromSelect('', String(slice.firstNameMode || 'first'))
                        };
                    }
                }
                // Legacy schulweit
                return {
                    patternId: String(obj.patternId || obj.pattern || '').trim() || 'vorname.nachname',
                    firstNameMode: emailFirstNameModeFromSelect('', String(obj.firstNameMode || 'first'))
                };
            }
        } catch {
            /* Legacy-String */
        }
        return {
            patternId: String(raw).trim() || 'vorname.nachname',
            firstNameMode: 'first'
        };
    } catch {
        return null;
    }
}

function emailPatternFromLocalStorageFallback(role) {
    const bundle = emailPatternBundleFromLocalStorage(role || 'teachers');
    return bundle ? bundle.patternId : '';
}

function emailFirstNameModeFromLocalStorageFallback(role) {
    const bundle = emailPatternBundleFromLocalStorage(role || 'teachers');
    return bundle ? bundle.firstNameMode : '';
}

/**
 * @param {'teachers'|'students'} role
 */
function tenantRoleEmailPatternId(role) {
    const r = role === 'students' ? 'students' : 'teachers';
    if (r === 'students') {
        return emailPatternFromSelect(
            'tenantStudentsEmailPattern',
            emailPatternFromSelect(
                'swStudentsEmailPattern',
                emailPatternFromSelect(
                    'evImportEmailPattern',
                    emailPatternFromLocalStorageFallback('students') || 'vorname.nachname'
                )
            )
        );
    }
    return emailPatternFromSelect(
        'tenantTeachersEmailPattern',
        emailPatternFromSelect(
            'tenantSchoolEmailPattern',
            emailPatternFromSelect(
                'swTeachersEmailPattern',
                emailPatternFromLocalStorageFallback('teachers') || 'vorname.nachname'
            )
        )
    );
}

/**
 * @param {'teachers'|'students'} role
 */
function tenantRoleEmailFirstNameMode(role) {
    const r = role === 'students' ? 'students' : 'teachers';
    if (r === 'students') {
        return emailFirstNameModeFromSelect(
            'tenantStudentsEmailGivenNames',
            emailFirstNameModeFromSelect(
                'swStudentsEmailGivenNames',
                emailFirstNameModeFromSelect(
                    'evImportEmailGivenNames',
                    emailFirstNameModeFromLocalStorageFallback('students') || 'first'
                )
            )
        );
    }
    return emailFirstNameModeFromSelect(
        'tenantTeachersEmailGivenNames',
        emailFirstNameModeFromSelect(
            'tenantSchoolEmailGivenNames',
            emailFirstNameModeFromSelect(
                'swTeachersEmailGivenNames',
                emailFirstNameModeFromLocalStorageFallback('teachers') || 'first'
            )
        )
    );
}

/** @deprecated Alias – Lehrkräfte-Muster (früher schulweit). */
function tenantSchoolEmailPatternId() {
    return tenantRoleEmailPatternId('teachers');
}

/** @deprecated Alias – Lehrkräfte firstNameMode. */
function tenantSchoolEmailFirstNameMode() {
    return tenantRoleEmailFirstNameMode('teachers');
}

function tenantTeachersEmailPatternId() {
    return tenantRoleEmailPatternId('teachers');
}

function tenantTeachersEmailFirstNameMode() {
    return tenantRoleEmailFirstNameMode('teachers');
}

function tenantStudentsEmailPatternId() {
    return tenantRoleEmailPatternId('students');
}

function tenantStudentsEmailFirstNameMode() {
    return tenantRoleEmailFirstNameMode('students');
}

/**
 * Für Wizard/Import: Domain + getrennte Muster.
 * @returns {{ domain: string, teachers: { pattern: string, firstNameMode: string }, students: { pattern: string, firstNameMode: string }, pattern: string, firstNameMode: string }}
 */
function tenantEmailOptsBundle() {
    const domain = schoolDomainForEmail();
    const teachers = {
        pattern: tenantTeachersEmailPatternId(),
        firstNameMode: tenantTeachersEmailFirstNameMode()
    };
    const students = {
        pattern: tenantStudentsEmailPatternId(),
        firstNameMode: tenantStudentsEmailFirstNameMode()
    };
    return {
        domain: domain,
        teachers: teachers,
        students: students,
        // Legacy-Felder (Lehrkräfte) für ältere Aufrufer
        pattern: teachers.pattern,
        firstNameMode: teachers.firstNameMode
    };
}

export {
    schoolDomainForEmail,
    emailPatternFromSelect,
    emailFirstNameModeFromSelect,
    emailPatternFromLocalStorageFallback,
    emailFirstNameModeFromLocalStorageFallback,
    emailPatternBundleFromLocalStorage,
    tenantSchoolEmailPatternId,
    tenantSchoolEmailFirstNameMode,
    tenantRoleEmailPatternId,
    tenantRoleEmailFirstNameMode,
    tenantTeachersEmailPatternId,
    tenantTeachersEmailFirstNameMode,
    tenantStudentsEmailPatternId,
    tenantStudentsEmailFirstNameMode,
    tenantEmailOptsBundle
};

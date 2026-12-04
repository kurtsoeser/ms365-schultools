/**
 * State / Rollen: Förderkurse.
 */
import { filterItems, endFromStartAndDauer } from './foerderkurse-planer-logic.js';
import { LIST_TITLE_DEFAULT, DEFAULT_DAUER_MINUTEN } from './foerderkurse-planer-schema.js';
import { resolveSchoolToolSiteUrl } from '../../shared/school-tool-sites.js';

const ROLE_KEY = 'ms365-fk-planer-role-v1';
const SITE_KEY = 'ms365-fk-planer-site-v1';
const SETUP_KEY = 'ms365-fk-setup-v1';
const DEMO_KEY = 'ms365-fk-demo-items-v1';

/** @type {import('../../shared/school-tool-sites.js').SchoolToolSiteKind} */
export const FK_SITE_KIND = 'foerderkurse';

/** @typedef {'einreicher'|'koordinator'|'trainingslehrer'|'admin'} FkRole */

export const VIEWS = [
    { id: 'dashboard', label: 'Übersicht', icon: 'bi-house', roles: ['einreicher', 'koordinator', 'trainingslehrer', 'admin'] },
    { id: 'meine', label: 'Meine Anträge', icon: 'bi-person', roles: ['einreicher', 'koordinator', 'trainingslehrer', 'admin'] },
    { id: 'meine_kurse', label: 'Meine Kurse', icon: 'bi-journal-bookmark', roles: ['einreicher', 'koordinator', 'trainingslehrer', 'admin'] },
    { id: 'mitwirkung', label: 'Ich mache mit', icon: 'bi-people', roles: ['einreicher', 'koordinator', 'trainingslehrer', 'admin'] },
    { id: 'antrag', label: 'Kurs beantragen', icon: 'bi-plus-lg', roles: ['einreicher', 'koordinator', 'admin'] },
    { id: 'inbox_koord', label: 'Prüfung Koordination', icon: 'bi-inbox', roles: ['koordinator', 'admin'] },
    { id: 'inbox_tl', label: 'Bestätigung TL', icon: 'bi-check2-square', roles: ['trainingslehrer', 'koordinator', 'admin'] },
    { id: 'liste', label: 'Alle Kurse', icon: 'bi-list-ul', roles: ['koordinator', 'admin'] },
    /** Nur Vollzugriff / Direktion – nicht Koordination oder Gesamtliste-Leser */
    { id: 'einrichtung', label: 'Systemadministration', icon: 'bi-gear', roles: ['admin'] }
];

function viewById(id) {
    return VIEWS.find((v) => v.id === id) || null;
}

/**
 * @param {FkRole|string} role
 */
export function navSectionsForRole(role) {
    const r = normalizeRole(role);
    if (r === 'admin') {
        return [
            {
                id: 'arbeit',
                label: 'Arbeit',
                items: [
                    viewById('dashboard'),
                    viewById('inbox_koord'),
                    viewById('inbox_tl'),
                    viewById('liste'),
                    viewById('meine_kurse'),
                    viewById('antrag'),
                    viewById('meine'),
                    viewById('mitwirkung')
                ].filter(Boolean)
            },
            {
                id: 'system',
                label: 'System',
                items: [viewById('einrichtung')].filter(Boolean)
            }
        ].filter((s) => (s.items || []).length);
    }
    if (r === 'koordinator') {
        return [
            {
                id: 'arbeit',
                label: 'Arbeit',
                items: [
                    viewById('dashboard'),
                    viewById('inbox_koord'),
                    viewById('inbox_tl'),
                    viewById('liste'),
                    viewById('meine_kurse'),
                    viewById('antrag'),
                    viewById('meine'),
                    viewById('mitwirkung')
                ].filter(Boolean)
            }
        ];
    }
    if (r === 'trainingslehrer') {
        return [
            {
                id: 'arbeit',
                label: '',
                items: [
                    viewById('dashboard'),
                    viewById('inbox_tl'),
                    viewById('meine_kurse'),
                    viewById('meine'),
                    viewById('mitwirkung'),
                    viewById('antrag')
                ].filter(Boolean)
            }
        ];
    }
    return [
        {
            id: 'arbeit',
            label: '',
            items: [
                viewById('dashboard'),
                viewById('meine_kurse'),
                viewById('meine'),
                viewById('mitwirkung'),
                viewById('antrag')
            ].filter(Boolean)
        }
    ];
}

export function viewsForRole(role) {
    return navSectionsForRole(role).flatMap((s) => s.items || []);
}

export function normalizeRole(role) {
    const s = String(role || '').toLowerCase();
    if (s === 'koordinator' || s === 'trainingslehrer' || s === 'admin' || s === 'einreicher') return s;
    return 'einreicher';
}

export function createInitialState() {
    return {
        role: resolveRole(),
        view: 'dashboard',
        siteUrl: loadSavedSiteUrl(),
        listName: loadSetupField('listName') || LIST_TITLE_DEFAULT,
        listId: loadSetupField('listId') || '',
        defaultDauerMinuten: Number(loadSetupField('defaultDauerMinuten')) || DEFAULT_DAUER_MINUTEN,
        koordinatorEmails: loadKoordinatorEmails(),
        loading: false,
        error: '',
        softError: '',
        roleHint: '',
        roleSource: '',
        planerRoles: /** @type {string[]} */ ([]),
        planerRoleSources: /** @type {Record<string, string>} */ ({}),
        authRolePending: false,
        authSettled: false,
        accountEmail: '',
        accountName: '',
        items: [],
        stammdaten: { subjects: [], classes: [], teachers: [], students: [], faecher: [], klassen: [] },
        stammdatenLive: {
            ok: false,
            error: '',
            classCount: 0,
            teacherCount: 0,
            subjectCount: 0,
            missing: [],
            source: 'local'
        },
        filters: { status: '', fach: '', klasse: '', q: '' },
        form: emptyForm(),
        wizardStep: 0,
        editingItemId: null,
        detailId: null,
        calMode: 'week',
        calAnchorIso: '',
        ctx: null,
        localDemoOnly: false,
        demoRoleOverride: false,
        systemTab: 'site'
    };
}

export function emptyForm(partial) {
    return {
        antragId: '',
        titel: '',
        status: 'entwurf',
        fach: '',
        klasse: '',
        fachlehrerName: '',
        fachlehrerEmail: '',
        trainingslehrerName: '',
        trainingslehrerEmail: '',
        teilnehmende: [],
        teilnehmendeText: '',
        teilnehmendeEmails: '',
        anzahlTeilnehmende: 0,
        bemerkungen: '',
        antragstellerName: '',
        antragstellerEmail: '',
        antragstellerTyp: 'lehrer',
        termine: [],
        termineJson: '[]',
        termin1Start: '',
        termin1Ende: '',
        termin2Start: '',
        termin2Ende: '',
        termin3Start: '',
        termin3Ende: '',
        bemerkungKoordinator: '',
        bemerkungTL: '',
        ablehnungsgrund: '',
        nachforderungsText: '',
        kalenderStatus: 'offen',
        ...(partial || {})
    };
}

/**
 * @param {object} state
 * @param {number} index 1..3
 * @param {string} startLocal
 */
export function applyTerminStart(state, index, startLocal) {
    if (!state || !state.form) return;
    const keyS = 'termin' + index + 'Start';
    const keyE = 'termin' + index + 'Ende';
    state.form[keyS] = startLocal || '';
    if (startLocal) {
        state.form[keyE] = endFromStartAndDauer(startLocal, state.defaultDauerMinuten);
    } else {
        state.form[keyE] = '';
    }
    // Legacy-Helfer: Array aus 1..3 spiegeln
    const list = [];
    for (let i = 1; i <= 3; i++) {
        const s = state.form['termin' + i + 'Start'];
        const e = state.form['termin' + i + 'Ende'];
        if (s) list.push({ start: s, ende: e });
    }
    state.form.termine = list;
}

export function resolveRole(preferred) {
    const p = normalizeRole(preferred);
    if (preferred) return p;
    try {
        const s = normalizeRole(localStorage.getItem(ROLE_KEY) || '');
        return s;
    } catch {
        return 'einreicher';
    }
}

export function persistRole(role) {
    try {
        localStorage.setItem(ROLE_KEY, normalizeRole(role));
    } catch {
        /* ignore */
    }
}

export function loadSavedSiteUrl() {
    try {
        const local = String(localStorage.getItem(SITE_KEY) || '').trim();
        if (local) return local.replace(/\/$/, '');
    } catch {
        /* ignore */
    }
    try {
        return String(resolveSchoolToolSiteUrl(FK_SITE_KIND) || '')
            .trim()
            .replace(/\/$/, '');
    } catch {
        return '';
    }
}

export function persistSiteUrl(url) {
    try {
        localStorage.setItem(SITE_KEY, String(url || '').trim().replace(/\/$/, ''));
    } catch {
        /* ignore */
    }
}

export function loadSetupCfg() {
    try {
        return JSON.parse(localStorage.getItem(SETUP_KEY) || '{}') || {};
    } catch {
        return {};
    }
}

export function persistSetupCfg(cfg) {
    try {
        localStorage.setItem(SETUP_KEY, JSON.stringify(cfg || {}));
    } catch {
        /* ignore */
    }
}

function loadSetupField(key) {
    const cfg = loadSetupCfg();
    return cfg && cfg[key] != null ? cfg[key] : '';
}

export function loadKoordinatorEmails() {
    const cfg = loadSetupCfg();
    const raw = String(cfg.emailKoordinator || cfg.koordinatorEmails || '')
        .split(/[;,]+/)
        .map((s) => s.trim().toLowerCase())
        .filter((s) => s.includes('@'));
    return raw;
}

export function scopeFromState(state) {
    const role = normalizeRole(state.role);
    let scope = 'mine';
    if (state.view === 'inbox_koord') scope = 'inbox_koord';
    else if (state.view === 'inbox_tl') scope = 'inbox_tl';
    else if (state.view === 'meine') scope = 'mine_owned';
    else if (state.view === 'meine_kurse') scope = 'mine_lehrer';
    else if (state.view === 'mitwirkung') scope = 'mine_participant';
    else if (state.view === 'liste') scope = 'all';
    else if (state.view === 'dashboard') {
        if (role === 'koordinator' || role === 'admin') scope = 'all';
        else if (role === 'trainingslehrer') scope = 'mine_lehrer';
        else scope = 'mine';
    }
    return {
        scope,
        role,
        accountEmail: state.accountEmail,
        koordinatorEmails: state.koordinatorEmails || []
    };
}

export function filteredItems(state) {
    return filterItems(state.items || [], state.filters || {}, scopeFromState(state));
}

export function loadDemoItems() {
    try {
        const raw = localStorage.getItem(DEMO_KEY);
        if (!raw) return null;
        const arr = JSON.parse(raw);
        return Array.isArray(arr) ? arr : null;
    } catch {
        return null;
    }
}

export function saveDemoItems(items) {
    try {
        localStorage.setItem(DEMO_KEY, JSON.stringify(items || []));
    } catch {
        /* ignore */
    }
}

export function clearDemoItems() {
    try {
        localStorage.removeItem(DEMO_KEY);
    } catch {
        /* ignore */
    }
}

/**
 * @param {unknown} list
 * @param {'subject'|'class'|'teacher'} kind
 */
function normalizeCatalogRows(list, kind) {
    const out = [];
    const seen = new Set();
    (Array.isArray(list) ? list : []).forEach((row) => {
        if (row == null) return;
        if (typeof row === 'string') {
            const name = String(row).trim();
            if (!name || seen.has(name.toLowerCase())) return;
            seen.add(name.toLowerCase());
            if (kind === 'teacher') out.push({ code: name, name, email: '' });
            else out.push({ code: name, name });
            return;
        }
        if (kind === 'teacher') {
            const email = String(row.email || row.mail || row.upn || '')
                .trim()
                .toLowerCase();
            const name = String(row.name || row.displayName || row.code || email || '').trim();
            const code = String(row.code || email || name).trim();
            const key = email || code.toLowerCase();
            if (!key || seen.has(key)) return;
            seen.add(key);
            out.push({ code, name: name || email, email });
            return;
        }
        const code = String(row.code || row.name || row.label || '').trim();
        const name = String(row.name || row.label || row.code || '').trim();
        if (!code && !name) return;
        const key = (code || name).toLowerCase();
        if (seen.has(key)) return;
        seen.add(key);
        out.push({ code: code || name, name: name || code });
    });
    return out;
}

function deriveLabelLists(subjects, classes) {
    return {
        faecher: subjects.map((s) => s.name || s.code).filter(Boolean),
        klassen: classes.map((c) => c.name || c.code).filter(Boolean)
    };
}

/**
 * Stammdaten aus Tenant-Settings + optionalem Live-Cache.
 * @param {{ subjects?: unknown[], classes?: unknown[], teachers?: unknown[], students?: unknown[] }} [override]
 */
export function loadStammdaten(override) {
    let settings = null;
    try {
        if (typeof window !== 'undefined' && typeof window.ms365TenantSettingsLoad === 'function') {
            settings = window.ms365TenantSettingsLoad();
        }
    } catch {
        settings = null;
    }
    let cached = null;
    try {
        const raw = localStorage.getItem('ms365-live-school-stammdaten-v1');
        cached = raw ? JSON.parse(raw) : null;
    } catch {
        cached = null;
    }

    const pickCatalog = (...candidates) => {
        for (let i = 0; i < candidates.length; i++) {
            const rows = candidates[i];
            if (Array.isArray(rows) && rows.length) return rows;
        }
        for (let i = 0; i < candidates.length; i++) {
            if (Array.isArray(candidates[i])) return candidates[i];
        }
        return [];
    };

    // Leeres Override-Array darf Tenant/Cache nicht auswischen (häufig nach SPO-Miss).
    const subjects = normalizeCatalogRows(
        pickCatalog(
            override && override.subjects,
            settings && settings.subjects,
            cached && (cached.subjects || cached.faecher)
        ),
        'subject'
    );
    const classes = normalizeCatalogRows(
        pickCatalog(
            override && override.classes,
            settings && settings.classes,
            cached && (cached.classes || cached.klassen)
        ),
        'class'
    );
    const teachers = normalizeCatalogRows(
        pickCatalog(
            override && override.teachers,
            settings && settings.teachers,
            cached && (cached.teachers || cached.lehrer)
        ),
        'teacher'
    ).filter((t) => t.email);
    const students = normalizeCatalogRows(
        pickCatalog(override && override.students, settings && settings.students, cached && cached.students),
        'class'
    );
    const labels = deriveLabelLists(subjects, classes);
    return {
        subjects,
        classes,
        teachers,
        students,
        faecher: labels.faecher,
        klassen: labels.klassen
    };
}

/**
 * @param {object} stam
 */
export function stammdatenHealth(stam) {
    const s = stam || {};
    const subjectCount = (s.subjects || []).length || (s.faecher || []).length;
    const classCount = (s.classes || []).length || (s.klassen || []).length;
    const teacherCount = (s.teachers || []).filter((t) => t && t.email).length;
    const missing = [];
    if (!subjectCount) missing.push('Fächer');
    if (!classCount) missing.push('Klassen');
    if (!teacherCount) missing.push('Lehrer:innen');
    return {
        subjectCount,
        classCount,
        teacherCount,
        missing,
        ok: missing.length === 0
    };
}

/**
 * Formular-Teilnehmende ↔ Textfelder für SharePoint.
 * @param {object} form
 */
export function syncTeilnehmendeFields(form) {
    if (!form) return form;
    const list = Array.isArray(form.teilnehmende) ? form.teilnehmende : [];
    const cleaned = [];
    const seen = new Set();
    list.forEach((row) => {
        const email = String((row && row.email) || '')
            .trim()
            .toLowerCase();
        const name = String((row && row.name) || '').trim();
        if (!email.includes('@') || seen.has(email)) return;
        seen.add(email);
        cleaned.push({ name: name || email, email });
    });
    form.teilnehmende = cleaned;
    form.teilnehmendeEmails = cleaned.map((x) => x.email).join(';');
    form.teilnehmendeText = cleaned.map((x) => x.name || x.email).join('\n');
    form.anzahlTeilnehmende = cleaned.length;
    return form;
}

/**
 * @param {object} form
 * @returns {{ name: string, email: string }[]}
 */
export function teilnehmendeFromForm(form) {
    if (form && Array.isArray(form.teilnehmende) && form.teilnehmende.length) {
        return form.teilnehmende
            .map((x) => ({
                name: String((x && x.name) || '').trim(),
                email: String((x && x.email) || '')
                    .trim()
                    .toLowerCase()
            }))
            .filter((x) => x.email.includes('@'));
    }
    const emails = String((form && form.teilnehmendeEmails) || '')
        .split(/[;\n,]+/)
        .map((s) => s.trim().toLowerCase())
        .filter((s) => s.includes('@'));
    const names = String((form && form.teilnehmendeText) || '')
        .split(/[\n;]+/)
        .map((s) => s.trim())
        .filter(Boolean);
    return emails.map((email, i) => ({ name: names[i] || email, email }));
}

export { SETUP_KEY, SITE_KEY, DEMO_KEY, ROLE_KEY };

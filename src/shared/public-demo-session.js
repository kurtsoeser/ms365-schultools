/**
 * Öffentliche Demo auf demo.ms365.schule: Sitzung ohne Microsoft-Anmeldung.
 * Die echte App bleibt unverändert, solange diese Sitzung nicht aktiv ist.
 * app.ms365.schule aktiviert die Sitzung nie.
 */

import {
    DEMO_EMAIL_DOMAIN,
    DEMO_SCHOOL_NAME,
    PROFILES,
    createDemoData,
    normalizeProfile,
    personasForProfile
} from '../demo/demo-data.js';

export const PUBLIC_DEMO_SESSION_KEY = 'ms365-public-demo-session-v1';
export const PUBLIC_DEMO_ROLES = ['lehrkraft', 'direktion', 'schueler', 'verwaltung', 'it'];

const PRODUCTION_HOSTS = new Set(['app.ms365.schule', 'ms365.schule', 'www.ms365.schule']);

const IT_PERSON = {
    id: 'it',
    label: 'Schul-IT',
    name: 'IT Demo',
    detail: 'Schul-IT der MS365 Demo Schule',
    email: `it.demo@${DEMO_EMAIL_DOMAIN}`
};

function currentHostname() {
    try {
        return String((typeof location !== 'undefined' && location.hostname) || '')
            .trim()
            .toLowerCase();
    } catch {
        return '';
    }
}

function sessionStore() {
    try {
        return typeof sessionStorage !== 'undefined' ? sessionStorage : null;
    } catch {
        return null;
    }
}

export function isPublicDemoProductionHost(hostname = currentHostname()) {
    return PRODUCTION_HOSTS.has(String(hostname || '').trim().toLowerCase());
}

export function isPublicDemoHost(hostname = currentHostname()) {
    return String(hostname || '').trim().toLowerCase() === 'demo.ms365.schule';
}

export function isPublicDemoLocalHost(hostname = currentHostname()) {
    const host = String(hostname || '').trim().toLowerCase();
    return host === 'localhost' || host === '127.0.0.1' || host === '::1' || host.endsWith('.localhost');
}

export function normalizePublicDemoRole(role) {
    const value = String(role || '').trim().toLowerCase();
    return PUBLIC_DEMO_ROLES.includes(value) ? value : '';
}

/**
 * @param {Storage|{getItem:Function}|null} [store]
 */
export function readPublicDemoSession(store = sessionStore()) {
    try {
        if (!store) return null;
        const raw = store.getItem(PUBLIC_DEMO_SESSION_KEY);
        if (!raw) return null;
        const data = JSON.parse(raw);
        const role = normalizePublicDemoRole(data && data.role);
        if (!role) return null;
        return {
            role,
            profile: normalizeProfile(data && data.profile),
            startedAt: Number(data && data.startedAt) || 0
        };
    } catch {
        return null;
    }
}

export function isPublicDemoActive(opts = {}) {
    const hostname = opts.hostname != null ? opts.hostname : currentHostname();
    if (isPublicDemoProductionHost(hostname)) return false;
    const session = opts.session !== undefined ? opts.session : readPublicDemoSession(opts.store);
    if (!session) return false;
    return isPublicDemoHost(hostname) || isPublicDemoLocalHost(hostname);
}

export function publicDemoPerson(session = readPublicDemoSession()) {
    if (!session) return null;
    if (session.role === 'it') return { ...IT_PERSON };
    const personas = personasForProfile(session.profile);
    return personas[session.role] || null;
}

export function publicDemoMsalAccount(session = readPublicDemoSession()) {
    const person = publicDemoPerson(session);
    if (!person) return null;
    return {
        username: person.email,
        name: person.name,
        localAccountId: 'public-demo-' + session.role,
        homeAccountId: 'public-demo-' + session.role,
        tenantId: 'public-demo',
        idTokenClaims: {
            oid: 'public-demo-' + session.role,
            preferred_username: person.email,
            tid: 'public-demo'
        }
    };
}

export function publicDemoPortalPersona(role) {
    const value = normalizePublicDemoRole(role);
    if (value === 'it') return 'it';
    if (value === 'schueler') return 'schueler';
    return 'lehrer';
}

export function publicDemoPlannerRoles(session = readPublicDemoSession()) {
    const role = session && session.role;
    if (role === 'schueler') {
        return { schularbeiten: ['schueler'], freistellung: ['schueler'], lfr: '' };
    }
    if (role === 'direktion' || role === 'it') {
        return { schularbeiten: ['admin'], freistellung: ['direktion'], lfr: 'direktion' };
    }
    if (role === 'lehrkraft') {
        return { schularbeiten: ['lehrer'], freistellung: ['kv'], lfr: 'lehrer' };
    }
    return { schularbeiten: ['lehrer'], freistellung: [], lfr: 'lehrer' };
}

export function publicDemoIdentitySignals(session = readPublicDemoSession()) {
    const person = publicDemoPerson(session);
    if (!session || !person) return null;
    const klasse = person.className || '';
    const stammdaten = {
        teacher: false,
        student: false,
        studentClass: '',
        kvClasses: [],
        schulleitung: false,
        verwaltung: false,
        classes: klasse ? [klasse] : []
    };
    if (session.role === 'lehrkraft') {
        stammdaten.teacher = true;
        stammdaten.kvClasses = klasse ? [klasse] : [];
    } else if (session.role === 'direktion') {
        stammdaten.teacher = true;
        stammdaten.schulleitung = true;
    } else if (session.role === 'verwaltung') {
        stammdaten.verwaltung = true;
    } else if (session.role === 'schueler') {
        stammdaten.student = true;
        stammdaten.studentClass = klasse;
    }
    return {
        user: { email: person.email, name: person.name, oid: 'public-demo-' + session.role },
        loggedIn: true,
        designatedIt: session.role === 'it',
        stammdaten
    };
}

export function publicDemoChooserHref(pathname) {
    let path = pathname;
    if (path == null) {
        try {
            path = String((typeof location !== 'undefined' && location.pathname) || '');
        } catch {
            path = '';
        }
    }
    return /\/tools\//i.test(String(path || '')) ? '../demo.html' : 'demo.html';
}

export function publicDemoAppHref(pathname) {
    let path = pathname;
    if (path == null) {
        try {
            path = String((typeof location !== 'undefined' && location.pathname) || '');
        } catch {
            path = '';
        }
    }
    return /\/tools\//i.test(String(path || '')) ? '../index.html' : 'index.html';
}

function teacherCode(name, index) {
    const letters = String(name || '')
        .replace(/[^A-Za-zÄÖÜäöüß]/g, '')
        .slice(0, 2)
        .toUpperCase();
    return (letters || 'LK') + String(index + 1);
}

export function buildPublicDemoAppData(session = readPublicDemoSession(), now = new Date()) {
    const profile = normalizeProfile(session && session.profile);
    const data = createDemoData(now, profile);
    const info = PROFILES[profile];
    const teachers = [
        data.personas.direktion,
        data.personas.lehrkraft,
        { name: 'Mag. Julia Mayer', email: `julia.mayer@${DEMO_EMAIL_DOMAIN}` },
        { name: 'Mag. Petra Novak', email: `petra.novak@${DEMO_EMAIL_DOMAIN}` },
        { name: 'Mag. David Lang', email: `david.lang@${DEMO_EMAIL_DOMAIN}` },
        { name: 'Mag. Markus Feldner', email: `markus.feldner@${DEMO_EMAIL_DOMAIN}` }
    ].map((person, index) => ({
        code: teacherCode(person.name, index),
        name: person.name,
        email: person.email
    }));
    const kvByClass = {
        [data.personas.lehrkraft.className]: data.personas.lehrkraft,
        [profile === 'ahs' ? '3C' : '3BHK']: { name: 'Mag. Julia Mayer', email: `julia.mayer@${DEMO_EMAIL_DOMAIN}` },
        [profile === 'ahs' ? '8B' : '5BHK']: { name: 'Mag. Petra Novak', email: `petra.novak@${DEMO_EMAIL_DOMAIN}` }
    };
    const year = data.meta.schoolYear;
    const students = [
        data.personas.schueler,
        { name: 'Jonas Gruber', email: `jonas.gruber@${DEMO_EMAIL_DOMAIN}`, className: data.personas.schueler.className },
        { name: 'Mia Aigner', email: `mia.aigner@${DEMO_EMAIL_DOMAIN}`, className: info.maturaClasses[1] },
        { name: 'Paul Hofer', email: `paul.hofer@${DEMO_EMAIL_DOMAIN}`, className: profile === 'ahs' ? '3C' : '3BHK' }
    ].map((student, index) => ({
        name: student.name,
        email: student.email,
        klasse: student.className,
        code: 'DEM' + String(index + 1)
    }));

    return {
        version: 4,
        core: {
            schoolName: DEMO_SCHOOL_NAME,
            domain: DEMO_EMAIL_DOMAIN,
            verifiedEmailDomains: [DEMO_EMAIL_DOMAIN],
            subjects: [
                { code: 'D', name: 'Deutsch' },
                { code: 'M', name: 'Mathematik' },
                { code: 'E', name: 'Englisch' },
                { code: 'INF', name: profile === 'ahs' ? 'Physik' : 'Wirtschaftsinformatik' }
            ],
            arges: [
                { code: 'ARGE-M', name: 'ARGE Mathematik', subjectCodes: ['M'] },
                { code: 'ARGE-D', name: 'ARGE Deutsch', subjectCodes: ['D'] }
            ],
            teachers,
            administration: [
                { name: data.personas.direktion.name, email: data.personas.direktion.email, role: 'Direktion' },
                { name: data.personas.verwaltung.name, email: data.personas.verwaltung.email, role: 'Verwaltung' }
            ],
            admin: [
                { name: data.personas.direktion.name, email: data.personas.direktion.email, role: 'Direktion' },
                { name: IT_PERSON.name, email: IT_PERSON.email, role: 'IT' }
            ],
            adminRoles: [],
            verwaltungAudienceGroups: [],
            adminAudienceMemberships: [],
            sgaMode: 'group',
            sga: [
                { role: 'Lehrer', name: data.personas.lehrkraft.name, email: data.personas.lehrkraft.email },
                { role: 'Schueler', name: data.personas.schueler.name, email: data.personas.schueler.email }
            ],
            classTeams: []
        },
        years: {
            current: year,
            byLabel: {
                [year]: {
                    classes: info.classes.map((code) => {
                        const kv = kvByClass[code] || {
                        name: 'Mag. David Lang',
                        email: `david.lang@${DEMO_EMAIL_DOMAIN}`
                    };
                        return { code, name: code, headEmail: kv.email, headName: kv.name };
                    }),
                    students,
                    guardians: [],
                    studentCouncil: [],
                    parentLists: [],
                    unterrichtsbelegung: { updatedAt: '', yearPrefix: '', rows: [] },
                    classChats: null
                }
            }
        },
        structure: { rows: [], memberships: {}, settings: {} },
        tenant: { cache: { rows: [], users: [], loadedAt: '' } },
        match: { links: {} },
        setup: {
            wizardStep: 4,
            completedSteps: [1, 2, 3, 4],
            finishedAt: now.toISOString(),
            lastVisitedAt: now.toISOString(),
            portalReleasedAt: now.toISOString(),
            schoolName: DEMO_SCHOOL_NAME,
            domain: DEMO_EMAIL_DOMAIN,
            schoolCode: '000000',
            intranetSiteUrl: '',
            schoolProfile: {
                schoolCode: '000000',
                standort: 'Demo',
                street: 'Demoweg 1',
                postalCode: '1010',
                city: 'Wien',
                country: 'Österreich',
                phone: '',
                email: data.personas.verwaltung.email,
                website: 'https://demo.ms365.schule/',
                direktion: data.personas.direktion.name,
                direktionEmail: data.personas.direktion.email,
                schuladministration: data.personas.verwaltung.name,
                schuladministrationEmail: data.personas.verwaltung.email,
                itM365Admin: IT_PERSON.name,
                itM365AdminEmail: IT_PERSON.email
            }
        }
    };
}

function lfrKategorie(reason) {
    const text = String(reason || '').toLowerCase();
    if (text.includes('fortbildung')) return 'Fortbildung';
    if (text.includes('arzt')) return 'Arzttermin';
    if (text.includes('sport') || text.includes('begleitung')) return 'Dienstfreistellung';
    return 'Sonstiges';
}

export function buildPublicDemoLfrItems(session = readPublicDemoSession(), now = new Date()) {
    const data = createDemoData(now, session && session.profile);
    return data.freistellungen
        .filter((item) => item.typ !== 'schueler')
        .map((item, index) => ({
            itemId: 'public-demo-lfr-' + (index + 1),
            antragId: item.id,
            titel: item.reason,
            beginn: item.from + 'T08:00',
            ende: item.to + 'T16:00',
            status: item.status === 'genehmigt' ? 'Genehmigt' : 'Ausstehend',
            kategorie: lfrKategorie(item.reason),
            beschreibung: item.vertretung ? 'Vertretung: ' + item.vertretung : '',
            lehrerName: item.person,
            lehrerEmail: item.email,
            genehmigtVon: item.status === 'genehmigt' ? data.personas.direktion.name : '',
            genehmigtAm: item.status === 'genehmigt' ? item.from : ''
        }));
}

export function buildPublicDemoEinsammlerState(session = readPublicDemoSession(), now = new Date()) {
    const person = publicDemoPerson(session) || personasForProfile('bhs').lehrkraft;
    const data = createDemoData(now, session && session.profile);
    const einsammler = [];
    const antworten = [];
    data.einsammler.forEach((item, index) => {
        const id = 'public-demo-ein-' + (index + 1);
        einsammler.push({
            id,
            titel: item.title,
            modus: 'einwilligung',
            typ: 'sonstiges',
            textInhalt: item.title + ' – fiktiver Demo-Vorgang der MS365 Demo Schule.',
            klasseCodes: item.className,
            faelligAm: item.deadline,
            status: item.status === 'abgeschlossen' ? 'geschlossen' : 'aktiv',
            erstellerEmail: person.email,
            erstellerName: person.name,
            quelle: 'demo',
            seedTag: 'public-demo-einsammler'
        });
        const done = Math.max(0, Number(item.done) || 0);
        const total = Math.max(done, Number(item.total) || done);
        for (let i = 0; i < total; i += 1) {
            antworten.push({
                id: id + '-ant-' + (i + 1),
                einsammlerId: id,
                schuelerName: 'Demo Schüler:in ' + (i + 1),
                klasseCode: item.className,
                elternEmail: '',
                status: i < done ? 'zugestimmt' : 'offen',
                antwortAm: i < done ? now.toISOString() : '',
                kommentar: '',
                quelle: 'demo',
                seedTag: 'public-demo-einsammler'
            });
        }
    });
    return { einsammler, antworten, localDemoOnly: true };
}

export function buildPublicDemoTermine(session = readPublicDemoSession(), now = new Date()) {
    const data = createDemoData(now, session && session.profile);
    return data.termine.map((item) => {
        const start = item.date + 'T' + (item.time || '08:00') + ':00';
        const endDate = new Date(start);
        endDate.setHours(endDate.getHours() + 1);
        return {
            id: item.id,
            title: item.title,
            start,
            end: endDate.toISOString(),
            allDay: false,
            ort: item.className,
            beschreibung: 'Fiktiver Termin der MS365 Demo Schule.',
            sichtbarkeit: 'intern',
            terminTyp: 'konferenz',
            zielgruppe: item.className,
            syncStatus: 'lokal'
        };
    });
}

function writeLocal(key, value) {
    try {
        localStorage.setItem(key, value);
    } catch {
        /* ignore */
    }
}

export function seedPublicDemoBrowserState(session = readPublicDemoSession(), now = new Date()) {
    if (!session || typeof localStorage === 'undefined') return;
    const shell = session.role === 'it' ? 'full' : session.role === 'schueler' ? 'schueler' : 'portal';
    writeLocal('ms365-schooltool-data-v2', JSON.stringify(buildPublicDemoAppData(session, now)));
    writeLocal('ms365-theme-v1', 'light');
    writeLocal('ms365-brand-v1', 'teal');
    writeLocal('ms365-onboarding-welcome-v1', 'seen');
    writeLocal('ms365-dashboard-setup-dismissed-v1', '1');
    writeLocal('ms365-lehrer-welcome-v1', 'seen');
    writeLocal('ms365-it-first-run-chip-dismiss-v1', '1');
    writeLocal('ms365-lehrer-first-run-chip-dismiss-v1', '1');
    writeLocal('ms365-dashboard-it-preview-v1', shell);
    writeLocal('ms365-dashboard-it-preview-v1:public-demo', shell);
    writeLocal('ms365-lfr-demo-items-v1', JSON.stringify(buildPublicDemoLfrItems(session, now)));
    writeLocal('ms365-einsammler-v1', JSON.stringify(buildPublicDemoEinsammlerState(session, now)));
    try {
        sessionStorage.setItem('ms365-access-granted-v1', '1');
        sessionStorage.removeItem('ms365-dashboard-persona-cache-v2');
        sessionStorage.removeItem('ms365-identity-cache-v1');
        if (session.role === 'it') sessionStorage.setItem('ms365-it-workspace-v1', '1');
        else sessionStorage.removeItem('ms365-it-workspace-v1');
    } catch {
        /* ignore */
    }
}

export function startPublicDemoSession(role, profile, store = sessionStore()) {
    const nextRole = normalizePublicDemoRole(role);
    if (!nextRole || !store) return null;
    const session = {
        role: nextRole,
        profile: normalizeProfile(profile),
        startedAt: Date.now()
    };
    store.setItem(PUBLIC_DEMO_SESSION_KEY, JSON.stringify(session));
    seedPublicDemoBrowserState(session);
    return session;
}

export function clearPublicDemoSession(store = sessionStore()) {
    try {
        if (store) store.removeItem(PUBLIC_DEMO_SESSION_KEY);
    } catch {
        /* ignore */
    }
}

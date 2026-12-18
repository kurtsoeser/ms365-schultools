// Öffentliche Demo: fiktive MS365 Demo Schule, synthetische Daten, lokal im Browser.
// Keine Microsoft-Anbindung, keine echten Personen, Klassen oder E-Mail-Adressen.
// Alle Datumsangaben werden relativ zum Besuchstag erzeugt, damit die Demo nie veraltet.

export const DEMO_SCHOOL_NAME = 'MS365 Demo Schule';
export const DEMO_EMAIL_DOMAIN = 'ms365-demo-schule.example';
export const DEMO_FICTION_NOTICE = 'Fiktive MS365 Demo Schule – alle Namen, Klassen und E-Mail-Adressen sind erfunden.';

export const PROFILES = {
    bhs: {
        id: 'bhs',
        label: 'BHS/HAK',
        schoolType: 'Berufsbildende höhere Schule / Handelsakademie',
        classLogic: '1AHK bis 5D beziehungsweise 1AHK, 2BHK, 3AHK, 4AHK, 5AHK und 5BHK',
        maturaClasses: ['5AHK', '5BHK'],
        classes: ['1AHK', '1BHK', '2AHK', '2BHK', '3AHK', '3BHK', '4AHK', '4BHK', '5AHK', '5BHK', '5CHK', '5DHK'],
        students: 812,
        teachers: 86,
        classCount: 34
    },
    ahs: {
        id: 'ahs',
        label: 'AHS/Gymnasium',
        schoolType: 'Allgemeinbildende höhere Schule / Gymnasium',
        classLogic: '1A bis 8D beziehungsweise 1A, 2B, 3C, 4A, 5B, 6A, 7C, 8A und 8B',
        maturaClasses: ['8A', '8B'],
        classes: ['1A', '1B', '2A', '2B', '3A', '3C', '4A', '4B', '5A', '5B', '6A', '6B', '7A', '7C', '8A', '8B', '8C', '8D'],
        students: 768,
        teachers: 74,
        classCount: 32
    }
};

export function normalizeProfile(profile) {
    return PROFILES[profile] ? profile : 'bhs';
}

const REQUIRED_ARRAYS = ['freistellungen', 'aktivitaeten', 'projekttage', 'kursteams', 'termine', 'elternbriefe', 'einsammler', 'krankmeldungen', 'schularbeiten', 'aufgaben'];
const ISO_DAY_RE = /^\d{4}-\d{2}-\d{2}$/;

function cleanText(value, fallback = '', maxLength = 160) {
    const text = [...String(value ?? '')].map((char) => (char.codePointAt(0) < 32 || char.codePointAt(0) === 127 ? ' ' : char)).join('').trim().slice(0, maxLength);
    return text || fallback;
}

function cleanDay(value, fallback) {
    return ISO_DAY_RE.test(String(value || '')) && !Number.isNaN(Date.parse(`${value}T12:00:00`)) ? value : fallback;
}

function cleanCount(value, fallback, min = 0, max = 500) {
    const number = Number(value);
    return Number.isFinite(number) ? Math.min(max, Math.max(min, Math.round(number))) : fallback;
}

/** Prüft gespeicherten Demo-Zustand, damit alte oder kaputte Browserdaten die Demo nicht brechen. */
export function isUsableDemoState(state, profile = 'bhs', now = new Date()) {
    const profileId = normalizeProfile(profile);
    if (!state || typeof state !== 'object' || Array.isArray(state)) return false;
    if (state.meta?.profile !== profileId || state.meta?.generatedFor !== isoDay(now)) return false;
    if (!Array.isArray(state.meta.classNames) || !Array.isArray(state.meta.maturaClasses)) return false;
    if (!state.elternsprechtag || !Array.isArray(state.elternsprechtag.slots)) return false;
    if (!state.matura || !Array.isArray(state.matura.registrations)) return false;
    if (!state.wahl || !Array.isArray(state.wahl.candidates)) return false;
    if (!state.itVorschau || state.itVorschau.nurMockup !== true) return false;
    return REQUIRED_ARRAYS.every((key) => Array.isArray(state[key]));
}

function email(localPart) {
    return `${localPart}@${DEMO_EMAIL_DOMAIN}`;
}

const PEOPLE = {
    bhs: {
        direktion: { name: 'Mag. Anna Berger', detail: 'Direktorin der MS365 Demo Schule (BHS/HAK)', email: email('anna.berger') },
        lehrkraft: { name: 'Mag. Thomas Huber', detail: 'Mathematik und Wirtschaftsinformatik, Klassenvorstand 5AHK', email: email('thomas.huber'), className: '5AHK' },
        schueler: { name: 'Lena Steiner', detail: '5AHK, Maturajahrgang', email: email('lena.steiner'), className: '5AHK' },
        verwaltung: { name: 'Sabine Wagner', detail: 'Sekretariat und Schulverwaltung', email: email('sabine.wagner') }
    },
    ahs: {
        direktion: { name: 'Mag. Anna Berger', detail: 'Direktorin der MS365 Demo Schule (AHS/Gymnasium)', email: email('anna.berger') },
        lehrkraft: { name: 'Mag. Thomas Huber', detail: 'Mathematik und Physik, Klassenvorstand 8A', email: email('thomas.huber'), className: '8A' },
        schueler: { name: 'Lena Steiner', detail: '8A, Maturajahrgang', email: email('lena.steiner'), className: '8A' },
        verwaltung: { name: 'Sabine Wagner', detail: 'Sekretariat und Schulverwaltung', email: email('sabine.wagner') }
    }
};

export function personasForProfile(profile = 'bhs') {
    const p = normalizeProfile(profile);
    return {
        direktion: { id: 'direktion', label: 'Direktion', ...PEOPLE[p].direktion },
        lehrkraft: { id: 'lehrkraft', label: 'Lehrkraft / Klassenvorstand', ...PEOPLE[p].lehrkraft },
        schueler: { id: 'schueler', label: 'Schüler:in', ...PEOPLE[p].schueler },
        verwaltung: { id: 'verwaltung', label: 'Verwaltung', ...PEOPLE[p].verwaltung }
    };
}

// Rückwärtskompatibel: Standardprofil ist BHS/HAK.
export const PERSONAS = personasForProfile('bhs');

export function addDays(date, days) {
    const d = new Date(date);
    d.setDate(d.getDate() + days);
    return d;
}

export function isoDay(date) {
    const d = new Date(date);
    const pad = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

/** Österreichisches Schuljahr beginnt im September. */
export function schoolYearStartYear(now = new Date()) {
    return now.getMonth() >= 8 ? now.getFullYear() : now.getFullYear() - 1;
}

/** Matura findet im Frühjahr statt; ab Juli ist der nächste Jahrgang dran. */
export function maturaYear(now = new Date()) {
    return now.getMonth() >= 6 ? now.getFullYear() + 1 : now.getFullYear();
}

function profileContent(profile) {
    if (profile === 'ahs') {
        return {
            maturaClassA: '8A',
            maturaClassB: '8B',
            middleClass: '3C',
            upperClass: '7C',
            lowerClass: '2B',
            activityClass: '6A',
            projectClass: '5B',
            subjectsA: 'Mathematik, Deutsch, Englisch, Biologie',
            subjectsB: 'Mathematik, Englisch, Physik',
            subjectsC: 'Deutsch, Englisch, Geschichte',
            subjectsD: 'Mathematik, Deutsch, Latein',
            freistellungReason: 'Fortbildung: KI im Mathematikunterricht',
            activityTitle: 'Exkursion: Naturhistorisches Museum Wien',
            activity2Title: 'Workshop: Wissenschaftliches Arbeiten und VWA',
            projectTitles: ['Robotik und Naturwissenschaften', 'Nachhaltige Schulstadt', 'Podcast-Werkstatt'],
            teamA: 'Mathematik',
            teamB: 'Deutsch',
            teamC: 'Biologie',
            arge: [['Mathematik','Mag. Thomas Huber',12],['Deutsch','Mag. Julia Mayer',10],['Englisch','Mag. Petra Novak',11],['Biologie','Mag. David Lang',7],['Physik','Mag. Thomas Huber',6],['Latein','Mag. Petra Novak',4]],
            examSubjects: ['Mathematik','Deutsch','Englisch','Biologie'],
            letterTitle: 'Elternbrief: Elternsprechtag und VWA-Termine',
            collectorTitle: 'Einwilligung: Foto- und Videoaufnahmen Schulveranstaltungen'
        };
    }
    return {
        maturaClassA: '5AHK',
        maturaClassB: '5BHK',
        middleClass: '3BHK',
        upperClass: '4AHK',
        lowerClass: '2BHK',
        activityClass: '4AHK',
        projectClass: '3AHK',
        subjectsA: 'Mathematik, Deutsch, Englisch, BWL',
        subjectsB: 'Mathematik, Englisch, Wirtschaftsinformatik',
        subjectsC: 'Deutsch, Englisch, Rechnungswesen',
        subjectsD: 'Mathematik, Deutsch, Unternehmensrechnung',
        freistellungReason: 'Fortbildung: KI im Mathematik- und BWL-Unterricht',
        activityTitle: 'Exkursion: Technikmuseum Wien',
        activity2Title: 'Workshop: Bewerbungstraining und Übungsfirma',
        projectTitles: ['Robotik und Automatisierung', 'Nachhaltige Schulstadt', 'Podcast-Werkstatt'],
        teamA: 'Mathematik',
        teamB: 'Deutsch',
        teamC: 'BWL',
        arge: [['Mathematik','Mag. Thomas Huber',11],['Deutsch','Mag. Julia Mayer',9],['Englisch','Mag. Petra Novak',10],['BWL','Mag. David Lang',12],['Rechnungswesen','Mag. Petra Novak',8],['Wirtschaftsinformatik','Mag. Thomas Huber',7]],
        examSubjects: ['Mathematik','Deutsch','Englisch','BWL'],
        letterTitle: 'Elternbrief: Elternsprechtag und Übungsfirma',
        collectorTitle: 'Einwilligung: Foto- und Videoaufnahmen Schulveranstaltungen'
    };
}

export function createDemoData(now = new Date(), profile = 'bhs') {
    const profileId = normalizeProfile(profile);
    const profileInfo = PROFILES[profileId];
    const c = profileContent(profileId);
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const sj = schoolYearStartYear(today);
    const mj = maturaYear(today);
    const schoolYear = `${sj}/${String(sj + 1).slice(2)}`;
    const day = (offset) => isoDay(addDays(today, offset));

    return {
        meta: {
            schoolName: DEMO_SCHOOL_NAME,
            profile: profileId,
            profileLabel: profileInfo.label,
            schoolType: profileInfo.schoolType,
            classLogic: profileInfo.classLogic,
            fictionNotice: DEMO_FICTION_NOTICE,
            emailDomain: DEMO_EMAIL_DOMAIN,
            schoolYear,
            maturaYear: mj,
            generatedFor: isoDay(today),
            students: profileInfo.students,
            teachers: profileInfo.teachers,
            classes: profileInfo.classCount,
            classNames: [...profileInfo.classes],
            maturaClasses: [...profileInfo.maturaClasses]
        },
        personas: personasForProfile(profileId),
        kontakte: [
            { id: 'ko-1', name: 'Mag. Anna Berger', role: 'Direktion', email: email('anna.berger') },
            { id: 'ko-2', name: 'Mag. Thomas Huber', role: `Lehrkraft, Klassenvorstand ${c.maturaClassA}`, email: email('thomas.huber'), className: c.maturaClassA },
            { id: 'ko-3', name: 'Mag. Julia Mayer', role: `Lehrkraft, Klassenvorstand ${c.middleClass}`, email: email('julia.mayer'), className: c.middleClass },
            { id: 'ko-4', name: 'Lena Steiner', role: `Schüler:in ${c.maturaClassA}`, email: email('lena.steiner'), className: c.maturaClassA },
            { id: 'ko-5', name: 'Sabine Wagner', role: 'Verwaltung', email: email('sabine.wagner') }
        ],
        freistellungen: [
            { id: 'fr-1', person: 'Mag. Thomas Huber', email: email('thomas.huber'), className: c.maturaClassA, reason: c.freistellungReason, from: day(3), to: day(3), status: 'offen', vertretung: 'Mag. Julia Mayer' },
            { id: 'fr-2', person: 'Mag. Petra Novak', email: email('petra.novak'), className: c.middleClass, reason: 'Arzttermin', from: day(1), to: day(1), status: 'offen', vertretung: 'Mag. David Lang' },
            { id: 'fr-3', person: 'Mag. Markus Feldner', email: email('markus.feldner'), className: c.middleClass, reason: 'Begleitung Sportwoche', from: day(10), to: day(14), status: 'genehmigt', vertretung: `Team ${c.middleClass}` },
            { id: 'fr-4', person: 'Mag. Julia Mayer', email: email('julia.mayer'), className: c.middleClass, reason: 'Elternabend-Vorbereitung', from: day(-1), to: day(-1), status: 'genehmigt', vertretung: '—' },
            { id: 'fr-5', person: 'Lena Steiner', email: email('lena.steiner'), className: c.maturaClassA, reason: 'Schüler:innen-Freistellung: Arzttermin', from: day(2), to: day(2), status: 'offen', vertretung: 'Klassenvorstand prüft (1 Tag)', typ: 'schueler', klassenvorstand: 'Mag. Thomas Huber' },
            { id: 'fr-6', person: 'Jonas Gruber', email: email('jonas.gruber'), className: c.maturaClassA, reason: 'Schüler:innen-Freistellung: Familienangelegenheit', from: day(7), to: day(9), status: 'offen', vertretung: 'Klassenvorstand, danach Direktion (mehrtägig)', typ: 'schueler', klassenvorstand: 'Mag. Thomas Huber' },
            { id: 'fr-7', person: 'Mia Aigner', email: email('mia.aigner'), className: c.maturaClassB, reason: 'Schüler:innen-Freistellung: Arzttermin', from: day(2), to: day(2), status: 'offen', vertretung: 'Klassenvorstand prüft (1 Tag)', typ: 'schueler', klassenvorstand: 'Mag. Petra Novak' }
        ],
        elternsprechtag: {
            date: day(12),
            slots: [
                { id: 'es-1', time: '16:00', teacher: 'Mag. Thomas Huber', teacherEmail: email('thomas.huber'), className: c.maturaClassA, bookedBy: `Familie Steiner (${c.maturaClassA})`, status: 'gebucht' },
                { id: 'es-2', time: '16:15', teacher: 'Mag. Thomas Huber', teacherEmail: email('thomas.huber'), className: c.maturaClassA, bookedBy: '', status: 'frei' },
                { id: 'es-3', time: '16:30', teacher: 'Mag. Julia Mayer', teacherEmail: email('julia.mayer'), className: c.middleClass, bookedBy: `Familie Gruber (${c.middleClass})`, status: 'gebucht' },
                { id: 'es-4', time: '16:45', teacher: 'Mag. Julia Mayer', teacherEmail: email('julia.mayer'), className: c.middleClass, bookedBy: '', status: 'frei' },
                { id: 'es-5', time: '17:00', teacher: 'Mag. Petra Novak', teacherEmail: email('petra.novak'), className: c.maturaClassB, bookedBy: '', status: 'frei' },
                { id: 'es-6', time: '17:15', teacher: 'Mag. Petra Novak', teacherEmail: email('petra.novak'), className: c.maturaClassB, bookedBy: `Familie Aigner (${c.maturaClassB})`, status: 'gebucht' }
            ]
        },
        aktivitaeten: [
            { id: 'ak-1', title: c.activityTitle, className: c.middleClass, date: day(18), deadline: day(7), participants: 24, capacity: 30, status: 'Anmeldung offen' },
            { id: 'ak-2', title: c.activity2Title, className: c.activityClass, date: day(25), deadline: day(14), participants: 28, capacity: 28, status: 'ausgebucht' },
            { id: 'ak-4', title: 'Matura-Vorbereitung und Präsentationstraining', className: c.maturaClassA, date: day(16), deadline: day(6), participants: 22, capacity: 27, status: 'Anmeldung offen' },
            { id: 'ak-3', title: 'Schulball-Organisationsteam', className: 'alle Klassen', date: day(40), deadline: day(20), participants: 16, capacity: 25, status: 'Anmeldung offen' }
        ],
        projekttage: [
            { id: 'pt-1', title: c.projectTitles[0], teacher: 'Mag. David Lang', teacherEmail: email('david.lang'), className: c.projectClass, date: day(32), deadline: day(16), participants: 17, capacity: 20, enrolled: false },
            { id: 'pt-2', title: c.projectTitles[1], teacher: 'Mag. Julia Mayer', teacherEmail: email('julia.mayer'), className: c.middleClass, date: day(32), deadline: day(16), participants: 20, capacity: 20, enrolled: false },
            { id: 'pt-4', title: 'Matura-Projekt: Zukunft Schule', teacher: 'Mag. Thomas Huber', teacherEmail: email('thomas.huber'), className: c.maturaClassA, date: day(34), deadline: day(16), participants: 14, capacity: 20, enrolled: false },
            { id: 'pt-3', title: c.projectTitles[2], teacher: 'Mag. Petra Novak', teacherEmail: email('petra.novak'), className: c.upperClass, date: day(33), deadline: day(16), participants: 11, capacity: 16, enrolled: true }
        ],
        matura: {
            year: mj,
            classes: [...profileInfo.maturaClasses],
            deadline: day(45),
            registrations: [
                { id: 'ma-1', student: 'Lena Steiner', email: email('lena.steiner'), className: c.maturaClassA, subjects: c.subjectsA, status: 'eingereicht' },
                { id: 'ma-5', student: 'Sophie Wagner', email: email('sophie.wagner'), className: c.maturaClassA, subjects: 'Fächerwahl noch offen', status: 'Anmeldung fehlt' },
                { id: 'ma-2', student: 'Jonas Gruber', email: email('jonas.gruber'), className: c.maturaClassA, subjects: c.subjectsB, status: 'geprüft' },
                { id: 'ma-3', student: 'Mia Aigner', email: email('mia.aigner'), className: c.maturaClassB, subjects: c.subjectsC, status: 'eingereicht' },
                { id: 'ma-4', student: 'Paul Hofer', email: email('paul.hofer'), className: c.maturaClassB, subjects: c.subjectsD, status: 'Rückfrage offen' }
            ]
        },
        wahl: {
            title: `Schulsprecherwahl ${schoolYear}`,
            closes: day(5),
            voted: false,
            candidates: [
                { id: 'wa-1', name: 'Lena Steiner', email: email('lena.steiner'), className: c.maturaClassA, votes: 214 },
                { id: 'wa-2', name: 'Jonas Gruber', email: email('jonas.gruber'), className: c.maturaClassA, votes: 187 },
                { id: 'wa-3', name: 'Mia Aigner', email: email('mia.aigner'), className: c.maturaClassB, votes: 156 }
            ]
        },
        kursteams: [
            { id: 'kt-1', name: `${c.maturaClassA} ${c.teamA} ${schoolYear}`, className: c.maturaClassA, members: 27, owner: 'Mag. Thomas Huber', ownerEmail: email('thomas.huber') },
            { id: 'kt-2', name: `${c.middleClass} ${c.teamB} ${schoolYear}`, className: c.middleClass, members: 29, owner: 'Mag. Julia Mayer', ownerEmail: email('julia.mayer') },
            { id: 'kt-3', name: `${c.upperClass} ${c.teamC} ${schoolYear}`, className: c.upperClass, members: 26, owner: 'Mag. Petra Novak', ownerEmail: email('petra.novak') },
            { id: 'kt-4', name: `Kollegium ${DEMO_SCHOOL_NAME} (${profileInfo.label})`, className: 'alle Klassen', members: profileInfo.teachers, owner: 'Mag. Anna Berger', ownerEmail: email('anna.berger') }
        ],
        termine: [
            { id: 'te-1', title: 'Direktionsbesprechung', date: day(0), time: '09:00', className: 'Direktion', roles: ['direktion','verwaltung'] },
            { id: 'te-2', title: `Konferenz Maturajahrgang ${c.maturaClassA}/${c.maturaClassB}`, date: day(1), time: '14:00', className: c.maturaClassA, roles: ['direktion','lehrkraft','verwaltung'] },
            { id: 'te-3', title: 'Elternsprechtag Vorbereitung', date: day(4), time: '13:30', className: 'Kollegium', roles: ['direktion','lehrkraft','verwaltung'] }
        ],
        elternbriefe: [
            { id: 'eb-1', title: c.letterTitle, className: c.maturaClassA, sent: day(-2), deadline: day(5), recipients: 27, read: 21, status: 'Lesebestätigung läuft' },
            { id: 'eb-2', title: 'Elternbrief: Projekttage und Anmeldefristen', className: c.middleClass, sent: day(-4), deadline: day(3), recipients: 29, read: 29, status: 'alle gelesen' },
            { id: 'eb-3', title: 'Elternbrief: Schulball-Organisationsteam', className: 'alle Klassen', sent: day(-1), deadline: day(9), recipients: 120, read: 64, status: 'Lesebestätigung läuft' }
        ],
        einsammler: [
            { id: 'ei-1', title: c.collectorTitle, className: c.lowerClass, deadline: day(7), done: 19, total: 26, status: 'offen' },
            { id: 'ei-2', title: 'Bestätigung: Teilnahme Exkursion', className: c.middleClass, deadline: day(4), done: 24, total: 29, status: 'offen' },
            { id: 'ei-4', title: 'Bestätigung: Matura-Termine und Elterninformation', className: c.maturaClassA, deadline: day(6), done: 18, total: 27, status: 'offen' },
            { id: 'ei-3', title: 'Einwilligung: Schulwebsite und Jahresbericht', className: c.maturaClassB, deadline: day(-2), done: 25, total: 25, status: 'abgeschlossen' }
        ],
        krankmeldungen: [
            { id: 'km-1', student: 'Jonas Gruber', email: email('jonas.gruber'), className: c.maturaClassA, from: day(0), to: day(2), status: 'offen', channel: 'Demo-Formular' },
            { id: 'km-2', student: 'Mia Aigner', email: email('mia.aigner'), className: c.maturaClassB, from: day(-1), to: day(1), status: 'gesehen', channel: 'Demo-Formular' },
            { id: 'km-3', student: 'Paul Hofer', email: email('paul.hofer'), className: c.middleClass, from: day(0), to: day(0), status: 'offen', channel: 'Demo-Formular' }
        ],
        schularbeiten: [
            { id: 'sa-1', subject: c.examSubjects[0], className: c.maturaClassA, date: day(9), teacher: 'Mag. Thomas Huber' },
            { id: 'sa-2', subject: c.examSubjects[1], className: c.maturaClassA, date: day(9), teacher: 'Mag. Julia Mayer' },
            { id: 'sa-3', subject: c.examSubjects[2], className: c.middleClass, date: day(11), teacher: 'Mag. Petra Novak' },
            { id: 'sa-4', subject: c.examSubjects[3], className: c.upperClass, date: day(15), teacher: 'Mag. David Lang' }
        ],
        aufgaben: [
            { id: 'au-1', title: 'Offene Freistellungen entscheiden', role: 'direktion', assignee: 'Mag. Anna Berger', due: day(1), status: 'offen' },
            { id: 'au-2', title: `Matura-Anmeldungen ${c.maturaClassA} prüfen`, role: 'lehrkraft', assignee: 'Mag. Thomas Huber', due: day(3), status: 'offen' },
            { id: 'au-3', title: 'Projekttag-Anmeldung abschließen', role: 'schueler', assignee: 'Lena Steiner', due: day(4), status: 'offen' },
            { id: 'au-4', title: 'Krankmeldungen und Elternbrief-Lesestatus kontrollieren', role: 'verwaltung', assignee: 'Sabine Wagner', due: day(0), status: 'offen' },
            { id: 'au-5', title: 'Elternsprechtag-Räume bestätigen', role: 'verwaltung', assignee: 'Sabine Wagner', due: day(6), status: 'erledigt' }
        ],
        itVorschau: {
            nurMockup: true,
            gruppen: [
                ...profileInfo.classes.slice(0, 6).map((className, i) => ({ id: `gr-kl-${i + 1}`, name: `Klasse ${className}`, kind: 'Klassengruppe', className, members: 24 + i, owner: i % 2 ? 'Mag. Julia Mayer' : 'Mag. Thomas Huber', status: 'aktiv', lastActivity: day(-i) })),
                { id: 'gr-1', name: `Kollegium ${DEMO_SCHOOL_NAME}`, kind: 'Sammelgruppe', className: 'alle Klassen', members: profileInfo.teachers, owner: 'Mag. Anna Berger', status: 'aktiv', lastActivity: day(0) },
                { id: 'gr-2', name: `Maturajahrgang ${mj}`, kind: 'Sammelgruppe', className: `${c.maturaClassA}/${c.maturaClassB}`, members: 54, owner: 'Mag. Thomas Huber', status: 'aktiv', lastActivity: day(-1) },
                { id: 'gr-3', name: `${c.maturaClassA} ${c.teamA} ${schoolYear}`, kind: 'Kursteam', className: c.maturaClassA, members: 27, owner: 'Mag. Thomas Huber', status: 'aktiv', lastActivity: day(0) },
                { id: 'gr-4', name: `ARGE ${c.arge[0][0]}`, kind: 'ARGE/Fachgruppe', className: 'alle Klassen', members: c.arge[0][2], owner: c.arge[0][1], status: 'aktiv', lastActivity: day(-2) },
                { id: 'gr-5', name: `Klassenchat ${c.middleClass}`, kind: 'Klassenchat', className: c.middleClass, members: 30, owner: 'Mag. Julia Mayer', status: 'moderiert', lastActivity: day(0) }
            ],
            user: [
                { id: 'us-1', group: 'Lehrkräfte', count: profileInfo.teachers, detail: 'Demo-Kennzahl, Rollen: Lehrkraft und Klassenvorstand', status: 'aktiv' },
                { id: 'us-2', group: 'Schüler:innen', count: profileInfo.students, detail: `Demo-Kennzahl, Klassen ${profileInfo.classLogic}`, status: 'aktiv' },
                { id: 'us-3', group: 'Verwaltung', count: 6, detail: 'Demo-Kennzahl, Sekretariat und Schulverwaltung', status: 'aktiv' },
                { id: 'us-4', group: 'Gäste', count: 3, detail: 'Demo-Kennzahl, zeitlich begrenzt, Prüfung empfohlen', status: 'prüfen' },
                { id: 'us-5', group: 'Beispielkonto', count: 1, detail: email('demo.lehrkraft'), status: 'nur Demo' }
            ],
            arge: c.arge.map(([subject, lead, members], i) => ({ id: `arge-${i + 1}`, subject, lead, leadEmail: email(lead.replace('Mag. ', '').toLowerCase().replace(' ', '.')), members, team: `ARGE ${subject}`, folder: `ARGE/${subject}` })),
            klassenchats: profileInfo.classes.slice(0, 8).map((className, i) => ({ id: `chat-${i + 1}`, className, name: `Klassenchat ${className}`, members: 25 + (i % 5), status: i === 3 ? 'Hinweis prüfen' : 'moderiert', moderation: 'Klassenvorstand als Besitzer:in, Regeln sichtbar' })),
            schuljahresstart: [
                { id: 'sj-1', step: 'Stammdaten aus WebUntis oder Sokrates übernehmen', status: 'Mockup' },
                { id: 'sj-2', step: 'Klassengruppen und Sammelgruppen erzeugen', status: 'Mockup' },
                { id: 'sj-3', step: 'Kursteams aus Stundenplan anlegen', status: 'Mockup' },
                { id: 'sj-4', step: 'ARGE, Klassenchats und Kollegium prüfen', status: 'Mockup' },
                { id: 'sj-5', step: 'Datenhygiene: alte Teams archivieren, leere Gruppen melden', status: 'Mockup' },
                { id: 'sj-6', step: 'Abnahme-Checkliste mit IT und Direktion', status: 'Mockup' }
            ],
            datenhygiene: [
                { id: 'dh-1', label: 'Leere Gruppen', value: 4, hint: 'Demo-Kennzahl, vor Löschen Besitzer:innen fragen' },
                { id: 'dh-2', label: 'Alte Teams aus Vorjahren', value: 18, hint: 'Demo-Kennzahl, Archivierung im Schuljahresstart' },
                { id: 'dh-3', label: 'Doppelte oder unklare Namen', value: 3, hint: 'Demo-Kennzahl, Namenskonvention prüfen' },
                { id: 'dh-4', label: 'Gäste ohne Ablaufdatum', value: 2, hint: 'Demo-Kennzahl, Zugriff befristen' },
                { id: 'dh-5', label: 'Speicher-Ordnungsblick', value: 'Demo', hint: 'Größte Speicher und Wachstum nur in Live-Demo mit echten Tenant-Metadaten' },
                { id: 'dh-6', label: 'Lizenz-Ordnungsblick', value: 'Demo', hint: 'Aktive Konten und Gruppen als Entscheidungsgrundlage, keine Lizenzberatung' }
            ],
            syncMonitor: [
                { id: 'sync-1', source: 'WebUntis Demo-Export', target: 'Klassengruppen und Kursteams', lastRun: day(-1), changes: 12, conflicts: 2, missing: 3, dryRun: 'Trockenlauf: 9 bereit, 2 Konflikte, 3 Zuordnungen fehlen' },
                { id: 'sync-2', source: 'Sokrates Demo-Export', target: 'Personen und Klassen', lastRun: day(-3), changes: 5, conflicts: 0, missing: 1, dryRun: 'Trockenlauf: 5 bereit, 1 Zuordnung fehlt' },
                { id: 'sync-3', source: 'Excel Demo-Liste', target: 'ARGE und Sammelgruppen', lastRun: day(-6), changes: 4, conflicts: 1, missing: 0, dryRun: 'Trockenlauf: 3 bereit, 1 Konflikt' }
            ],
            namenskonventionen: [
                { id: 'nk-1', kind: 'Klassengruppe', example: `Klasse ${c.maturaClassA}`, dryRun: 'bleibt unverändert' },
                { id: 'nk-2', kind: 'Kursteam', example: `${c.maturaClassA} ${c.teamA} ${schoolYear}`, dryRun: 'wird erstellt' },
                { id: 'nk-3', kind: 'ARGE/Fachgruppe', example: `ARGE ${c.arge[0][0]}`, dryRun: 'bleibt unverändert' },
                { id: 'nk-4', kind: 'Klassenchat', example: `Klassenchat ${c.middleClass}`, dryRun: 'wird umbenannt' },
                { id: 'nk-5', kind: 'Sammelgruppe', example: `Maturajahrgang ${mj}`, dryRun: 'Konflikt: Besitzer:in prüfen' }
            ],
            lifecycle: [
                { id: 'lc-1', label: 'Neue Klassen anlegen', detail: `Demo: nächste Eingangsklassen ${profileInfo.classes.slice(0, 2).join(', ')}`, status: 'Mockup' },
                { id: 'lc-2', label: 'Abschlussjahrgang archivieren', detail: `${c.maturaClassA}/${c.maturaClassB} nach Matura ${mj}`, status: 'Mockup' },
                { id: 'lc-3', label: 'Eintritte und Austritte', detail: 'Demo: 6 Eintritte, 4 Austritte, Zuordnung offen', status: 'prüfen' },
                { id: 'lc-4', label: 'Besitzerwechsel und Vertretung', detail: 'Demo: 3 Teams ohne zweite Besitzer:in', status: 'prüfen' }
            ],
            berechtigungen: [
                { id: 'bm-1', role: 'Direktion', sehen: 'Übersichten und Genehmigungen', genehmigen: 'Freistellungen', export: 'Berichte' },
                { id: 'bm-2', role: 'Lehrkraft', sehen: 'Eigene Klassen und Kursteams', genehmigen: 'Eigene Abläufe', export: 'Teilnehmerlisten' },
                { id: 'bm-3', role: 'Schüler:in', sehen: 'Eigene Termine und Anmeldungen', genehmigen: '—', export: '—' },
                { id: 'bm-4', role: 'Verwaltung', sehen: 'Listen und offene Punkte', genehmigen: 'Administrative Prüfung', export: 'Listen' },
                { id: 'bm-5', role: 'IT', sehen: 'Tenant-Ordnung und Protokolle', genehmigen: 'Ausführung nach Trockenlauf', export: 'Inventar' }
            ],
            datenlandkarte: [
                { id: 'dl-1', area: 'Schulalltag', location: 'Tenant der Schule: SharePoint, Teams und Listen', note: 'Demo: nur Browser' },
                { id: 'dl-2', area: 'Stammdaten-Vorbereitung', location: 'Lokal im Browser, optional Backup im Tenant', note: 'Export und Löschung dokumentiert' },
                { id: 'dl-3', area: 'Optionale Module', location: 'Nur nach AV-Vereinbarung beim Betreiber', note: 'AV-Vorlage und TOMs als Mockup' },
                { id: 'dl-4', area: 'Demo', location: 'Nur sessionStorage im Browser', note: 'Reset löscht Demo-Eingaben' }
            ],
            lizenzSpeicher: [
                { id: 'ls-1', label: 'Aktive Konten', value: profileInfo.students + profileInfo.teachers + 6, hint: 'Demo-Kennzahl' },
                { id: 'ls-2', label: 'Inaktive Konten prüfen', value: 23, hint: 'Demo-Kennzahl, Austritte und alte Jahrgänge' },
                { id: 'ls-3', label: 'Gruppen und Teams', value: 148, hint: 'Demo-Kennzahl, Besitzer und Aktivität sichtbar' },
                { id: 'ls-4', label: 'Speicherballast', value: 'Demo', hint: 'Alte Kursteams und große Dateien nur in Live-Demo' },
                { id: 'ls-5', label: 'A0/A2/A3-Entscheidungsfragen', value: 'Mockup', hint: 'Wer braucht E-Mail, Teams und SharePoint? Keine Lizenzberatung' }
            ],
            auditProtokoll: [
                { id: 'ap-1', when: day(-1), who: 'IT Demo', what: 'Trockenlauf Schuljahresstart vorbereitet', status: 'wartet auf Freigabe' },
                { id: 'ap-2', when: day(-2), who: 'Direktion Demo', what: 'Namenskonvention geprüft', status: 'freigegeben' },
                { id: 'ap-3', when: day(-4), who: 'Verwaltung Demo', what: 'Klassenliste Demo-Export bereitgestellt', status: 'abgeschlossen' },
                { id: 'ap-4', when: day(0), who: 'System Demo', what: 'Rollback-Hinweis: erst Trockenlauf, dann Ausführung', status: 'Mockup' }
            ],
            abnahme: [
                { id: 'ab-1', label: 'Trockenlauf ohne Konflikte oder Konflikte dokumentiert', status: 'Mockup' },
                { id: 'ab-2', label: 'Besitzer:innen und Vertretungen gesetzt', status: 'Mockup' },
                { id: 'ab-3', label: 'Stichprobe Klassengruppe, Kursteam, ARGE, Klassenchat', status: 'Mockup' },
                { id: 'ab-4', label: 'Rollback- und Archivierungsplan besprochen', status: 'Mockup' }
            ],
            supportUebergabe: [
                { id: 'su-1', label: 'Playbooks', detail: 'Schuljahresstart, Elternsprechtag, Freistellungen, Matura' },
                { id: 'su-2', label: 'Dokumentation', detail: 'Einstellungen, Namenskonventionen, Datenlandkarte' },
                { id: 'su-3', label: 'Vertretungsregel', detail: 'Zweite Besitzer:in je Team, IT-Vertretung benannt' },
                { id: 'su-4', label: 'Offene Punkte', detail: 'Demo: 3 Zuordnungen, 2 Gäste, 4 leere Gruppen' }
            ],
            organigramm: [
                { id: 'org-1', role: 'Direktion', name: 'Mag. Anna Berger', email: email('anna.berger') },
                { id: 'org-2', role: `Klassenvorstand ${c.maturaClassA}`, name: 'Mag. Thomas Huber', email: email('thomas.huber'), className: c.maturaClassA },
                { id: 'org-3', role: `Klassenvorstand ${c.middleClass}`, name: 'Mag. Julia Mayer', email: email('julia.mayer'), className: c.middleClass },
                { id: 'org-4', role: 'Verwaltung', name: 'Sabine Wagner', email: email('sabine.wagner') }
            ]
        },
        hinweise: [
            { id: 'hi-1', text: DEMO_FICTION_NOTICE },
            { id: 'hi-2', text: 'In der echten Version erhalten Beteiligte eine E-Mail oder Teams-Nachricht. In der Demo wird nichts versendet.' }
        ]
    };
}

/** IDs von Schularbeiten, die sich Klasse und Tag teilen. */
export function schularbeitenKonflikte(state) {
    const seen = new Map();
    const conflicts = new Set();
    for (const item of state.schularbeiten || []) {
        const key = `${item.className}|${item.date}`;
        if (seen.has(key)) { conflicts.add(seen.get(key)); conflicts.add(item.id); }
        else seen.set(key, item.id);
    }
    return [...conflicts];
}

/** Reine Zustandsübergänge der Demo; jede Aktion bleibt lokal. */
export function applyDemoAction(state, action) {
    const next = structuredClone(state);
    switch (action.type) {
        case 'freistellung-status': {
            const item = next.freistellungen.find((f) => f.id === action.id);
            if (item && ['offen', 'genehmigt', 'abgelehnt', 'KV genehmigt – Direktion offen'].includes(action.status)) item.status = action.status;
            break;
        }
        case 'freistellung-neu': {
            next.freistellungen.unshift({
                id: `fr-${Date.now()}`,
                person: cleanText(action.person, 'Demo Lehrkraft'),
                email: cleanText(action.email, email('demo.lehrkraft'), 120).endsWith(`@${DEMO_EMAIL_DOMAIN}`) ? cleanText(action.email, email('demo.lehrkraft'), 120) : email('demo.lehrkraft'),
                className: action.className || next.meta.maturaClasses[0],
                reason: cleanText(action.reason, 'Demo-Grund'),
                from: cleanDay(action.from, next.meta.generatedFor),
                to: cleanDay(action.to, cleanDay(action.from, next.meta.generatedFor)),
                status: 'offen', typ: action.typ === 'schueler' ? 'schueler' : 'lehrkraft', beschreibung: cleanText(action.beschreibung, '', 500), stunden: cleanText(action.stunden, '', 80), vertretung: cleanText(action.vertretung, '—')
            });
            break;
        }
        case 'elternsprechtag-buchen': {
            const slot = next.elternsprechtag.slots.find((s) => s.id === action.id);
            if (slot && slot.status === 'frei') {
                slot.status = 'gebucht';
                slot.bookedBy = cleanText(action.bookedBy, 'Demo-Familie');
            }
            break;
        }
        case 'aktivitaet-neu': {
            next.aktivitaeten.unshift({
                id: `ak-${Date.now()}`,
                title: cleanText(action.title, 'Demo-Aktivität'),
                className: cleanText(action.className, next.meta.classNames[0], 40),
                date: cleanDay(action.date, next.meta.generatedFor),
                deadline: cleanDay(action.deadline, next.meta.generatedFor),
                participants: 0,
                capacity: cleanCount(action.capacity, 24, 1, 200), ort: cleanText(action.ort, '', 120), verantwortung: cleanText(action.verantwortung, '', 120), beschreibung: cleanText(action.beschreibung, '', 600), zielgruppe: cleanText(action.zielgruppe, '', 160), status: 'Anmeldung offen'
            });
            break;
        }
        case 'projekt-anmelden': {
            const project = next.projekttage.find((p) => p.id === action.id);
            if (project && !project.enrolled && project.participants < project.capacity) {
                project.enrolled = true;
                project.participants += 1;
            }
            break;
        }
        case 'matura-status': {
            const reg = next.matura.registrations.find((r) => r.id === action.id);
            if (reg && ['eingereicht', 'geprüft', 'Rückfrage offen'].includes(action.status)) reg.status = action.status;
            break;
        }
        case 'wahl-abstimmen': {
            if (!next.wahl.voted) {
                const candidate = next.wahl.candidates.find((c) => c.id === action.id);
                if (candidate) {
                    candidate.votes += 1;
                    next.wahl.voted = true;
                }
            }
            break;
        }
        case 'elternbrief-neu': {
            next.elternbriefe.unshift({ id: `eb-${Date.now()}`, title: cleanText(action.title, 'Demo-Elternbrief'), className: cleanText(action.className, next.meta.classNames[0], 40), sent: cleanDay(action.sent, next.meta.generatedFor), deadline: cleanDay(action.deadline, next.meta.generatedFor), recipients: cleanCount(action.recipients, 27, 1, 500), read: 0, status: 'Lesebestätigung läuft' });
            break;
        }
        case 'elternbrief-gelesen': {
            const item = next.elternbriefe.find((b) => b.id === action.id);
            if (item && item.read < item.recipients) { item.read += 1; item.status = item.read >= item.recipients ? 'alle gelesen' : 'Lesebestätigung läuft'; }
            break;
        }
        case 'einsammler-neu': {
            next.einsammler.unshift({ id: `ei-${Date.now()}`, title: cleanText(action.title, 'Demo-Einsammlung'), className: cleanText(action.className, next.meta.classNames[0], 40), deadline: cleanDay(action.deadline, next.meta.generatedFor), done: 0, total: cleanCount(action.total, 27, 1, 500), status: 'offen' });
            break;
        }
        case 'einsammler-erledigt': {
            const item = next.einsammler.find((e) => e.id === action.id);
            if (item && item.done < item.total) { item.done += 1; item.status = item.done >= item.total ? 'abgeschlossen' : 'offen'; }
            break;
        }
        case 'krankmeldung-neu': {
            next.krankmeldungen.unshift({ id: `km-${Date.now()}`, student: cleanText(action.student, 'Demo Schüler:in'), email: email('demo.schueler'), className: cleanText(action.className, next.meta.classNames[0], 40), from: cleanDay(action.from, next.meta.generatedFor), to: cleanDay(action.to, cleanDay(action.from, next.meta.generatedFor)), status: 'offen', channel: 'Demo-Formular' });
            break;
        }
        case 'krankmeldung-status': {
            const item = next.krankmeldungen.find((k) => k.id === action.id);
            if (item && ['offen', 'gesehen'].includes(action.status)) item.status = action.status;
            break;
        }
        case 'schularbeit-neu': {
            next.schularbeiten.push({ id: `sa-${Date.now()}`, subject: cleanText(action.subject, 'Demo-Fach', 80), className: cleanText(action.className, next.meta.classNames[0], 40), date: cleanDay(action.date, next.meta.generatedFor), teacher: cleanText(action.teacher, 'Demo Lehrkraft') });
            next.schularbeiten.sort((a, b) => a.date.localeCompare(b.date));
            break;
        }
        case 'aufgabe-neu': {
            next.aufgaben.unshift({ id: `au-${Date.now()}`, title: cleanText(action.title, 'Demo-Aufgabe'), role: ['direktion', 'lehrkraft', 'schueler', 'verwaltung'].includes(action.role) ? action.role : 'verwaltung', assignee: cleanText(action.assignee, 'Demo'), due: cleanDay(action.due, next.meta.generatedFor), status: 'offen' });
            break;
        }
        case 'aufgabe-erledigt': {
            const item = next.aufgaben.find((a) => a.id === action.id);
            if (item) item.status = 'erledigt';
            break;
        }
        case 'projekt-neu': {
            next.projekttage.unshift({ id: `pt-${Date.now()}`, title: cleanText(action.title, 'Demo-Projekt'), teacher: cleanText(action.teacher, 'Demo Lehrkraft'), teacherEmail: email('demo.lehrkraft'), className: cleanText(action.className, next.meta.classNames[0], 80), date: cleanDay(action.date, next.meta.generatedFor), deadline: cleanDay(action.deadline, next.meta.generatedFor), participants: 0, capacity: cleanCount(action.capacity, 20, 1, 200), enrolled: false, ort: cleanText(action.ort, '', 120), beschreibung: cleanText(action.beschreibung, '', 600) });
            break;
        }
        case 'matura-einreichen': {
            const reg = next.matura.registrations.find((r) => r.id === action.id);
            if (reg) { reg.subjects = cleanText(action.subjects, reg.subjects, 200); reg.status = 'eingereicht'; }
            break;
        }
        default:
            break;
    }
    return next;
}

/** Zentrale Berechtigungsmatrix der Demo. Details: docs/demo-berechtigungen.md */
export const DEMO_PERMISSIONS = {
    freistellungen: { sehen: { direktion: 'alle', lehrkraft: 'eigene + Schüler:innen der eigenen Klasse', schueler: 'nur eigene', verwaltung: 'keine' }, erstellen: ['lehrkraft', 'schueler'], entscheiden: ['direktion', 'lehrkraft (nur eigene Klasse, 1 Tag)'] },
    krankmeldungen: { sehen: { direktion: 'nur Anzahl, keine Details', lehrkraft: 'eigene Klasse', schueler: 'nur eigene', verwaltung: 'alle (administrativ)' }, erstellen: ['schueler', 'verwaltung'], entscheiden: [] },
    matura: { sehen: { direktion: 'alle', lehrkraft: 'eigene Klasse', schueler: 'nur eigene', verwaltung: 'alle (administrativ)' }, erstellen: ['schueler'], entscheiden: ['lehrkraft', 'direktion'] },
    elternbriefe: { sehen: { direktion: 'alle inkl. Lesestatus', lehrkraft: 'eigene Klasse inkl. Lesestatus', schueler: 'eigene Klasse ohne Lesestatus anderer', verwaltung: 'alle inkl. Lesestatus' }, erstellen: ['lehrkraft', 'verwaltung', 'direktion'], entscheiden: [] },
    einsammler: { sehen: { direktion: 'alle inkl. Rücklauf', lehrkraft: 'eigene Klasse inkl. Rücklauf', schueler: 'eigene Klasse ohne Rücklauf anderer', verwaltung: 'alle inkl. Rücklauf' }, erstellen: ['lehrkraft', 'verwaltung', 'direktion'], entscheiden: [] },
    elternsprechtag: { sehen: { direktion: 'alle', lehrkraft: 'eigene Termine/Klasse', schueler: 'eigene Klasse, fremde Buchungen anonym', verwaltung: 'alle' }, erstellen: [], entscheiden: [] },
    aktivitaeten: { sehen: { direktion: 'alle', lehrkraft: 'eigene Klasse + alle Klassen', schueler: 'eigene Klasse + alle Klassen', verwaltung: 'alle' }, erstellen: ['lehrkraft', 'verwaltung', 'direktion'], entscheiden: [] },
    projekttage: { sehen: { direktion: 'alle', lehrkraft: 'eigene Klasse + alle Klassen', schueler: 'eigene Klasse + alle Klassen', verwaltung: 'alle' }, erstellen: ['lehrkraft', 'verwaltung', 'direktion'], entscheiden: [] },
    schularbeiten: { sehen: { direktion: 'alle', lehrkraft: 'eigene Klasse + alle Klassen', schueler: 'eigene Klasse + alle Klassen', verwaltung: 'alle' }, erstellen: ['lehrkraft', 'verwaltung'], entscheiden: [] },
    aufgaben: { sehen: { direktion: 'nur eigene Rolle', lehrkraft: 'nur eigene Rolle', schueler: 'nur eigene Rolle', verwaltung: 'nur eigene Rolle' }, erstellen: ['direktion', 'lehrkraft', 'schueler', 'verwaltung'], entscheiden: [] },
    kursteams: { sehen: { direktion: 'alle', lehrkraft: 'eigene Klasse + Kollegium', schueler: 'nur eigene Klasse', verwaltung: 'alle' }, erstellen: [], entscheiden: [] },
    wahl: { sehen: { direktion: 'Kandidat:innen + Ergebnis', lehrkraft: 'Kandidat:innen + Ergebnis', schueler: 'Kandidat:innen, kein Live-Ergebnis', verwaltung: 'Kandidat:innen + Ergebnis' }, erstellen: [], entscheiden: [] }
};
export const DEMO_CREATE_MODULES = ['freistellungen','aktivitaeten','projekttage','elternbriefe','einsammler','krankmeldungen','schularbeiten','aufgaben','matura'];
export function canCreateDemo(persona, module) {
    return Boolean(DEMO_PERMISSIONS[module]?.erstellen.includes(persona));
}
export function canAccessDemoModule(persona, module) {
    if (['kalender','info','it'].includes(module)) return true;
    if (persona === 'verwaltung' && module === 'freistellungen') return false;
    return Boolean(DEMO_PERMISSIONS[module]);
}
/** Einzige Sichtbarkeitsquelle für Listen, Start, Kalender, Kennzahlen und Details. */
export function visibleDemoItems(state, persona, module) {
    const personas = state.personas || personasForProfile(state.meta?.profile);
    const me = personas[persona] || personas.schueler;
    const teacherClass = personas.lehrkraft.className;
    const studentClass = personas.schueler.className;
    const ownOrAll = (item, cls) => item?.className === cls || item?.className === 'alle Klassen';
    const all = {
        freistellungen: state.freistellungen || [],
        elternsprechtag: state.elternsprechtag?.slots || [],
        aktivitaeten: state.aktivitaeten || [],
        projekttage: state.projekttage || [],
        matura: state.matura?.registrations || [],
        wahl: state.wahl?.candidates || [],
        elternbriefe: state.elternbriefe || [],
        einsammler: state.einsammler || [],
        krankmeldungen: state.krankmeldungen || [],
        schularbeiten: state.schularbeiten || [],
        aufgaben: state.aufgaben || [],
        termine: state.termine || [],
        kursteams: state.kursteams || []
    }[module] || [];
    switch (module) {
        case 'freistellungen':
            if (persona === 'direktion') return all;
            if (persona === 'lehrkraft') return all.filter((f) => f.email === me.email || (f.typ === 'schueler' && f.className === teacherClass));
            if (persona === 'schueler') return all.filter((f) => f.email === me.email);
            return [];
        case 'krankmeldungen':
            if (persona === 'verwaltung') return all;
            if (persona === 'lehrkraft') return all.filter((k) => k.className === teacherClass);
            if (persona === 'schueler') return all.filter((k) => k.email === me.email || k.student === me.name);
            return []; // Direktion: nur Anzahl, keine Gesundheitsdetails.
        case 'matura':
            if (persona === 'lehrkraft') return all.filter((r) => r.className === teacherClass);
            if (persona === 'schueler') return all.filter((r) => r.email === me.email);
            return all;
        case 'elternsprechtag':
            if (persona === 'lehrkraft') return all.filter((x) => x.teacherEmail === me.email || x.className === teacherClass);
            if (persona === 'schueler') return all.filter((x) => x.className === studentClass);
            return all;
        case 'aufgaben':
            return all.filter((a) => a.role === persona);
        case 'termine':
            return all.filter((t) => Array.isArray(t.roles) ? t.roles.includes(persona) : persona === 'schueler' ? t.className === studentClass : persona === 'lehrkraft' ? ownOrAll(t, teacherClass) : true);
        case 'kursteams':
            if (persona === 'schueler') return all.filter((t) => t.className === studentClass);
            if (persona === 'lehrkraft') return all.filter((t) => ownOrAll(t, teacherClass));
            return all;
        case 'wahl':
            return all;
        default:
            if (persona === 'lehrkraft') return all.filter((item) => ownOrAll(item, teacherClass));
            if (persona === 'schueler') return all.filter((item) => ownOrAll(item, studentClass));
            return all;
    }
}
export function canSeeDemoItem(state, persona, module, id) {
    return visibleDemoItems(state, persona, module).some((item) => item.id === id);
}

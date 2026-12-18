// Öffentliche Demo ohne Microsoft-Anmeldung: Zustand nur in sessionStorage.
import { DEMO_CREATE_MODULES, DEMO_FICTION_NOTICE, PROFILES, applyDemoAction, canAccessDemoModule, canCreateDemo, canSeeDemoItem, createDemoData, isUsableDemoState, isoDay, addDays, normalizeProfile, personasForProfile, schularbeitenKonflikte, visibleDemoItems } from './demo-data.js';

const STORAGE_KEY = 'ms365-demo-state-v3';
const TOUR_KEY = 'ms365-demo-tour-v1';
const app = document.querySelector('#demo-app');
const switcher = document.querySelector('#persona-switcher');
const profileSwitcher = document.querySelector('#profile-switcher');
const status = document.querySelector('#demo-status');
const bottomNav = document.querySelector('#demo-bottom-nav');

function initialPersona() {
    const fromUrl = new URLSearchParams(location.search).get('persona');
    return personasForProfile(initialProfile())[fromUrl] ? fromUrl : 'direktion';
}

function initialProfile() {
    return normalizeProfile(new URLSearchParams(location.search).get('profil'));
}

let profile = initialProfile();
let persona = initialPersona();
let roleChosen = Boolean(new URLSearchParams(location.search).get('persona'));
let view = viewFromHash();
let state = loadState();
let tour = loadTour();
let calFilter = 'alle';

function loadState() {
    try {
        const raw = sessionStorage.getItem(`${STORAGE_KEY}-${profile}`);
        if (raw) {
            const parsed = JSON.parse(raw);
            if (isUsableDemoState(parsed, profile)) return parsed;
        }
    } catch { /* Demo startet dann frisch. */ }
    return createDemoData(new Date(), profile);
}

function currentPersonas() {
    return state.personas || personasForProfile(profile);
}


const ICONS = {
    home: '<path d="M3 11.5 12 4l9 7.5"/><path d="M5 10v10h14V10"/><path d="M10 20v-6h4v6"/>',
    check: '<circle cx="12" cy="12" r="9"/><path d="m8.5 12.5 2.5 2.5 5-5.5"/>',
    graduation: '<path d="m12 5 10 5-10 5L2 10z"/><path d="M6 12.5V17c0 1.5 2.7 3 6 3s6-1.5 6-3v-4.5"/><path d="M22 10v6"/>',
    clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3.5 2"/>',
    sparkles: '<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z"/><path d="M19 16l.8 2.2L22 19l-2.2.8L19 22l-.8-2.2L16 19l2.2-.8z"/>',
    users: '<circle cx="9" cy="8" r="3.5"/><path d="M3 20c.6-3.2 3-5 6-5s5.4 1.8 6 5"/><path d="M16 5.2a3.5 3.5 0 0 1 0 6.1M18.5 15.4c1.4.7 2.3 2.2 2.5 4.6"/>',
    vote: '<rect x="4" y="4" width="16" height="16" rx="3"/><path d="m8.5 12.5 2.5 2.5 5-5.5"/>',
    mail: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/>',
    clipboard: '<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4.5A2.5 2.5 0 0 1 12 3a2.5 2.5 0 0 1 3 1.5"/><path d="m9 14 2 2 4-4.5"/>',
    health: '<circle cx="12" cy="12" r="9"/><path d="M12 8v8M8 12h8"/>',
    book: '<path d="M5 4h13a1 1 0 0 1 1 1v15H6a2 2 0 0 1-2-2z"/><path d="M4 18a2 2 0 0 1 2-2h13"/>',
    list: '<path d="M9 6h11M9 12h11M9 18h11"/><path d="m4 6 1 1 2-2M4 12l1 1 2-2M4 18l1 1 2-2"/>',
    layers: '<path d="m12 3 9 5-9 5-9-5z"/><path d="m3 13 9 5 9-5"/>',
    calendar: '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>',
    shield: '<path d="M12 3 5 5.5v6c0 4.5 3 7.7 7 9.5 4-1.8 7-5 7-9.5v-6z"/><path d="m9 12 2 2 4-4.5"/>',
    info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v5M12 8h.01"/>',
    inbox: '<path d="M3 13h5l2 3h4l2-3h5"/><path d="M5 5h14l2 8v6H3v-6z"/>',
    more: '<circle cx="5" cy="12" r="1.6"/><circle cx="12" cy="12" r="1.6"/><circle cx="19" cy="12" r="1.6"/>'
};
function icon(name) {
    return `<svg class="demo-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">${ICONS[name] || ICONS.info}</svg>`;
}

const MODULES = {
    freistellungen: { label: 'Freistellungen', short: 'Anträge', icon: 'check', description: 'Anträge sehen, stellen und entscheiden' },
    matura: { label: 'Matura-Anmeldung', short: 'Matura', icon: 'graduation', description: 'Anmeldungen und offene Punkte prüfen' },
    elternsprechtag: { label: 'Elternsprechtag', short: 'Sprechtag', icon: 'clock', description: 'Termine und Buchungen im Überblick' },
    aktivitaeten: { label: 'Schulaktivitäten', short: 'Aktivitäten', icon: 'sparkles', description: 'Aktivitäten und Anmeldungen verwalten' },
    projekttage: { label: 'Projekttage', short: 'Projekte', icon: 'users', description: 'Projekte ansehen und anmelden' },
    wahl: { label: 'Schulwahl', short: 'Wahl', icon: 'vote', description: 'Abstimmung und Ergebnis ansehen' },
    elternbriefe: { label: 'Elternbrief', short: 'Elternbrief', icon: 'mail', description: 'Lesebestätigungen verfolgen' },
    einsammler: { label: 'Einsammler', short: 'Einwilligung', icon: 'clipboard', description: 'Einwilligungen und Rückmeldungen sammeln' },
    krankmeldungen: { label: 'Krankmeldungen', short: 'Krank', icon: 'health', description: 'Meldungen erfassen und prüfen' },
    schularbeiten: { label: 'Schularbeiten', short: 'Planer', icon: 'book', description: 'Termine planen und Überschneidungen sehen' },
    aufgaben: { label: 'Aufgaben & Termine', short: 'Termine', icon: 'list', description: 'Offene Punkte und Fristen bearbeiten' },
    kursteams: { label: 'Kursteams & Klassen', short: 'Teams', icon: 'users', description: 'Beispielteams nur lesend ansehen' },
    kalender: { label: 'Kalender', short: 'Kalender', icon: 'calendar', description: 'Alle Termine und Fristen im Monatsüberblick' },
    it: { label: 'IT-Vorschau', short: 'IT', icon: 'shield', description: 'Mockups für IT-Verantwortliche ansehen' },
    info: { label: 'Demo-Info', short: 'Info', icon: 'info', description: 'Was die Demo kann und was nicht' }
};
const NAV = {
    direktion: [['start','Start','home'],['freistellungen','Anträge','check'],['anmeldungen','Listen','layers'],['kalender','Kalender','calendar'],['mehr','Mehr','more']],
    lehrkraft: [['start','Start','home'],['klasse','Klasse','users'],['freistellungen','Anträge','check'],['kalender','Kalender','calendar'],['mehr','Mehr','more']],
    schueler: [['start','Start','home'],['projekttage','Projekte','sparkles'],['matura','Matura','graduation'],['kalender','Kalender','calendar'],['mehr','Mehr','more']],
    verwaltung: [['start','Start','home'],['eingang','Eingang','inbox'],['anmeldungen','Listen','layers'],['kalender','Kalender','calendar'],['mehr','Mehr','more']]
};
const VIEW_GROUPS = { krankmeldungen:'eingang', einsammler:'eingang', elternbriefe:'eingang', aktivitaeten:'anmeldungen', projekttage:'anmeldungen', elternsprechtag:'anmeldungen', matura:'anmeldungen', schularbeiten:'klasse', kursteams:'klasse', wahl:'mehr', aufgaben:'kalender', it:'mehr', info:'mehr' };
const DETAIL_MODULES = ['freistellungen','elternsprechtag','aktivitaeten','projekttage','matura','wahl','elternbriefe','einsammler','krankmeldungen','schularbeiten','aufgaben','kursteams'];
function validView(value) {
    if (['rolle','start','klasse','anmeldungen','eingang','mehr', ...Object.keys(MODULES)].includes(value) || value.startsWith('it/')) return true;
    if (/^kalender\/\d{4}-\d{2}-\d{2}$/.test(value)) return true;
    const detail = value.match(/^detail\/([a-z]+)\/([a-z0-9-]+)$/i);
    if (detail && DETAIL_MODULES.includes(detail[1])) return true;
    const formRoute = value.match(/^neu\/([a-z]+)$/);
    return Boolean(formRoute && DEMO_CREATE_MODULES.includes(formRoute[1]));
}
function viewFromHash() {
    const raw = decodeURIComponent(location.hash.replace(/^#\/?/, ''));
    if (!roleChosen) return 'rolle';
    return validView(raw) ? raw : 'start';
}
function navigate(nextView, replace = false) {
    view = validView(nextView) ? nextView : 'start';
    const url = new URL(location.href);
    url.searchParams.set('profil', profile);
    url.searchParams.set('persona', persona);
    url.hash = `/${view}`;
    if (replace) history.replaceState(null, '', url); else history.pushState(null, '', url);
    render();
    window.scrollTo({ top: 0, behavior: 'instant' });
}
function teacherClass() { return currentPersonas().lehrkraft.className; }
function studentClass() { return currentPersonas().schueler.className; }
function visible(module) { return visibleDemoItems(state, persona, module); }
function canDecideFreistellung(f) {
    return (persona === 'direktion' && ['offen','KV genehmigt – Direktion offen'].includes(f.status))
        || (persona === 'lehrkraft' && f.typ === 'schueler' && f.className === teacherClass() && f.status === 'offen');
}
function newButton(module, label) {
    return canCreateDemo(persona, module) ? `<div class="demo-actions demo-actions--new"><button class="btn" type="button" data-nav="neu/${module}">${esc(label)}</button></div>` : '';
}
function noAccessView(module = 'start') {
    return `${viewHeader('Kein Zugriff auf diesen Eintrag', 'Diese Ansicht ist für Ihre Rolle nicht freigegeben. Es werden keine Daten angezeigt.', module)}
    <section class="demo-card"><p class="demo-empty">Berechtigungen schützen Schüler:innen, Lehrkräfte und Gesundheitsdaten. Wählen Sie oben eine andere Rolle, wenn Sie die Demo aus einer anderen Sicht sehen möchten.</p>
    <div class="demo-actions"><button class="btn" type="button" data-nav="start">Zu meiner Startseite</button></div></section>`;
}
function syncUrl() {
    const url = new URL(location.href);
    url.searchParams.set('profil', profile);
    url.searchParams.set('persona', persona);
    url.hash = `/${view}`;
    history.replaceState(null, '', url);
}

function saveState() {
    try { sessionStorage.setItem(`${STORAGE_KEY}-${profile}`, JSON.stringify(state)); } catch { /* Nur Demo. */ }
}

function loadTour() {
    try {
        const parsed = JSON.parse(localStorage.getItem(TOUR_KEY) || '{}');
        if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
        return Object.fromEntries(Object.entries(parsed)
            .filter(([role, done]) => ['direktion', 'lehrkraft', 'schueler', 'verwaltung'].includes(role) && Array.isArray(done))
            .map(([role, done]) => [role, [...new Set(done.filter((item) => Number.isInteger(item) && item >= 0 && item < 3))]]));
    } catch { return {}; }
}

function saveTour() {
    try { localStorage.setItem(TOUR_KEY, JSON.stringify(tour)); } catch { /* Nur Demo. */ }
}

function esc(value) {
    return String(value ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function fmtDate(iso) {
    const date = new Date(`${iso}T12:00:00`);
    if (Number.isNaN(date.getTime())) return 'Demo-Datum';
    return new Intl.DateTimeFormat('de-AT', { weekday: 'short', day: '2-digit', month: '2-digit', year: 'numeric' }).format(date);
}

function announce(message) {
    status.textContent = message;
}

function dispatch(action, message) {
    state = applyDemoAction(state, action);
    saveState();
    render();
    announce(message);
}

const TOURS = {
    direktion: ['Entscheiden Sie offene Freistellungsanträge', 'Prüfen Sie den Matura-Anmeldungsstand je Klasse', 'Überblicken Sie Anmeldungen, Elternsprechtag und offene Punkte'],
    lehrkraft: ['Als Klassenvorstand Matura-Anmeldungen Ihrer Klasse prüfen', 'Freistellungen Ihrer Klasse und eigene Freistellung bearbeiten', 'Elternsprechtag, Krankmeldungen und offene Aufgaben Ihrer Klasse prüfen'],
    schueler: ['Melden Sie sich zu einem Projekttag an', 'Stimmen Sie bei der Schulwahl ab', 'Prüfen Sie Matura-Anmeldung und offene Aufgaben'],
    verwaltung: ['Prüfen Sie Krankmeldungen und Einsammler', 'Sehen Sie sich Teilnehmerlisten an', 'Öffnen Sie Matura-Administration und IT-Vorschau']
};

const PERSONA_SHORT = { direktion: 'Direktion', lehrkraft: 'Lehrkraft', schueler: 'Schüler:in', verwaltung: 'Verwaltung' };
const PROFILE_SHORT = { bhs: 'BHS/HAK', ahs: 'AHS' };
function renderSwitcher() {
    const personas = currentPersonas();
    const active = personas[persona];
    switcher.innerHTML = `
        <button class="demo-role-button" type="button" aria-haspopup="true" aria-expanded="false" data-role-toggle>
            <span class="demo-role-button__label">Ich bin</span>
            <strong>${esc(roleChosen ? PERSONA_SHORT[persona] : 'Rolle wählen')}</strong>
            <span aria-hidden="true">▾</span>
        </button>
        <div class="demo-role-sheet" data-role-sheet hidden role="menu" aria-label="Rolle wechseln">
            <p>Rolle wechseln – danach sehen Sie nur diese Sicht.</p>
            ${Object.values(personas).map((p) => `
                <button class="demo-role-option ${p.id === persona && roleChosen ? 'is-active' : ''}" type="button" data-persona="${esc(p.id)}" aria-pressed="${p.id === persona && roleChosen}">
                    <span><strong>${esc(p.label)}</strong><small>${esc(p.name)}</small></span>
                    ${p.id === persona && roleChosen ? '<span aria-hidden="true">✓</span>' : ''}
                </button>`).join('')}
        </div>`;
    const toggle = switcher.querySelector('[data-role-toggle]');
    const sheet = switcher.querySelector('[data-role-sheet]');
    toggle.addEventListener('click', () => {
        const open = sheet.hidden;
        sheet.hidden = !open;
        toggle.setAttribute('aria-expanded', String(open));
    });
    switcher.querySelectorAll('[data-persona]').forEach((button) => {
        button.addEventListener('click', () => {
            persona = button.dataset.persona;
            roleChosen = true;
            status.textContent = '';
            navigate('start');
        });
    });
    if (profileSwitcher) {
        profileSwitcher.innerHTML = Object.values(PROFILES).map((p) => `
            <button class="demo-segment ${p.id === profile ? 'is-active' : ''}" type="button" data-profil="${esc(p.id)}" aria-pressed="${p.id === profile}" aria-label="${esc(p.label)}">${esc(PROFILE_SHORT[p.id])}</button>
        `).join('');
        profileSwitcher.querySelectorAll('[data-profil]').forEach((button) => {
            button.addEventListener('click', () => {
                profile = normalizeProfile(button.dataset.profil);
                state = loadState();
                status.textContent = '';
                syncUrl();
                render();
            });
        });
    }
}

function card(title, body, note = '') {
    return `<section class="demo-card"><h3>${esc(title)}</h3>${body}${note ? `<p class="demo-note">${esc(note)}</p>` : ''}</section>`;
}

function list(items) {
    return items.length ? `<ul class="demo-list">${items.join('')}</ul>` : '<p class="demo-empty">Hier ist gerade nichts offen. Das ist ein gutes Zeichen.</p>';
}
function detailButton(module, id, label = 'Details ansehen') {
    return `<div class="demo-actions"><button class="demo-detail-link" type="button" data-nav="detail/${module}/${esc(id)}">${esc(label)} <span aria-hidden="true">›</span></button></div>`;
}
function progress(done, total, label) {
    const pct = total ? Math.min(100, Math.round((done / total) * 100)) : 0;
    return `<span class="demo-progress" role="img" aria-label="${esc(label)}: ${done} von ${total}"><span style="width:${pct}%"></span></span><span class="demo-meta">${done}/${total} · ${pct} %</span>`;
}

function dashboard() {
    const p = currentPersonas()[persona];
    const open = visible('freistellungen').filter((f) => ['offen','KV genehmigt – Direktion offen'].includes(f.status)).length;
    const freeSlots = visible('elternsprechtag').filter((x) => x.status === 'frei').length;
    const openTasks = visible('aufgaben').filter((a) => a.status === 'offen').length;
    const openSick = visible('krankmeldungen').filter((k) => k.status === 'offen').length;
    const unread = visible('elternbriefe').reduce((sum, b) => sum + Math.max(0, b.recipients - b.read), 0);
    const kpi = (nav, value, label, action) => `<button class="demo-kpi" type="button" data-nav="${nav}"><strong>${value}</strong><span>${esc(label)}</span><small>${esc(action)} ›</small></button>`;
    const today = [
        ...visible('freistellungen').filter((f) => ['offen','KV genehmigt – Direktion offen'].includes(f.status)).slice(0, 2).map((f) => `<li class="demo-today-item"><div><strong>${persona === 'schueler' ? 'Meine Freistellung' : `Freistellung: ${esc(f.person)}`}</strong><br><span class="demo-meta">${fmtDate(f.from)}${persona === 'schueler' ? ' · Status Ihrer Einreichung' : ` · Vertretung ${esc(f.vertretung)}`}</span></div><span class="demo-chip">${esc(f.status)}</span>${detailButton('freistellungen', f.id, canDecideFreistellung(f) ? 'Entscheiden' : 'Ansehen')}</li>`),
        ...visible('aufgaben').filter((a) => a.status === 'offen').slice(0, 2).map((a) => `<li class="demo-today-item"><div><strong>${esc(a.title)}</strong><br><span class="demo-meta">fällig ${fmtDate(a.due)}</span></div><span class="demo-chip">offen</span>${detailButton('aufgaben', a.id, 'Öffnen')}</li>`)
    ];
    let overview = '';
    if (persona === 'direktion') {
        const regs = state.matura.registrations;
        const byClass = state.meta.maturaClasses.map((cls) => { const r = regs.filter((x) => x.className === cls); return `${cls}: ${r.filter((x) => x.status === 'geprüft').length} geprüft, ${r.filter((x) => x.status !== 'geprüft').length} offen`; }).join(' · ');
        const booked = state.elternsprechtag.slots.filter((x) => x.status === 'gebucht').length;
        const conflicts = schularbeitenKonflikte(state).length;
        overview = `<section class="demo-card demo-overview"><h3>Direktionsüberblick: Entscheidungen und Anmeldungen</h3>
            <p class="demo-help">Was Sie hier tun können: Engpässe erkennen und direkt in den Bereich springen.</p>
            <ul>
            <li><button class="demo-overview-row" type="button" data-nav="freistellungen"><span class="demo-overview-row__text"><strong>${open} Freistellungen</strong><span class="demo-overview-row__sub">entscheidungsoffen, Vertretung sichtbar</span></span><span class="demo-overview-row__chevron" aria-hidden="true">›</span></button></li>
            <li><button class="demo-overview-row" type="button" data-nav="matura"><span class="demo-overview-row__text"><strong>Matura ${state.matura.year}</strong><span class="demo-overview-row__sub">${esc(byClass)}</span></span><span class="demo-overview-row__chevron" aria-hidden="true">›</span></button></li>
            <li><button class="demo-overview-row" type="button" data-nav="elternsprechtag"><span class="demo-overview-row__text"><strong>Elternsprechtag ${booked}/${state.elternsprechtag.slots.length}</strong><span class="demo-overview-row__sub">Termine gebucht</span></span><span class="demo-overview-row__chevron" aria-hidden="true">›</span></button></li>
            <li><button class="demo-overview-row" type="button" data-nav="schularbeiten"><span class="demo-overview-row__text"><strong>${conflicts} Überschneidungen</strong><span class="demo-overview-row__sub">Schularbeiten prüfen · ${openSick} Krankmeldungen offen</span></span><span class="demo-overview-row__chevron" aria-hidden="true">›</span></button></li>
            </ul></section>`;
    }
    return `
    <section class="demo-card demo-today">
        <div class="demo-section-head"><h3>Heute wichtig</h3><span class="demo-chip">${esc(p.label)}</span></div>
        <p class="demo-help">${persona === 'lehrkraft' ? `Als Klassenvorstand ${esc(teacherClass())} sehen Sie nur Ihre Klasse und Ihre eigenen Anträge.` : persona === 'schueler' ? 'Nur Ihre eigenen Termine, Fristen und Anmeldungen – keine Daten anderer Personen.' : persona === 'verwaltung' ? 'Administrative Eingänge und Listen – keine pädagogischen Entscheidungen.' : 'Ihre nächsten Entscheidungen und Fristen – direkt anklickbar.'}</p>
        ${list(today)}
    </section>
    <div class="demo-kpis">
        ${persona === 'schueler' ? `
        ${kpi('projekttage', visible('projekttage').filter((x) => !x.enrolled && x.participants < x.capacity).length, 'Projekte für meine Klasse', 'Ansehen')}
        ${kpi('matura', visible('matura')[0]?.status || '—', 'Meine Matura-Anmeldung', 'Status sehen')}
        ${kpi('aufgaben', openTasks, 'Meine Aufgaben offen', 'Bearbeiten')}
        ${kpi('krankmeldungen', openSick, 'Meine Krankmeldung offen', 'Ansehen')}
        ${kpi('freistellungen', open, 'Meine Freistellung offen', 'Status sehen')}
        ${kpi('kalender', icon('calendar'), 'Mein Kalender', 'Monat öffnen')}` : persona === 'verwaltung' ? `
        ${kpi('krankmeldungen', openSick, 'Krankmeldungen offen', 'Bearbeiten')}
        ${kpi('einsammler', visible('einsammler').reduce((n,e)=>n+Math.max(0,e.total-e.done),0), 'Rückmeldungen offen', 'Nachfassen')}
        ${kpi('elternbriefe', unread, 'Lesebestätigungen offen', 'Nachfassen')}
        ${kpi('aufgaben', openTasks, 'Aufgaben offen', 'Bearbeiten')}
        ${kpi('elternsprechtag', freeSlots, 'Sprechtag-Plätze frei', 'Termine sehen')}
        ${kpi('kalender', icon('calendar'), 'Kalender', 'Monat öffnen')}` : `
        ${kpi('freistellungen', open, persona === 'direktion' ? 'Freistellungen warten' : 'Anträge in meiner Zuständigkeit', 'Entscheiden')}
        ${kpi('elternsprechtag', freeSlots, 'Sprechtag-Plätze frei', 'Termine sehen')}
        ${kpi('aufgaben', openTasks, 'Aufgaben offen', 'Bearbeiten')}
        ${kpi('krankmeldungen', persona === 'direktion' ? state.krankmeldungen.filter((k)=>k.status==='offen').length : openSick, persona === 'direktion' ? 'Krankmeldungen (nur Anzahl)' : 'Krankmeldungen meiner Klasse', persona === 'direktion' ? 'Übersicht' : 'Prüfen')}
        ${kpi('elternbriefe', unread, 'Lesebestätigungen offen', 'Nachfassen')}
        ${kpi('kalender', icon('calendar'), 'Kalender', 'Monat öffnen')}`}
    </div>
    ${overview}
    <section class="demo-card"><h3>Nächste Termine</h3>
        ${list(visible('termine').slice(0, 3).map((t) => `<li class="demo-today-item"><div><strong>${esc(t.title)}</strong><br><span class="demo-meta">${fmtDate(t.date)}, ${esc(t.time)} Uhr</span></div>${detailButton('aufgaben', t.id, 'Öffnen')}</li>`))}
    </section>`;
}

function freistellungen() {
    const ordered = [...visible('freistellungen')].sort((a,b) => String(a.from).localeCompare(String(b.from)));
    const items = ordered.map((f) => `
        <li><strong>${persona === 'schueler' ? 'Meine Freistellung' : esc(f.person)}</strong> – ${esc(f.reason)}<br>
        <span class="demo-meta">${esc(f.className || '')}<br>${fmtDate(f.from)} bis ${fmtDate(f.to)}${persona === 'schueler' ? '' : ` · Vertretung: ${esc(f.vertretung)}`} · Status: ${esc(f.status)}</span>
        ${canDecideFreistellung(f) ? `<div class="demo-actions">
            <button class="btn" type="button" data-action="fr-ok" data-id="${esc(f.id)}">Genehmigen</button>
            <button class="btn" type="button" data-action="fr-no" data-id="${esc(f.id)}">Ablehnen</button>
        </div>` : ''}${detailButton('freistellungen', f.id)}
        </li>`);
    return card(persona === 'lehrkraft' ? `Freistellungen – eigene und Klasse ${teacherClass()}` : persona === 'schueler' ? 'Meine Freistellungen' : 'Freistellungen', list(items) + newButton('freistellungen','Neuen Antrag stellen'),
        'Produktive Logik vereinfacht als Demo: Schüler:innen-Freistellung 1 Tag genehmigt der Klassenvorstand, mehrtägig zuerst Klassenvorstand und danach Direktion; eigene Lehrkräfte-Freistellung genehmigt die Direktion. In der echten Version läuft das über Microsoft Approvals/Power Automate, hier nur lokal.');
}

function elternsprechtag() {
    const items = visible('elternsprechtag').map((s) => `
        <li><strong>${esc(s.time)} Uhr – ${esc(s.teacher)}</strong><br>
        <span class="demo-meta">${esc(s.className || '')}<br>${s.status === 'frei' ? 'frei – buchbar' : persona === 'schueler' ? (s.bookedBy.includes('Steiner') ? 'Ihr Termin ist gebucht' : 'bereits vergeben') : `gebucht: ${esc(s.bookedBy)}`}</span>
        ${persona === 'schueler' && s.status === 'frei' ? `<div class="demo-actions"><button class="btn" type="button" data-action="es-book" data-id="${esc(s.id)}">Termin buchen</button></div>` : ''}${detailButton('elternsprechtag', s.id)}
        </li>`);
    return card(`Elternsprechtag am ${fmtDate(state.elternsprechtag.date)}`, list(items),
        'In der echten Version erhalten die Beteiligten eine E-Mail oder Teams-Nachricht. In der Demo wird nichts versendet.');
}

function aktivitaeten() {
    const items = visible('aktivitaeten').map((a) => `
        <li><strong>${esc(a.title)}</strong><br>
        <span class="demo-meta">${esc(a.className)} · ${fmtDate(a.date)} · Anmeldefrist ${fmtDate(a.deadline)} · ${esc(a.status)}</span><br>${progress(a.participants, a.capacity, 'Anmeldungen')}${detailButton('aktivitaeten', a.id)}</li>`);
    return card('Schulaktivitäten', list(items) + newButton('aktivitaeten','Neue Schulaktivität anlegen'));
}

function projekttage() {
    const items = visible('projekttage').map((p) => `
        <li><strong>${esc(p.title)}</strong><br>
        <span class="demo-meta">${esc(p.className || '')} · Leitung ${esc(p.teacher)} · ${fmtDate(p.date)} · Anmeldefrist ${fmtDate(p.deadline)} · ${p.participants}/${p.capacity} Plätze</span>
        <br>${progress(p.participants, p.capacity, 'Plätze belegt')}
        ${persona === 'schueler' ? `<div class="demo-actions"><button class="btn" type="button" data-action="pt-join" data-id="${esc(p.id)}" ${p.enrolled || p.participants >= p.capacity ? 'disabled' : ''}>${p.enrolled ? 'Angemeldet' : p.participants >= p.capacity ? 'Ausgebucht' : 'Anmelden'}</button></div>` : ''}${detailButton('projekttage', p.id)}
        </li>`);
    return card('Projekttage', list(items) + newButton('projekttage','Neues Projekt anlegen'));
}

function matura() {
    const canReview = persona === 'lehrkraft' || persona === 'direktion';
    const registrations = visible('matura');
    const items = registrations.map((r) => `
        <li><strong>${esc(r.student)}</strong> (${esc(r.className)})<br>
        <span class="demo-meta">${esc(r.subjects)} · Status: ${esc(r.status)}</span>
        ${canReview && r.status !== 'geprüft' ? `<div class="demo-actions"><button class="btn" type="button" data-action="ma-ok" data-id="${esc(r.id)}">Als geprüft markieren</button></div>` : ''}${detailButton('matura', r.id)}
        </li>`);
    return card(persona === 'lehrkraft' ? `Matura-Anmeldung ${state.matura.year} – Klasse ${teacherClass()}` : `Matura-Anmeldung ${state.matura.year}`,
        `<p class="demo-meta">${persona === 'direktion' || persona === 'verwaltung' ? `Gesamtüberblick: ${state.meta.maturaClasses.map((cls) => { const r = state.matura.registrations.filter((x) => x.className === cls); return `${cls} ${r.length} Anmeldungen, ${r.filter((x) => x.status !== 'geprüft').length} offen`; }).join(' · ')}. ` : ''}${persona === 'lehrkraft' ? `Als Klassenvorstand sehen Sie nur ${esc(teacherClass())}; offene/fehlende Anmeldungen sind markiert. Direktion und Verwaltung sehen die Gesamtübersicht. ` : ''}Anmeldefrist in der Demo: ${fmtDate(state.matura.deadline)}. Das Maturajahr wird automatisch aus dem aktuellen Datum berechnet.</p>` + list(items) + (persona === 'schueler' ? newButton('matura','Meine Anmeldung bearbeiten') : ''));
}

function wahl() {
    const total = state.wahl.candidates.reduce((sum, c) => sum + c.votes, 0);
    const items = state.wahl.candidates.map((c) => `
        <li><strong>${esc(c.name)}</strong> (${esc(c.className)})<br>
        <span class="demo-meta">${persona === 'schueler' ? 'Live-Ergebnis wird während der Wahl nicht angezeigt' : `${c.votes} Stimmen · ${total ? Math.round((c.votes / total) * 100) : 0} %`}</span>
        ${persona === 'schueler' ? `<div class="demo-actions"><button class="btn" type="button" data-action="wa-vote" data-id="${esc(c.id)}" ${state.wahl.voted ? 'disabled' : ''}>${state.wahl.voted ? 'Stimme abgegeben' : 'Abstimmen'}</button></div>` : ''}${detailButton('wahl', c.id)}
        </li>`);
    return card(state.wahl.title,
        `<p class="demo-meta">Abstimmung bis ${fmtDate(state.wahl.closes)}. In der Demo wird Ihre Stimme nur lokal gezählt.</p>` + list(items));
}

function kursteams() {
    return card('Kursteams und Klassen', list(visible('kursteams').map((t) => `
        <li><strong>${esc(t.name)}</strong><br><span class="demo-meta">${t.members} Mitglieder · Besitzer:in ${esc(t.owner)}</span>${detailButton('kursteams', t.id)}</li>`)),
        'Teams werden in der echten Version in Ihrem Tenant erstellt. In der Demo sehen Sie nur Beispielteams.');
}

function classOptions(selected = '') {
    return state.meta.classNames.map((c) => `<option value="${esc(c)}" ${c === selected ? 'selected' : ''}>${esc(c)}</option>`).join('') + `<option value="alle Klassen" ${selected === 'alle Klassen' ? 'selected' : ''}>alle Klassen</option>`;
}

function elternbriefe() {
    const items = visible('elternbriefe').map((b) => `
        <li><strong>${esc(b.title)}</strong><br>
        <span class="demo-meta">${esc(b.className)} · Demo-Versand ${fmtDate(b.sent)} · Frist ${fmtDate(b.deadline)}${persona === 'schueler' ? ' · Lesestatus anderer wird nicht angezeigt' : ` · gelesen ${b.read}/${b.recipients} · ${esc(b.status)}`}</span>
        ${persona === 'schueler' ? '' : `<br>${progress(b.read, b.recipients, 'Gelesen')}`}<div class="demo-actions"><button class="btn" type="button" data-action="eb-read" data-id="${esc(b.id)}" ${b.read >= b.recipients ? 'disabled' : ''}>${persona === 'schueler' ? 'Gelesen bestätigen' : 'Lesebestätigung simulieren'}</button></div>${detailButton('elternbriefe', b.id)}</li>`);
    return card('Elternbrief mit Lesebestätigung', list(items) + newButton('elternbriefe','Neuen Elternbrief erstellen'),
        'In der Demo wird nichts versendet. In der echten Version läuft der Versand über Ihren Microsoft-365-Tenant, der Lesestatus wird dort dokumentiert.');
}

function einsammler() {
    const items = visible('einsammler').map((e) => `
        <li><strong>${esc(e.title)}</strong><br>
        <span class="demo-meta">${esc(e.className)} · Frist ${fmtDate(e.deadline)}${persona === 'schueler' ? ' · Rückmeldungen anderer werden nicht angezeigt' : ` · erledigt ${e.done}/${e.total} · offen ${Math.max(0, e.total - e.done)} · ${esc(e.status)}`}</span>
        ${persona === 'schueler' ? '' : `<br>${progress(e.done, e.total, 'Rückmeldungen')}`}<div class="demo-actions"><button class="btn" type="button" data-action="ei-done" data-id="${esc(e.id)}" ${e.done >= e.total ? 'disabled' : ''}>${persona === 'schueler' ? 'Meine Rückmeldung abgeben' : 'Rückmeldung simulieren'}</button></div>${detailButton('einsammler', e.id)}</li>`);
    return card('Einsammler und Einwilligungen', list(items) + newButton('einsammler','Neue Einsammlung erstellen'),
        'In der Demo wird keine Nachricht versendet. In der echten Version sehen Sie offene und erledigte Rückmeldungen im Tenant Ihrer Schule.');
}

function krankmeldungen() {
    const shown = visible('krankmeldungen');
    const items = shown.map((k) => `
        <li><strong>${esc(k.student)}</strong> (${esc(k.className)})<br>
        <span class="demo-meta">${fmtDate(k.from)} bis ${fmtDate(k.to)} · Status: ${esc(k.status)} · ${esc(k.channel)}</span>
        ${persona === 'verwaltung' && k.status === 'offen' ? `<div class="demo-actions"><button class="btn" type="button" data-action="km-seen" data-id="${esc(k.id)}">Als gesehen markieren</button></div>` : ''}${detailButton('krankmeldungen', k.id)}
        </li>`);
    return card('Krankmeldungen', (persona === 'direktion' ? `<p class="demo-empty">${state.krankmeldungen.filter((k)=>k.status==='offen').length} offene Krankmeldungen. Details sehen nur Verwaltung und Klassenvorstand.</p>` : items.length ? list(items) : '<p class="demo-empty">Keine Krankmeldungen in Ihrer Sicht.</p>') + newButton('krankmeldungen','Krankmeldung erfassen'),
        'Bitte keine echten Gesundheitsdaten in die Demo eingeben. In der echten Version liegen Krankmeldungen besonders geschützt im Tenant Ihrer Schule, nur berechtigte Personen sehen sie.');
}

function schularbeiten() {
    const conflicts = new Set(schularbeitenKonflikte(state));
    const items = [...visible('schularbeiten')].sort((a, b) => a.date.localeCompare(b.date)).map((a) => `
        <li><strong>${esc(a.subject)} – ${esc(a.className)}</strong> ${conflicts.has(a.id) ? '<span class="demo-badge">Überschneidung</span>' : ''}<br>
        <span class="demo-meta">${fmtDate(a.date)} · ${esc(a.teacher)}${conflicts.has(a.id) ? ' · gleicher Tag, gleiche Klasse: bitte abstimmen' : ''}</span>${detailButton('schularbeiten', a.id)}</li>`);
    return card('Schularbeiten-Planer', list(items) + newButton('schularbeiten','Schularbeit eintragen'),
        'Überschneidungen werden in der Demo lokal erkannt. In der echten Version hilft der Planer Direktion und Lehrkräften, Ballungen früh zu sehen.');
}

function aufgabenTermine() {
    const tasks = visible('aufgaben').map((a) => `
        <li><strong>${esc(a.title)}</strong><br>
        <span class="demo-meta">Zuständig: ${esc(a.assignee)} (${esc(currentPersonas()[a.role]?.label || a.role)}) · fällig ${fmtDate(a.due)} · Status: ${esc(a.status)}</span>
        ${a.status === 'offen' ? `<div class="demo-actions"><button class="btn" type="button" data-action="au-done" data-id="${esc(a.id)}">Erledigt</button></div>` : ''}${detailButton('aufgaben', a.id)}
        </li>`);
    const dates = visible('termine').slice(0, 3).map((t) => `<li><strong>${esc(t.title)}</strong><br><span class="demo-meta">${fmtDate(t.date)}, ${esc(t.time)} Uhr · ${esc(t.className)}</span>${detailButton('aufgaben', t.id)}</li>`);
    return card('Aufgaben und Termine', `<h4>Aufgaben</h4>${list(tasks)}<h4>Termine</h4>${list(dates)}${newButton('aufgaben','Neue Aufgabe anlegen')}`,
        'Aufgaben werden in der Demo nur lokal erledigt. In der echten Version können Erinnerungen über Microsoft 365 laufen.');
}

function itCard(title, benefit, body, note = '') {
    return `<section class="demo-card demo-card--it"><p class="demo-badge">IT-Vorschau / Mockup – Live-Demo anfragen</p><h3>${esc(title)}</h3><p class="demo-benefit"><strong>Problem:</strong> ${esc(benefit.problem)}<br><strong>Werkzeug:</strong> ${esc(benefit.tool)}<br><strong>Ergebnis für IT:</strong> ${esc(benefit.result)}</p>${body}${note ? `<p class="demo-note">${esc(note)}</p>` : ''}<p class="demo-note">Keine Änderung ohne Vorschau. In der öffentlichen Demo ist diese Aktion deaktiviert; echte Ausführung nur in der Live-Demo.</p><div class="demo-actions"><button class="btn" type="button" disabled aria-disabled="true">Nur in Live-Demo verfügbar</button></div></section>`;
}

function itCards() {
    const it = state.itVorschau;
    if (!it) return {};
    const gruppen = itCard('Gruppenverwaltung', { problem: 'Niemand weiß, welche Gruppen noch gebraucht werden.', tool: 'Zeigt Klassengruppen, Sammelgruppen, Kursteams, ARGE und Klassenchats mit Besitzer:in und Status. Eine Gruppe bündelt Personen, zum Beispiel eine Klasse.', result: 'Sie sehen Ordnung und Altlasten auf einen Blick.' }, list(it.gruppen.map((g) => `
        <li><strong>${esc(g.name)}</strong><br><span class="demo-meta">${esc(g.kind)} · ${esc(g.className)} · ${g.members} Mitglieder · Besitzer:in ${esc(g.owner)} · Status ${esc(g.status)} · letzte Aktivität ${fmtDate(g.lastActivity)}</span></li>`)),
        'Mockup mit Demo-Daten. Klassengruppen, Sammelgruppen, Kursteams, ARGE und Klassenchats werden hier nicht erstellt oder geändert.');
    const user = itCard('Userverwaltung', { problem: 'Konten, Rollen und Gäste wachsen über Jahre unübersichtlich.', tool: 'Zeigt Lehrkräfte, Schüler:innen, Verwaltung und Gäste in klaren Gruppen.', result: 'Sie erkennen, wer Zugang hat und wo Prüfung nötig ist.' }, list(it.user.map((u) => `
        <li><strong>${esc(u.group)}: ${u.count}</strong><br><span class="demo-meta">${esc(u.detail)} · Status ${esc(u.status)}</span></li>`)),
        'Nur Demo-Kennzahlen und fiktive Example-Adressen. Keine echten Konten, keine Lizenzänderungen.');
    const arge = itCard('ARGE und Fachgruppen', { problem: 'Fachgruppen sind in Teams und Ordnern verstreut.', tool: 'Führt ARGE, Leitung, Mitglieder, Team und Ordner zusammen.', result: 'Lehrkräfte finden ihre Fachgruppe, IT muss weniger suchen.' }, list(it.arge.map((a) => `
        <li><strong>ARGE ${esc(a.subject)}</strong><br><span class="demo-meta">Leitung ${esc(a.lead)} (${esc(a.leadEmail)}) · ${a.members} Mitglieder · Team ${esc(a.team)} · Ordner ${esc(a.folder)}</span></li>`)));
    const chats = itCard('Klassenchats', { problem: 'Klassenchats entstehen wild und ohne klare Regeln.', tool: 'Zeigt Klassenchats mit Mitgliedern, Status und Moderation.', result: 'Sie behalten Überblick, ohne Nachrichten zu lesen.' }, list(it.klassenchats.map((c) => `
        <li><strong>${esc(c.name)}</strong><br><span class="demo-meta">${c.members} Mitglieder · Status ${esc(c.status)} · ${esc(c.moderation)}</span></li>`)),
        'Keine echten Nachrichten. Moderation und Regeln zeigt Kurt in der Live-Demo.');
    const start = itCard('Schuljahresstart-Vorschau', { problem: 'Im September muss alles gleichzeitig fertig sein.', tool: 'Führt mit Checkliste von WebUntis/Sokrates zu Klassengruppen, Kursteams und Abnahme.', result: 'Der Start wird planbar statt hektisch.' }, `<ol class="demo-steps">${it.schuljahresstart.map((s) => `<li><strong>${esc(s.step)}</strong><br><span class="demo-meta">${esc(s.status)} · WebUntis/Sokrates, Klassengruppen, Kursteams, Datenhygiene, Abnahme</span></li>`).join('')}</ol>`,
        'Ablauf als Mockup-Checkliste. Ausführung nur nach Trockenlauf und Freigabe im echten Tenant.');
    const hygiene = itCard('Datenhygiene und Ordnungsblick', { problem: 'Alte Teams und leere Gruppen bleiben liegen.', tool: 'Zeigt Altlasten und Ordnungspunkte als ruhige Liste.', result: 'Sie können gezielt aufräumen, statt zu raten.' }, list(it.datenhygiene.map((d) => `
        <li><strong>${esc(d.label)}: ${esc(d.value)}</strong><br><span class="demo-meta">${esc(d.hint)}</span></li>`)));
    const sync = itCard('Sync- und Abgleich-Monitor', { problem: 'Änderungen aus Stundenplan oder Stammdaten sind schwer nachvollziehbar.', tool: 'Zeigt Quelle, Änderungen, Konflikte und Trockenlauf. Trockenlauf heißt: erst ansehen, noch nichts ändern.', result: 'Sie entscheiden mit Vorschau statt Bauchgefühl.' }, list(it.syncMonitor.map((m) => `
        <li><strong>${esc(m.source)} → ${esc(m.target)}</strong><br><span class="demo-meta">Letzte Demo-Quelle ${fmtDate(m.lastRun)} · Änderungen ${m.changes} · Konflikte ${m.conflicts} · fehlende Zuordnungen ${m.missing}<br>${esc(m.dryRun)}</span></li>`)),
        'Trockenlauf-Ergebnis als Mockup. Kein Abgleich mit WebUntis, Sokrates, Excel oder Microsoft 365 in der Demo.');
    const namen = itCard('Namenskonventionen und Dry-Run', { problem: 'Jede Gruppe heißt anders, niemand findet etwas.', tool: 'Schlägt klare Namen vor und zeigt vorher: wird erstellt, umbenannt, unverändert oder Konflikt.', result: 'Einheitliche Namen machen Schule und IT schneller.' }, list(it.namenskonventionen.map((n) => `
        <li><strong>${esc(n.kind)}: ${esc(n.example)}</strong><br><span class="demo-meta">Vorschau vor Ausführung: ${esc(n.dryRun)}</span></li>`)));
    const lifecycle = itCard('Lifecycle Schuljahr', { problem: 'Eintritte, Austritte und Abschlussjahrgänge werden leicht vergessen.', tool: 'Zeigt die Schritte für neue Klassen, Archivierung und Besitzerwechsel.', result: 'Weniger Altlasten und weniger offene Zugänge.' }, list(it.lifecycle.map((l) => `
        <li><strong>${esc(l.label)}</strong><br><span class="demo-meta">${esc(l.detail)} · ${esc(l.status)}</span></li>`)));
    const rechte = itCard('Berechtigungsmatrix', { problem: 'Unklar ist, wer sensible Daten sehen darf. Berechtigung heißt: wer darf was sehen oder tun?', tool: 'Stellt Sehen, Genehmigen und Export je Rolle gegenüber.', result: 'Sie können Sicherheit verständlich mit Direktion besprechen.' }, list(it.berechtigungen.map((b) => `
        <li><strong>${esc(b.role)}</strong><br><span class="demo-meta">Sehen: ${esc(b.sehen)} · Genehmigen: ${esc(b.genehmigen)} · Export: ${esc(b.export)}</span></li>`)));
    const daten = itCard('Datenlandkarte und Datenschutz', { problem: 'Niemand weiß genau, wo welche Daten liegen.', tool: 'Zeigt Speicherorte im Tenant, im Browser und optionale Bereiche.', result: 'Datenschutz wird besprechbar, ohne Fachchinesisch.' }, list(it.datenlandkarte.map((d) => `
        <li><strong>${esc(d.area)}</strong><br><span class="demo-meta">${esc(d.location)} · ${esc(d.note)}</span></li>`)),
        'Export, Löschung und AV-Hinweis als Mockup. Verbindliche Details klärt die Schule mit Datenschutz und Vertrag.');
    const lizenz = itCard('Lizenz- und Speicher-Ordnungsblick', { problem: 'Lizenzen und Speicher werden teuer, wenn Altlasten bleiben.', tool: 'Zeigt aktive und inaktive Konten, Gruppen, Teams und Speicherballast als Entscheidungsgrundlage.', result: 'Sie bereiten Lizenzgespräche sachlich vor.' }, list(it.lizenzSpeicher.map((l) => `
        <li><strong>${esc(l.label)}: ${esc(l.value)}</strong><br><span class="demo-meta">${esc(l.hint)}</span></li>`)),
        'Entscheidungsgrundlage als Demo, keine Lizenzberatung und keine echten Tenant-Daten.');
    const audit = itCard('Audit, Abnahme und Rollback', { problem: 'Nach Änderungen fehlt oft der Nachweis, was passiert ist.', tool: 'Zeigt Protokoll, Abnahme-Checkliste und Rollback-Hinweis.', result: 'Änderungen bleiben nachvollziehbar und kontrolliert.' }, `
        <h4>Aktionsprotokoll</h4>${list(it.auditProtokoll.map((a) => `<li><strong>${esc(a.what)}</strong><br><span class="demo-meta">${fmtDate(a.when)} · ${esc(a.who)} · ${esc(a.status)}</span></li>`))}
        <h4>Abnahme-Checkliste</h4>${list(it.abnahme.map((a) => `<li><strong>${esc(a.label)}</strong><br><span class="demo-meta">${esc(a.status)} · erst Trockenlauf, dann Ausführung</span></li>`))}`);
    const support = itCard('Support und Übergabe', { problem: 'Wissen hängt an einer Person, Vertretung ist schwierig.', tool: 'Bündelt Playbooks, Vertretungsregel, offene Punkte und Organigramm.', result: 'Die Schule bleibt handlungsfähig, auch wenn Sie nicht da sind.' }, list(it.supportUebergabe.map((s) => `
        <li><strong>${esc(s.label)}</strong><br><span class="demo-meta">${esc(s.detail)}</span></li>`))
        + list(it.organigramm.map((o) => `<li><strong>${esc(o.role)}: ${esc(o.name)}</strong><br><span class="demo-meta">${esc(o.email)}${o.className ? ` · ${esc(o.className)}` : ''}</span></li>`)));
    return {
        gruppen: ['Gruppenverwaltung', gruppen], user: ['Userverwaltung', user], arge: ['ARGE und Fachgruppen', arge],
        klassenchats: ['Klassenchats', chats], schuljahresstart: ['Schuljahresstart-Vorschau', start],
        datenhygiene: ['Datenhygiene und Ordnungsblick', hygiene], sync: ['Sync- und Abgleich-Monitor', sync],
        namen: ['Namenskonventionen und Dry-Run', namen], lifecycle: ['Lifecycle Schuljahr', lifecycle],
        berechtigungen: ['Berechtigungsmatrix', rechte], datenlandkarte: ['Datenlandkarte und Datenschutz', daten],
        lizenz: ['Lizenz- und Speicher-Ordnungsblick', lizenz], audit: ['Audit, Abnahme und Rollback', audit],
        support: ['Support und Übergabe', support]
    };
}



function detailRows(rows) {
    return `<dl class="demo-detail-rows">${rows.filter(([,v]) => v !== undefined && v !== null && v !== '').map(([k,v]) => `<div><dt>${esc(k)}</dt><dd>${esc(v)}</dd></div>`).join('')}</dl>`;
}
function detailData(module, id) {
    const find = (arr, moduleName = module) => visible(moduleName).find((x) => x.id === id);
    switch (module) {
        case 'freistellungen': { const f = find(state.freistellungen); if (!f) return null; return { title: `Freistellung: ${f.person}`, status: f.status, rows: [['Person', f.person], ['Klasse / Bereich', f.className], ['Grund', f.reason], ['Von', fmtDate(f.from)], ['Bis', fmtDate(f.to)], ['Vertretung', persona === 'schueler' ? '' : f.vertretung], ['Status', f.status], ['Demo-Kontakt', persona === 'schueler' ? '' : f.email]], next: persona === 'schueler' ? (f.status === 'offen' ? 'Ihr Antrag wartet auf die Entscheidung.' : `Status: ${f.status}.`) : f.status === 'offen' ? 'Nächste Aktion: genehmigen oder ablehnen.' : f.status.includes('Direktion offen') ? 'Nächste Aktion: Direktion entscheidet.' : 'Kein weiterer Schritt offen.', actions: canDecideFreistellung(f) ? `<div class="demo-actions"><button class="btn" type="button" data-action="fr-ok" data-id="${esc(f.id)}">Genehmigen</button><button class="btn" type="button" data-action="fr-no" data-id="${esc(f.id)}">Ablehnen</button></div>` : '' }; }
        case 'elternsprechtag': { const x = find(state.elternsprechtag.slots); if (!x) return null; return { title: `Elternsprechtag ${x.time} Uhr`, status: x.status, rows: [['Datum', fmtDate(state.elternsprechtag.date)], ['Uhrzeit', `${x.time} Uhr`], ['Lehrkraft', x.teacher], ['Klasse', x.className], ['Status', x.status === 'frei' ? 'frei – buchbar' : persona === 'schueler' ? (x.bookedBy.includes('Steiner') ? 'Ihr Termin ist gebucht' : 'bereits vergeben') : `gebucht: ${x.bookedBy}`]], next: x.status === 'frei' ? 'Nächste Aktion: Termin buchen.' : 'Termin ist gebucht.', actions: persona === 'schueler' && x.status === 'frei' ? `<div class="demo-actions"><button class="btn" type="button" data-action="es-book" data-id="${esc(x.id)}">Termin buchen</button></div>` : '' }; }
        case 'aktivitaeten': { const a = find(state.aktivitaeten); if (!a) return null; return { title: a.title, status: a.status, rows: [['Klasse', a.className], ['Datum', fmtDate(a.date)], ['Anmeldefrist', fmtDate(a.deadline)], ['Anmeldungen', `${a.participants} von ${a.capacity}`], ['Freie Plätze', Math.max(0, a.capacity - a.participants)], ['Status', a.status]], progress: progress(a.participants, a.capacity, 'Anmeldungen'), next: a.participants >= a.capacity ? 'Ausgebucht – Warteliste in der echten Version.' : 'Anmeldung ist noch möglich.' }; }
        case 'projekttage': { const a = find(state.projekttage); if (!a) return null; return { title: a.title, status: a.enrolled ? 'angemeldet' : a.participants >= a.capacity ? 'ausgebucht' : 'Anmeldung offen', rows: [['Klasse', a.className], ['Leitung', a.teacher], ['Datum', fmtDate(a.date)], ['Anmeldefrist', fmtDate(a.deadline)], ['Plätze', `${a.participants} von ${a.capacity}`], ['Freie Plätze', Math.max(0, a.capacity - a.participants)], ['Demo-Kontakt', a.teacherEmail]], progress: progress(a.participants, a.capacity, 'Plätze belegt'), next: a.enrolled ? 'Sie sind angemeldet.' : a.participants >= a.capacity ? 'Ausgebucht.' : 'Nächste Aktion: anmelden.', actions: persona === 'schueler' ? `<div class="demo-actions"><button class="btn" type="button" data-action="pt-join" data-id="${esc(a.id)}" ${a.enrolled || a.participants >= a.capacity ? 'disabled' : ''}>${a.enrolled ? 'Angemeldet' : a.participants >= a.capacity ? 'Ausgebucht' : 'Anmelden'}</button></div>` : '' }; }
        case 'matura': { const r = find(state.matura.registrations); if (!r) return null; return { title: `Matura-Anmeldung: ${r.student}`, status: r.status, rows: [['Schüler:in', r.student], ['Klasse', r.className], ['Maturajahr', state.matura.year], ['Fächer', r.subjects], ['Anmeldefrist', fmtDate(state.matura.deadline)], ['Status', r.status], ['Demo-Kontakt', persona === 'schueler' ? '' : r.email]], next: r.status === 'geprüft' ? 'Geprüft – kein Schritt offen.' : r.status === 'Anmeldung fehlt' ? 'Nächste Aktion: Anmeldung einfordern.' : 'Nächste Aktion: prüfen oder Rückfrage klären.', actions: (persona === 'lehrkraft' || persona === 'direktion') && r.status !== 'geprüft' ? `<div class="demo-actions"><button class="btn" type="button" data-action="ma-ok" data-id="${esc(r.id)}">Als geprüft markieren</button></div>` : '' }; }
        case 'wahl': { const c = find(state.wahl.candidates); if (!c) return null; const total = state.wahl.candidates.reduce((n,x)=>n+x.votes,0); return { title: c.name, status: persona === 'schueler' ? 'Wahl läuft' : `${c.votes} Stimmen`, rows: [['Wahl', state.wahl.title], ['Klasse', c.className], ['Stimmen', persona === 'schueler' ? 'während der Wahl verborgen' : `${c.votes} (${total ? Math.round(c.votes/total*100) : 0} %)`], ['Abstimmung bis', fmtDate(state.wahl.closes)]], progress: persona === 'schueler' ? '' : progress(c.votes, total, 'Stimmenanteil'), next: state.wahl.voted ? 'Ihre Stimme ist lokal gezählt.' : 'Abstimmung ist offen.', actions: persona === 'schueler' ? `<div class="demo-actions"><button class="btn" type="button" data-action="wa-vote" data-id="${esc(c.id)}" ${state.wahl.voted ? 'disabled' : ''}>${state.wahl.voted ? 'Stimme abgegeben' : 'Abstimmen'}</button></div>` : '' }; }
        case 'elternbriefe': { const b = find(state.elternbriefe); if (!b) return null; return { title: b.title, status: b.status, rows: [['Klasse', b.className], ['Demo-Versand', fmtDate(b.sent)], ['Frist', fmtDate(b.deadline)], ['Gelesen', persona === 'schueler' ? 'Lesestatus anderer verborgen' : `${b.read} von ${b.recipients}`], ['Offen', persona === 'schueler' ? '' : Math.max(0, b.recipients-b.read)], ['Status', persona === 'schueler' ? 'an Ihre Klasse gerichtet' : b.status]], progress: persona === 'schueler' ? '' : progress(b.read, b.recipients, 'Gelesen'), next: persona === 'schueler' ? 'Bitte bestätigen Sie, dass Sie den Elternbrief gelesen haben.' : b.read >= b.recipients ? 'Alle haben gelesen.' : 'Nächste Aktion: offene Lesebestätigungen nachfassen.', actions: `<div class="demo-actions"><button class="btn" type="button" data-action="eb-read" data-id="${esc(b.id)}" ${b.read>=b.recipients?'disabled':''}>${persona === 'schueler' ? 'Gelesen bestätigen' : 'Lesebestätigung simulieren'}</button></div>` }; }
        case 'einsammler': { const e = find(state.einsammler); if (!e) return null; return { title: e.title, status: e.status, rows: [['Klasse', e.className], ['Frist', fmtDate(e.deadline)], ['Erledigt', persona === 'schueler' ? 'Rückmeldungen anderer verborgen' : `${e.done} von ${e.total}`], ['Offen', persona === 'schueler' ? '' : Math.max(0,e.total-e.done)], ['Status', persona === 'schueler' ? 'Ihre Rückmeldung ist gefragt' : e.status]], progress: persona === 'schueler' ? '' : progress(e.done, e.total, 'Rückmeldungen'), next: persona === 'schueler' ? 'Bitte geben Sie Ihre eigene Rückmeldung ab.' : e.done>=e.total ? 'Abgeschlossen.' : 'Nächste Aktion: offene Rückmeldungen nachfassen.', actions: `<div class="demo-actions"><button class="btn" type="button" data-action="ei-done" data-id="${esc(e.id)}" ${e.done>=e.total?'disabled':''}>${persona === 'schueler' ? 'Meine Rückmeldung abgeben' : 'Rückmeldung simulieren'}</button></div>` }; }
        case 'krankmeldungen': { const k = find(state.krankmeldungen); if (!k) return null; return { title: `Krankmeldung: ${k.student}`, status: k.status, rows: [['Schüler:in', k.student], ['Klasse', k.className], ['Von', fmtDate(k.from)], ['Bis', fmtDate(k.to)], ['Kanal', k.channel], ['Status', k.status], ['Demo-Kontakt', persona === 'schueler' ? '' : k.email]], next: k.status === 'offen' ? 'Nächste Aktion: Verwaltung markiert als gesehen.' : 'Gesehen – kein Schritt offen.', actions: persona === 'verwaltung' && k.status === 'offen' ? `<div class="demo-actions"><button class="btn" type="button" data-action="km-seen" data-id="${esc(k.id)}">Als gesehen markieren</button></div>` : '' }; }
        case 'schularbeiten': { const a = find(state.schularbeiten); if (!a) return null; const conflict = schularbeitenKonflikte(state).includes(a.id); return { title: `${a.subject} – ${a.className}`, status: conflict ? 'Überschneidung' : 'geplant', rows: [['Fach', a.subject], ['Klasse', a.className], ['Datum', fmtDate(a.date)], ['Lehrkraft', a.teacher], ['Status', conflict ? 'Überschneidung mit anderer Schularbeit am selben Tag' : 'keine Überschneidung']], next: conflict ? 'Nächste Aktion: mit Kolleg:innen abstimmen.' : 'Kein Konflikt.' }; }
        case 'aufgaben': { const a = find(state.aufgaben); if (a) return { title: a.title, status: a.status, rows: [['Zuständig', a.assignee], ['Rolle', currentPersonas()[a.role]?.label || a.role], ['Fällig', fmtDate(a.due)], ['Status', a.status]], next: a.status === 'offen' ? 'Nächste Aktion: erledigen.' : 'Erledigt.', actions: a.status === 'offen' ? `<div class="demo-actions"><button class="btn" type="button" data-action="au-done" data-id="${esc(a.id)}">Erledigt</button></div>` : '' };
            const t = find(state.termine, 'termine'); if (!t) return null; return { title: t.title, status: 'Termin', rows: [['Datum', fmtDate(t.date)], ['Uhrzeit', `${t.time} Uhr`], ['Klasse / Bereich', t.className]], next: 'Im Kalender sichtbar.' }; }
        case 'kursteams': { const t = find(state.kursteams); if (!t) return null; return { title: t.name, status: 'nur lesend', rows: [['Klasse / Bereich', t.className], ['Mitglieder', t.members], ['Besitzer:in', t.owner], ['Status', 'Beispielteam – Erstellung nur in Live-Demo']], next: 'In der echten Version liegt das Team im Tenant Ihrer Schule.' }; }
        default: return null;
    }
}
function processChain(module, d) {
    const done = (label) => ({ label, state: 'done' });
    const current = (label) => ({ label, state: 'current' });
    const todo = (label) => ({ label, state: 'todo' });
    const st = String(d.status || '');
    const chains = {
        freistellungen: st === 'genehmigt' ? [done('Antrag eingereicht'), done('Klassenvorstand geprüft'), done('Direktion entschieden'), current('Vertretung informiert')] : st === 'abgelehnt' ? [done('Antrag eingereicht'), done('Geprüft'), current('Abgelehnt – Person informiert')] : st.includes('Direktion offen') ? [done('Antrag eingereicht'), done('Klassenvorstand geprüft'), current('Direktion entscheidet'), todo('Vertretung informiert')] : [done('Antrag eingereicht'), current('Klassenvorstand / Direktion prüft'), todo('Entscheidung'), todo('Vertretung informiert')],
        matura: st === 'geprüft' ? [done('Anmeldung eingereicht'), done('Klassenvorstand geprüft'), current('Für Matura vorgemerkt')] : [done('Anmeldung angelegt'), current('Prüfung / Rückfrage'), todo('Geprüft'), todo('Matura-Liste vollständig')],
        elternbriefe: [done('Elternbrief erstellt'), done('An Zielklasse gesendet'), current('Lesebestätigungen laufen'), todo('Offene nachfassen')],
        einsammler: [done('Einsammlung erstellt'), done('An Klasse gesendet'), current('Rückmeldungen laufen'), todo('Liste abschließen')],
        krankmeldungen: st === 'offen' ? [done('Meldung eingegangen'), current('Verwaltung sieht Meldung'), todo('Klassenvorstand informiert')] : [done('Meldung eingegangen'), done('Verwaltung gesehen'), current('Klassenvorstand informiert')],
        projekttage: [done('Projekt angelegt'), current('Anmeldungen laufen'), todo('Teilnehmerliste steht'), todo('Projekttag findet statt')],
        aktivitaeten: [done('Aktivität angelegt'), current('Anmeldungen laufen'), todo('Teilnehmerliste steht'), todo('Aktivität findet statt')],
        elternsprechtag: st === 'frei' ? [done('Termine veröffentlicht'), current('Eltern buchen'), todo('Bestätigung erhalten')] : [done('Termine veröffentlicht'), done('Termin gebucht'), current('Bestätigung erhalten')],
        wahl: [done('Wahl angelegt'), current('Abstimmung läuft'), todo('Ergebnis steht'), todo('Protokoll abgelegt')],
        schularbeiten: st === 'Überschneidung' ? [done('Termin eingetragen'), current('Überschneidung erkannt'), todo('Mit Kolleg:innen abstimmen')] : [done('Termin eingetragen'), done('Keine Überschneidung'), current('Im Kalender sichtbar')],
        aufgaben: st === 'erledigt' ? [done('Aufgabe angelegt'), done('Erledigt')] : [done('Aufgabe angelegt'), current('Bearbeiten'), todo('Erledigt')],
        kursteams: [done('Klassen aus Stammdaten'), done('Team erstellt'), current('Mitglieder arbeiten im Team')]
    };
    const steps = chains[module] || [done('Eintrag angelegt'), current('Status prüfen'), todo('Abschließen')];
    return `<div class="demo-process" aria-label="Ablauf"><h4>So läuft der Prozess</h4><ol>${steps.map((step) => `<li class="is-${step.state}"><span aria-hidden="true">${step.state === 'done' ? '✓' : step.state === 'current' ? '●' : '○'}</span>${esc(step.label)}</li>`).join('')}</ol></div>`;
}
const REAL_FLOW = {
    freistellungen: 'In der echten Schule entscheidet die zuständige Person über Approvals; Vertretung und Antragsteller:in erhalten die Rückmeldung über Microsoft 365. Hier wird nichts ausgelöst.',
    matura: 'In der echten Schule liegt die Anmeldung in einer Liste im Tenant; Klassenvorstand und Verwaltung sehen denselben Stand. Hier sind alle Daten fiktiv.',
    elternbriefe: 'In der echten Schule geht der Elternbrief über Ihren Tenant an die Zielgruppe, der Lesestatus wird dort dokumentiert. Hier wird nichts versendet.',
    einsammler: 'In der echten Schule kommen Rückmeldungen in einer Liste im Tenant zusammen. Hier wird nichts versendet.',
    krankmeldungen: 'In der echten Schule sehen nur berechtigte Personen die Meldung im Tenant. Bitte hier keine echten Gesundheitsdaten eingeben.',
    projekttage: 'In der echten Schule entsteht die Teilnehmerliste automatisch aus den Anmeldungen. Hier bleibt die Anmeldung lokal.',
    aktivitaeten: 'In der echten Schule entsteht die Teilnehmerliste automatisch aus den Anmeldungen. Hier bleibt alles lokal.',
    elternsprechtag: 'In der echten Schule erhalten Lehrkraft und Eltern eine Bestätigung über Microsoft 365. Hier wird nichts versendet.',
    wahl: 'In der echten Schule wird die Wahl nach den Regeln Ihrer Schule dokumentiert. Hier zählt die Stimme nur lokal.',
    schularbeiten: 'In der echten Schule sehen Direktion und Lehrkräfte Ballungen früh im gemeinsamen Planer.',
    aufgaben: 'In der echten Schule können Erinnerungen über Microsoft 365 laufen. Hier wird nur lokal erledigt.',
    kursteams: 'In der echten Schule liegt das Team mit Dateien und Chat in Ihrem Tenant. Hier sehen Sie nur ein Beispiel.'
};
function detailView(module, id) {
    const rawModule = module === 'aufgaben' && visible('termine').some((t) => t.id === id) ? 'termine' : module;
    if (!canSeeDemoItem(state, persona, rawModule, id)) return noAccessView(canAccessDemoModule(persona, module) ? module : 'start');
    const d = detailData(module, id);
    if (!d) return `${viewHeader('Detail nicht gefunden', 'Dieser Demo-Eintrag existiert nicht mehr.', module)}<section class="demo-card"><p class="demo-empty">Bitte gehen Sie zurück zur Liste.</p></section>`;
    return `${viewHeader(d.title, MODULES[module].label, module)}
    <section class="demo-card demo-detail">
        <p><span class="demo-badge">${esc(d.status)}</span></p>
        ${d.progress ? `<p>${d.progress}</p>` : ''}
        ${detailRows(d.rows)}
        <p class="demo-note"><strong>${esc(d.next)}</strong></p>
        ${d.actions || ''}
        ${processChain(module, d)}
        <p class="demo-real-flow"><strong>In der echten Schule:</strong> ${esc(REAL_FLOW[module] || 'Die Daten liegen im Tenant Ihrer Schule, nur berechtigte Personen sehen sie.')}</p>
    </section>`;
}
function calendarEvents() {
    const ev = [];
    const add = (date, title, module, id, meta = '', type = 'termin') => { if (date) ev.push({ date, title, module, id, meta, type }); };
    visible('termine').forEach((t) => add(t.date, t.title, 'aufgaben', t.id, `${t.time} Uhr · ${t.className}`));
    visible('aktivitaeten').forEach((a) => { add(a.date, a.title, 'aktivitaeten', a.id, `${a.className} · ${a.participants}/${a.capacity}`); add(a.deadline, `Anmeldefrist: ${a.title}`, 'aktivitaeten', a.id, a.className); });
    visible('projekttage').forEach((a) => { add(a.date, a.title, 'projekttage', a.id, `${a.className} · ${a.participants}/${a.capacity}`); add(a.deadline, `Anmeldefrist: ${a.title}`, 'projekttage', a.id, a.className); });
    visible('elternsprechtag').forEach((x) => add(state.elternsprechtag.date, `Elternsprechtag ${x.time} – ${x.teacher}`, 'elternsprechtag', x.id, `${x.className} · ${x.status}`));
    visible('schularbeiten').forEach((a) => add(a.date, `Schularbeit ${a.subject} ${a.className}`, 'schularbeiten', a.id, a.teacher));
    visible('freistellungen').forEach((f) => add(f.from, persona === 'schueler' ? 'Meine Freistellung' : `Freistellung: ${f.person}`, 'freistellungen', f.id, `${f.className || ''} · ${f.status}`));
    visible('krankmeldungen').forEach((k) => add(k.from, `Krankmeldung: ${k.student}`, 'krankmeldungen', k.id, `${k.className} · ${k.status}`));
    visible('aufgaben').forEach((a) => add(a.due, `Fällig: ${a.title}`, 'aufgaben', a.id, `${a.assignee} · ${a.status}`));
    visible('elternbriefe').forEach((b) => add(b.deadline, `Frist Elternbrief: ${b.title}`, 'elternbriefe', b.id, persona === 'schueler' ? b.className : `${b.className} · ${b.read}/${b.recipients} gelesen`));
    visible('einsammler').forEach((e) => add(e.deadline, `Frist: ${e.title}`, 'einsammler', e.id, persona === 'schueler' ? e.className : `${e.className} · ${e.done}/${e.total}`));
    add(state.matura.deadline, `Matura-Anmeldefrist ${state.matura.year}`, 'matura', visible('matura')[0]?.id, persona === 'schueler' ? studentClass() : state.meta.maturaClasses.join(', '));
    add(state.wahl.closes, `Schulwahl endet`, 'wahl', state.wahl.candidates[0]?.id, state.wahl.title);
    return ev.sort((a,b) => a.date.localeCompare(b.date) || a.title.localeCompare(b.title));
}
function calendarView(selectedDay) {
    const today = isoDay(new Date());
    const selected = /^\d{4}-\d{2}-\d{2}$/.test(selectedDay || '') ? selectedDay : today;
    const [year, month] = selected.split('-').map(Number);
    const first = new Date(year, month - 1, 1);
    const startOffset = (first.getDay() + 6) % 7;
    const gridStart = addDays(first, -startOffset);
    const allEvents = calendarEvents();
    const typeOf = (e) => /frist|fällig|endet/i.test(e.title) ? 'fristen' : ['aktivitaeten','projekttage','matura','wahl','elternsprechtag'].includes(e.module) ? 'anmeldungen' : 'termine';
    const events = calFilter === 'alle' ? allEvents : allEvents.filter((e) => typeOf(e) === calFilter);
    const byDay = new Map();
    events.forEach((e) => byDay.set(e.date, [...(byDay.get(e.date) || []), e]));
    const monthLabel = new Intl.DateTimeFormat('de-AT', { month: 'long', year: 'numeric' }).format(first);
    const prev = isoDay(new Date(year, month - 2, 1));
    const next = isoDay(new Date(year, month, 1));
    const days = Array.from({ length: 42 }, (_, i) => {
        const date = addDays(gridStart, i); const iso = isoDay(date); const count = (byDay.get(iso) || []).length;
        return `<button type="button" class="demo-cal-day ${date.getMonth() !== month - 1 ? 'is-outside' : ''} ${iso === selected ? 'is-selected' : ''} ${iso === today ? 'is-today' : ''}" data-nav="kalender/${iso}" aria-label="${fmtDate(iso)}, ${count} Einträge"><span>${date.getDate()}</span>${count ? `<small aria-hidden="true">${'•'.repeat(Math.min(3, count))}${count > 3 ? ` ${count}` : ''}</small>` : ''}</button>`;
    }).join('');
    const dayEvents = byDay.get(selected) || [];
    return `${viewHeader('Kalender', 'Termine, Fristen, Schularbeiten und Anmeldungen Ihrer Rolle. Tag antippen, Eintrag öffnen.')}
    <section class="demo-card demo-calendar">
        <div class="demo-cal-head"><button type="button" data-nav="kalender/${prev}" aria-label="Voriger Monat">‹</button><h3>${esc(monthLabel)}</h3><button type="button" data-nav="kalender/${next}" aria-label="Nächster Monat">›</button></div>
        <div class="demo-cal-week" aria-hidden="true"><span>Mo</span><span>Di</span><span>Mi</span><span>Do</span><span>Fr</span><span>Sa</span><span>So</span></div>
        <div class="demo-cal-grid">${days}</div>
        <div class="demo-cal-filters" role="group" aria-label="Kalender filtern">${[['alle','Alle'],['termine','Termine'],['fristen','Fristen'],['anmeldungen','Anmeldungen']].map(([id,label]) => `<button type="button" data-cal-filter="${id}" class="${calFilter === id ? 'is-active' : ''}" aria-pressed="${calFilter === id}">${label}</button>`).join('')}</div>
        <div class="demo-actions"><button class="demo-detail-link" type="button" data-nav="kalender/${today}">Heute anzeigen</button><button class="demo-detail-link" type="button" data-nav="aufgaben">Aufgaben & Termine</button></div>
    </section>
    <section class="demo-card"><h3>${fmtDate(selected)}</h3>
        ${dayEvents.length ? list(dayEvents.map((e) => `<li><strong>${esc(e.title)}</strong><br><span class="demo-meta">${esc(MODULES[e.module].label)}${e.meta ? ` · ${esc(e.meta)}` : ''}</span>${e.id ? detailButton(e.module, e.id, 'Eintrag öffnen') : ''}</li>`)) : '<p class="demo-empty">Keine Einträge an diesem Tag. Wählen Sie einen Tag mit Punkt im Kalender.</p>'}
    </section>`;
}

function viewHeader(title, intro = '', back = 'start') {
    return `<div class="demo-view-head">${back ? `<button class="demo-back" type="button" data-nav="${esc(back)}" aria-label="Zurück">‹ Zurück</button>` : ''}<h2>${esc(title)}</h2>${intro ? `<p>${esc(intro)}</p>` : ''}</div>`;
}
function moduleButton(id, extra = '') {
    const m = MODULES[id];
    return `<button class="demo-menu-item" type="button" data-nav="${esc(id)}"><span class="demo-menu-icon" aria-hidden="true">${icon(m.icon)}</span><span><strong>${esc(m.label)}</strong><small>${esc(extra || m.description)}</small></span><span aria-hidden="true">›</span></button>`;
}
function menuList(ids) { return `<div class="demo-menu">${ids.filter((id) => canAccessDemoModule(persona, id)).map((id) => moduleButton(id)).join('')}</div>`; }
function roleChooser() {
    const descriptions = {
        direktion: 'Anträge entscheiden und Anmeldungen der ganzen Schule überblicken.',
        lehrkraft: `Als Klassenvorstand ${teacherClass()} Matura, Freistellungen und Klasse sehen.`,
        schueler: 'Projekttage, Matura, Schulwahl und eigene Termine sehen.',
        verwaltung: 'Krankmeldungen, Einsammler, Listen und Anmeldungen bearbeiten.'
    };
    return `<section class="demo-welcome">
        <p class="demo-eyebrow">Das Schuljahr in Microsoft 365. Ohne Papierchaos.</p>
        <h2>Wer sind Sie in dieser Demo?</h2>
        <p>Wählen Sie eine Rolle. Danach sehen Sie nur diese Sicht – wie in der App.</p>
        <div class="demo-role-grid">${Object.values(currentPersonas()).map((person) => `
            <button class="demo-role-card" type="button" data-role-choice="${esc(person.id)}">
                <span class="demo-role-card__icon" aria-hidden="true">${icon({ direktion: 'shield', lehrkraft: 'users', schueler: 'graduation', verwaltung: 'inbox' }[person.id])}</span><span><strong>${esc(person.label)}</strong><span>${esc(person.name)}</span><small>${esc(descriptions[person.id])}</small></span>
            </button>`).join('')}
        </div>
        <button class="demo-menu-item demo-menu-item--it" type="button" data-nav="it"><span class="demo-menu-icon" aria-hidden="true">${icon('shield')}</span><span><strong>Ich bin IT-Verantwortliche:r</strong><small>Microsoft 365 einfach und sicher verwalten – Mockups ansehen</small></span><span aria-hidden="true">›</span></button>
    </section>`;
}
function quickActions() {
    const actions = {
        direktion: ['freistellungen','matura','kalender','elternsprechtag','aufgaben','it'],
        lehrkraft: ['matura','freistellungen','kalender','krankmeldungen','schularbeiten','elternbriefe'],
        schueler: ['projekttage','matura','kalender','wahl','aktivitaeten','aufgaben'],
        verwaltung: ['krankmeldungen','einsammler','kalender','matura','elternsprechtag','aufgaben']
    }[persona];
    return `<section class="demo-quick"><h3>Schnellzugriff</h3><div class="demo-quick-grid">${actions.map((id) => `<button type="button" data-nav="${id}"><span aria-hidden="true">${icon(MODULES[id].icon)}</span>${esc(MODULES[id].short)}</button>`).join('')}</div></section>`;
}
function startView() {
    const p = currentPersonas()[persona]; return `${viewHeader(`Guten Tag, ${p.name.replace(/^(Mag\.|Dr\.)\s*/, '')}`, `${p.label} · ${state.meta.profileLabel} · Schuljahr ${state.meta.schoolYear}`, '')}${dashboard()}${quickActions()}${tourBlock()}`;
}
function overviewView(kind) {
    if (kind === 'klasse') return `${viewHeader(`Meine Klasse ${teacherClass()}`, 'Alles Wichtige für Sie als Klassenvorstand an einem Ort.')}${menuList(['matura','freistellungen','krankmeldungen','schularbeiten','elternbriefe','einsammler','kursteams'])}`;
    if (kind === 'eingang') return `${viewHeader('Eingang', 'Neue Meldungen und offene Rückmeldungen zuerst.')}${menuList(['krankmeldungen','einsammler','elternbriefe','aufgaben'])}`;
    return `${viewHeader('Anmeldungen', 'Stand und offene Punkte je Bereich.')}${menuList(['matura','projekttage','aktivitaeten','elternsprechtag','einsammler','wahl'])}`;
}
function mehrView() {
    const groups = persona === 'schueler'
        ? [['Mein Schulalltag', ['projekttage','aktivitaeten','matura','wahl','krankmeldungen','freistellungen']], ['Informationen für meine Klasse', ['elternbriefe','einsammler','elternsprechtag']], ['Planung', ['kalender','schularbeiten','aufgaben','kursteams']]]
        : [['Schulalltag', ['freistellungen','krankmeldungen','matura','wahl']], ['Kommunikation', ['elternbriefe','einsammler','elternsprechtag']], ['Planung', ['kalender','aktivitaeten','projekttage','schularbeiten','aufgaben','kursteams']]];
    return `${viewHeader('Mehr', 'Alle Bereiche Ihrer Rolle. Geöffnet wird immer nur ein Bereich.')}
        ${groups.map(([title, ids]) => `<h3 class="demo-group-title">${esc(title)}</h3>${menuList(ids)}`).join('')}
        <h3 class="demo-group-title">IT und Hilfe</h3>${menuList(['it','info'])}`;
}
function infoView() {
    return `${viewHeader('Demo-Info', 'Kompakt erklärt, damit Sie wissen, was hier echt ist und was simuliert wird.')}
    <section class="demo-card">
        <p><strong>${esc(DEMO_FICTION_NOTICE)}</strong></p>
        <p><strong>Demo ohne echten Microsoft-365-Tenant:</strong> Sie probieren die Abläufe mit Demo-Daten. E-Mails, Teams-Nachrichten, Power Automate und Approvals werden hier nicht wirklich ausgeführt. In Ihrer Schule laufen diese Schritte über Ihren Microsoft-365-Tenant.</p>
        <p>Bitte keine echten Daten eingeben. Eingaben bleiben nur in Ihrem Browser und werden beim Zurücksetzen gelöscht.</p>
        <p><strong>Nächster Schritt für Ihre Schule:</strong> Lizenz-Ordnungs-Check, Schuljahresstart-Paket oder Live-Demo mit Kurt.</p>
        <div class="demo-actions"><a class="btn" href="https://www.ms365.schule/#angebot" rel="noopener">Angebote ansehen</a><a class="btn" href="https://www.ms365.schule/#termin" rel="noopener">Live-Demo anfragen</a></div>
    </section>`;
}
function itOverview() {
    const cards = itCards();
    return `<section id="it-vorschau">${viewHeader('IT-Vorschau', 'Ein Bereich nach dem anderen. Alle Mockups sind nur lesend.')}
    <section class="demo-card demo-it-intro">
        <p class="demo-eyebrow">Für IT-Verantwortliche</p>
        <h3>Für IT-Verantwortliche: Microsoft 365 an Ihrer Schule einfach verwalten</h3>
        <p>Sie müssen dafür kein Microsoft-365-Profi sein und <strong>kein PowerShell-Wissen</strong> mitbringen.</p>
        <ul>
            <li><strong>Erst Vorschau, dann Ausführung:</strong> Ein Trockenlauf zeigt vorher, was passieren würde.</li>
            <li><strong>Keine Änderung ohne Vorschau.</strong></li>
            <li><strong>Daten bleiben im Tenant</strong> Ihrer Schule.</li>
            <li><strong>Klare Checklisten</strong> statt Admin-Center-Chaos.</li>
        </ul>
        <details><summary>Geführter IT-Pfad in 5 Schritten</summary><ol class="demo-steps">
            <li><strong>Überblick bekommen</strong></li><li><strong>Schuljahresstart vorbereiten</strong></li>
            <li><strong>Gruppen, User, ARGE und Klassenchats ordnen</strong></li>
            <li><strong>Sicherheit und Berechtigungen prüfen</strong></li><li><strong>Schulalltag ermöglichen</strong></li>
        </ol></details>
        <p class="demo-note"><strong>Begriffe kurz erklärt:</strong> Tenant = Microsoft-365-Umgebung Ihrer Schule. Gruppe = gebündelte Personen. Trockenlauf = Vorschau ohne Änderung. Berechtigung = wer darf was sehen oder tun?</p>
        <div class="demo-actions"><a class="btn" href="https://www.ms365.schule/#angebot" rel="noopener">Lizenz-Ordnungs-Check</a><a class="btn" href="https://www.ms365.schule/#ablauf" rel="noopener">Schuljahresstart-Ablauf</a><a class="btn" href="https://www.ms365.schule/#termin" rel="noopener">Live-Demo mit Kurt anfragen</a></div>
    </section>
    <div class="demo-menu">${Object.entries(cards).map(([id, [label]]) => `<button class="demo-menu-item" type="button" data-nav="it/${id}"><span class="demo-menu-icon" aria-hidden="true">${icon('shield')}</span><span><strong>${esc(label)}</strong><small>Problem, Werkzeug und Ergebnis ansehen</small></span><span aria-hidden="true">›</span></button>`).join('')}</div></section>`;
}
function itTopic(topic) {
    const entry = itCards()[topic];
    if (!entry) return itOverview();
    return `${viewHeader(entry[0], 'IT-Mockup mit Demo-Daten. Nichts wird ausgeführt.', 'it')}${entry[1]}`;
}
function moduleView(id) {
    const renderers = {
        freistellungen, matura, elternsprechtag, aktivitaeten, projekttage, wahl,
        elternbriefe, einsammler, krankmeldungen, schularbeiten,
        aufgaben: aufgabenTermine, kursteams
    };
    if (!canAccessDemoModule(persona, id)) return noAccessView('start');
    if (id === 'it') return itOverview();
    if (id === 'info') return infoView();
    if (id === 'kalender') return calendarView();
    return `${viewHeader(MODULES[id].label, `Was Sie hier tun können: ${MODULES[id].description}. Eintrag öffnen für Ablauf und nächste Aktion.`)}
    <label class="demo-search"><span>Liste filtern</span><input type="search" data-list-filter placeholder="Name, Klasse oder Status" autocomplete="off"></label>
    ${renderers[id]()}
    <p class="demo-empty" data-filter-empty hidden>Kein Eintrag passt zum Filter. Filter löschen, um alles zu sehen.</p>`;
}
function classCheckboxes(selected = []) {
    return `<fieldset class="demo-fieldset"><legend>Klassen auswählen</legend><div class="demo-check-grid">${state.meta.classNames.map((c) => `<label class="demo-check"><input type="checkbox" name="classes" value="${esc(c)}" ${selected.includes(c) ? 'checked' : ''}> ${esc(c)}</label>`).join('')}<label class="demo-check"><input type="checkbox" name="classes" value="alle Klassen" ${selected.includes('alle Klassen') ? 'checked' : ''}> alle Klassen</label></div><small>Mehrfachauswahl möglich – wie in der echten App.</small></fieldset>`;
}
function formShell(module, title, intro, fields, submitLabel) {
    return `${viewHeader(title, intro, module)}
    <section class="demo-card demo-form-page">
        <form class="demo-form" id="demo-entry-form" data-form-module="${esc(module)}" novalidate>
            ${fields}
            <section class="demo-form-summary" aria-live="polite"><h4>Zusammenfassung</h4><p data-form-summary>Bitte Angaben prüfen. Danach wird der Eintrag lokal in der Demo gespeichert.</p></section>
            <p class="demo-form-error" data-form-error hidden></p>
            <div class="demo-actions demo-form-actions">
                <button class="btn" type="submit">${esc(submitLabel)}</button>
                <button class="demo-detail-link" type="button" data-nav="${esc(module)}">Abbrechen</button>
            </div>
            <p class="demo-note">Eigene Formularseite wie in der App – kein Popup. In der Demo wird nichts versendet und kein Approval ausgelöst.</p>
        </form>
    </section>`;
}
function formView(module) {
    if (!canCreateDemo(persona, module)) return noAccessView(canAccessDemoModule(persona, module) ? module : 'start');
    const me = currentPersonas()[persona];
    const today = isoDay(new Date());
    const inDays = (n) => isoDay(addDays(new Date(), n));
    const classSelect = (selected) => `<label>Klasse <select name="className" required>${classOptions(selected)}</select></label>`;
    switch (module) {
        case 'freistellungen': return formShell(module, 'Freistellung beantragen', persona === 'schueler' ? 'Ihr Antrag geht an den Klassenvorstand; mehrtägig entscheidet danach die Direktion.' : 'Ihr Antrag geht an die Direktion. Vertretung und betroffene Stunden helfen bei der Entscheidung.', `
            <label>Antragsteller:in <input name="person" required value="${esc(me.name)}" readonly></label>
            <label>Art <select name="category" required><option>Fortbildung</option><option>Arzttermin</option><option>Familienangelegenheit</option><option>Schulveranstaltung</option><option>Sonstiger Grund</option></select></label>
            <label>Grund <input name="reason" required value="${persona === 'schueler' ? 'Arzttermin' : 'Fortbildung: Digitale Schulorganisation'}"></label>
            <label>Beschreibung <textarea name="description" rows="3" placeholder="Was muss die entscheidende Person wissen?"></textarea></label>
            <div class="demo-form-grid"><label>Von <input name="from" type="date" required value="${inDays(6)}"></label><label>Bis <input name="to" type="date" required value="${inDays(6)}"></label></div>
            <label>Betroffene Stunden / Klassen <input name="lessons" placeholder="z. B. 1.–4. Stunde, ${esc(me.className || teacherClass())}"></label>
            ${persona === 'lehrkraft' ? '<label>Vertretung <input name="vertretung" value="Mag. Julia Mayer"></label>' : ''}
            <label>Benachrichtigung <select name="notify"><option>Entscheidende Person über Approvals</option><option>Zusätzlich Teams-Nachricht</option></select></label>`, 'Antrag einreichen');
        case 'aktivitaeten': return formShell(module, 'Schulaktivität anlegen', 'Wie im Schulaktivitäten-Planer: Zielklassen, Zeitraum, Frist, Plätze und Sichtbarkeit festlegen.', `
            <label>Titel <input name="title" required value="${profile === 'ahs' ? 'Workshop: Präsentation und VWA' : 'Workshop: Präsentationstechniken'}"></label>
            <label>Beschreibung <textarea name="description" rows="3">Ziel, Ablauf und Mitbringen kurz beschreiben.</textarea></label>
            ${classCheckboxes([teacherClass()])}
            <label>Zielgruppe <select name="audience"><option>Schüler:innen der ausgewählten Klassen</option><option>Schüler:innen und Eltern</option><option>Lehrkräfte</option><option>Ganze Schule</option></select></label>
            <div class="demo-form-grid"><label>Datum <input name="date" type="date" required value="${inDays(21)}"></label><label>Anmeldefrist <input name="deadline" type="date" required value="${inDays(10)}"></label></div>
            <div class="demo-form-grid"><label>Ort <input name="location" value="Festsaal"></label><label>Plätze <input name="capacity" type="number" min="1" max="200" required value="24"></label></div>
            <label>Verantwortlich <input name="responsible" value="${esc(me.name)}"></label>
            <label>Sichtbarkeit <select name="visibility"><option>Nur ausgewählte Klassen</option><option>Ganze Schule</option><option>Nur Lehrkräfte</option></select></label>
            <label>Benachrichtigung <select name="notify"><option>Teams-Nachricht an Zielklasse</option><option>E-Mail an Eltern</option><option>Keine Benachrichtigung</option></select></label>`, 'Schulaktivität anlegen');
        case 'projekttage': return formShell(module, 'Projekt anlegen', 'Projekt mit Leitung, Zielklassen, Plätzen und Anmeldefrist.', `
            <label>Titel <input name="title" required value="Zukunft Schule: Ideenwerkstatt"></label>
            <label>Beschreibung <textarea name="description" rows="3">Was machen die Schüler:innen im Projekt?</textarea></label>
            ${classCheckboxes([teacherClass()])}
            <div class="demo-form-grid"><label>Datum <input name="date" type="date" required value="${inDays(32)}"></label><label>Anmeldefrist <input name="deadline" type="date" required value="${inDays(16)}"></label></div>
            <div class="demo-form-grid"><label>Ort / Raum <input name="location" value="EDV-Saal"></label><label>Plätze <input name="capacity" type="number" min="1" max="200" required value="20"></label></div>
            <label>Leitung <input name="teacher" value="${esc(me.name)}"></label>`, 'Projekt anlegen');
        case 'elternbriefe': return formShell(module, 'Elternbrief erstellen', 'Zielklassen wählen, Inhalt schreiben, Frist für Lesebestätigung setzen.', `
            <label>Titel <input name="title" required value="Elternbrief: Wichtige Termine im Schuljahr"></label>
            <label>Inhalt <textarea name="description" rows="5">Liebe Eltern, hier finden Sie die wichtigsten Termine und Fristen.</textarea></label>
            ${classCheckboxes([teacherClass()])}
            <label>Zielgruppe <select name="audience"><option>Eltern der ausgewählten Klassen</option><option>Eltern und Schüler:innen</option><option>Lehrkräfte</option></select></label>
            <label>Frist Lesebestätigung <input name="deadline" type="date" required value="${inDays(7)}"></label>
            <label>Benachrichtigung <select name="notify"><option>E-Mail an Eltern</option><option>Teams-Nachricht</option></select></label>`, 'Elternbrief lokal anlegen');
        case 'einsammler': return formShell(module, 'Einsammlung erstellen', 'Einwilligung oder Bestätigung mit Zielklassen, Antwortart und Frist.', `
            <label>Titel <input name="title" required value="Einwilligung: Ausflug und Fotoaufnahmen"></label>
            <label>Beschreibung <textarea name="description" rows="3">Wozu wird die Rückmeldung gebraucht?</textarea></label>
            ${classCheckboxes([teacherClass()])}
            <label>Antwortart <select name="answerType"><option>Ja / Nein</option><option>Bestätigung gelesen</option><option>Auswahl mit Kommentar</option></select></label>
            <label>Frist <input name="deadline" type="date" required value="${inDays(10)}"></label>
            <label>Erinnerung <select name="notify"><option>Automatisch vor Frist</option><option>Manuell nachfassen</option></select></label>`, 'Einsammlung lokal anlegen');
        case 'krankmeldungen': return formShell(module, 'Krankmeldung erfassen', 'Nur notwendige Angaben. Keine Diagnose, keine Gesundheitsdetails.', `
            <label>Name <input name="student" required value="${persona === 'schueler' ? esc(me.name) : 'Demo Schüler:in'}" ${persona === 'schueler' ? 'readonly' : ''}></label>
            ${persona === 'schueler' ? `<label>Klasse <input name="className" value="${esc(studentClass())}" readonly></label>` : classSelect(studentClass())}
            <div class="demo-form-grid"><label>Von <input name="from" type="date" required value="${today}"></label><label>Bis voraussichtlich <input name="to" type="date" required value="${inDays(2)}"></label></div>
            <label>Mitteilung an Schule <textarea name="description" rows="2" placeholder="Optional, ohne Diagnose"></textarea></label>
            <label>Sichtbarkeit <select name="visibility"><option>Verwaltung und Klassenvorstand</option></select></label>`, 'Krankmeldung einreichen');
        case 'schularbeiten': return formShell(module, 'Schularbeit eintragen', 'Klasse und Fach wählen; Überschneidungen werden danach im Planer angezeigt.', `
            <label>Fach <input name="subject" required value="Mathematik"></label>
            ${classSelect(teacherClass())}
            <div class="demo-form-grid"><label>Datum <input name="date" type="date" required value="${inDays(12)}"></label><label>Stunde <input name="lesson" value="3. Stunde"></label></div>
            <label>Lehrkraft <input name="teacher" value="${esc(me.name)}"></label>
            <label>Raum <input name="location" placeholder="Optional"></label>`, 'Schularbeit eintragen');
        case 'aufgaben': return formShell(module, 'Aufgabe anlegen', 'Aufgabe für Ihre Rolle mit Frist, Priorität und nächstem Schritt.', `
            <label>Titel <input name="title" required value="Offenen Punkt nachfassen"></label>
            <label>Beschreibung <textarea name="description" rows="3" placeholder="Was ist zu tun?"></textarea></label>
            <div class="demo-form-grid"><label>Fällig <input name="due" type="date" required value="${inDays(3)}"></label><label>Priorität <select name="priority"><option>Normal</option><option>Hoch</option><option>Niedrig</option></select></label></div>
            <label>Erinnerung <select name="notify"><option>Am Vortag</option><option>Am Fälligkeitstag</option><option>Keine</option></select></label>`, 'Aufgabe anlegen');
        case 'matura': { const own = visible('matura')[0]; return formShell(module, `Meine Matura-Anmeldung ${state.matura.year}`, 'Fächer prüfen und Anmeldung einreichen. Nur Sie und zuständige Lehrkräfte sehen diese Angaben.', `
            <label>Name <input name="student" value="${esc(me.name)}" readonly></label>
            <label>Klasse <input name="className" value="${esc(studentClass())}" readonly></label>
            <label>Fächer <input name="subjects" required value="${esc(own?.subjects || '')}"></label>
            <label>Schwerpunkt / Thema <input name="description" placeholder="Optional"></label>
            <label>Bestätigung <select name="confirm" required><option value="">Bitte auswählen</option><option>Ich bestätige die Fächerwahl</option></select></label>`, 'Anmeldung einreichen'); }
        default: return noAccessView('start');
    }
}

function currentViewHtml() {
    if (!roleChosen || view === 'rolle') return roleChooser();
    if (view === 'start') return startView();
    if (['klasse','anmeldungen','eingang'].includes(view)) return overviewView(view);
    if (view === 'mehr') return mehrView();
    if (view.startsWith('it/')) return itTopic(view.slice(3));
    if (view.startsWith('kalender/')) return calendarView(view.slice(9));
    if (view.startsWith('detail/')) { const [, module, id] = view.split('/'); return detailView(module, id); }
    if (view.startsWith('neu/')) return formView(view.slice(4));
    return moduleView(view);
}
function renderBottomNav() {
    if (!bottomNav) return;
    bottomNav.hidden = !roleChosen;
    if (!roleChosen) { bottomNav.innerHTML = ''; return; }
    const baseView = view.startsWith('detail/') || view.startsWith('neu/') ? view.split('/')[1] : view.startsWith('kalender/') ? 'kalender' : view;
    const active = view === 'start' ? 'start' : (VIEW_GROUPS[baseView] || baseView);
    bottomNav.innerHTML = NAV[persona].map(([id, label, iconName]) => `
        <button type="button" data-nav="${id}" class="${active === id ? 'is-active' : ''}" ${active === id ? 'aria-current="page"' : ''}>
            <span aria-hidden="true">${icon(iconName)}</span><small>${esc(label)}</small>
        </button>`).join('');
    bottomNav.querySelectorAll('[data-nav]').forEach((button) => button.addEventListener('click', () => navigate(button.dataset.nav)));
}

function tourBlock() {
    const done = tour[persona] || [];
    return `<details class="demo-tour"><summary>Geführte Tour: ${esc(currentPersonas()[persona].label)}</summary>
        <ol>${TOURS[persona].map((task, i) => `<li><label><input type="checkbox" data-tour="${i}" ${done.includes(i) ? 'checked' : ''}> ${esc(task)}</label></li>`).join('')}</ol>
        ${done.length === TOURS[persona].length ? '<p><strong>Tour abgeschlossen.</strong> Für Ihre Schule ansehen: Lizenz-Ordnungs-Check, Schuljahresstart-Paket oder Live-Demo mit Kurt anfragen.</p>' : ''}
    </details>`;
}

function render() {
    const note = document.querySelector('.demo-compact-note');
    if (note) note.hidden = !(!roleChosen || ['rolle','start','info'].includes(view));
    renderSwitcher();
    renderBottomNav();
    app.innerHTML = currentViewHtml();
    bind();
}

function bind() {
    document.querySelectorAll('.demo-compact-note [data-nav]').forEach((button) => {
        button.onclick = () => { roleChosen = true; navigate(button.dataset.nav); };
    });
    app.querySelectorAll('[data-nav]').forEach((button) => {
        button.addEventListener('click', () => navigate(button.dataset.nav));
    });
    const filterInput = app.querySelector('[data-list-filter]');
    if (filterInput) filterInput.addEventListener('input', () => {
        const query = filterInput.value.trim().toLocaleLowerCase('de-AT');
        let visible = 0;
        app.querySelectorAll('.demo-list > li').forEach((item) => {
            const show = !query || item.textContent.toLocaleLowerCase('de-AT').includes(query);
            item.hidden = !show;
            if (show) visible += 1;
        });
        const empty = app.querySelector('[data-filter-empty]');
        if (empty) empty.hidden = visible !== 0;
    });
    app.querySelectorAll('[data-cal-filter]').forEach((button) => button.addEventListener('click', () => { calFilter = button.dataset.calFilter; render(); }));
    app.querySelectorAll('[data-role-choice]').forEach((button) => {
        button.addEventListener('click', () => {
            persona = button.dataset.roleChoice;
            roleChosen = true;
            status.textContent = '';
            navigate('start');
        });
    });
    app.querySelectorAll('[data-tour]').forEach((box) => {
        box.addEventListener('change', () => {
            const done = new Set(tour[persona] || []);
            if (box.checked) done.add(Number(box.dataset.tour)); else done.delete(Number(box.dataset.tour));
            tour[persona] = [...done];
            saveTour();
            render();
        });
    });
    app.querySelectorAll('[data-action]').forEach((button) => {
        button.addEventListener('click', () => {
            const { action, id } = button.dataset;
            if (action === 'fr-ok') { const f = state.freistellungen.find((x) => x.id === id); const multi = f && f.from !== f.to; const status = persona === 'lehrkraft' && multi ? 'KV genehmigt – Direktion offen' : 'genehmigt'; dispatch({ type: 'freistellung-status', id, status }, status === 'genehmigt' ? 'Freistellung lokal genehmigt. Kein Approval wurde wirklich ausgelöst.' : 'Als Klassenvorstand lokal genehmigt; Direktion muss in der echten Version noch genehmigen.'); }
            if (action === 'fr-no') dispatch({ type: 'freistellung-status', id, status: 'abgelehnt' }, 'Freistellung lokal abgelehnt. Kein Approval wurde wirklich ausgelöst.');
            if (action === 'es-book') dispatch({ type: 'elternsprechtag-buchen', id, bookedBy: `Familie Steiner (${state.meta.maturaClasses[0]})` }, 'Termin lokal gebucht. Es wurde keine E-Mail versendet.');
            if (action === 'pt-join') dispatch({ type: 'projekt-anmelden', id }, 'Projekttag-Anmeldung lokal gespeichert.');
            if (action === 'ma-ok') dispatch({ type: 'matura-status', id, status: 'geprüft' }, 'Matura-Anmeldung lokal als geprüft markiert.');
            if (action === 'wa-vote') dispatch({ type: 'wahl-abstimmen', id }, 'Stimme lokal gezählt.');
            if (action === 'eb-read') dispatch({ type: 'elternbrief-gelesen', id }, 'Lesebestätigung lokal simuliert. Es wurde nichts versendet.');
            if (action === 'ei-done') dispatch({ type: 'einsammler-erledigt', id }, 'Rückmeldung lokal simuliert.');
            if (action === 'km-seen') dispatch({ type: 'krankmeldung-status', id, status: 'gesehen' }, 'Krankmeldung lokal als gesehen markiert.');
            if (action === 'au-done') dispatch({ type: 'aufgabe-erledigt', id }, 'Aufgabe lokal erledigt.');
        });
    });
    const entryForm = app.querySelector('#demo-entry-form');
    if (entryForm) {
        const module = entryForm.dataset.formModule;
        const summary = entryForm.querySelector('[data-form-summary]');
        const error = entryForm.querySelector('[data-form-error]');
        const updateSummary = () => {
            const data = new FormData(entryForm);
            const classes = data.getAll('classes').join(', ') || data.get('className') || '';
            const title = data.get('title') || data.get('reason') || data.get('subject') || data.get('student') || '';
            const when = data.get('date') || data.get('from') || data.get('due') || data.get('deadline') || '';
            summary.textContent = [title, classes ? `Klasse: ${classes}` : '', when ? `Termin/Frist: ${fmtDate(String(when))}` : '', 'Danach: Eintrag erscheint in Ihrer Liste, nächste Aktion ist im Detail sichtbar.'].filter(Boolean).join(' · ');
        };
        entryForm.addEventListener('input', updateSummary);
        entryForm.addEventListener('change', updateSummary);
        updateSummary();
        entryForm.addEventListener('submit', (event) => {
            event.preventDefault();
            const data = new FormData(entryForm);
            const get = (name) => String(data.get(name) || '').trim();
            const classes = data.getAll('classes').map(String).filter(Boolean);
            const className = classes.join(', ') || get('className');
            const problems = [];
            if (!entryForm.checkValidity()) problems.push('Bitte alle Pflichtfelder ausfüllen.');
            if (['aktivitaeten','projekttage','elternbriefe','einsammler'].includes(module) && !classes.length) problems.push('Bitte mindestens eine Klasse auswählen.');
            if (get('from') && get('to') && get('to') < get('from')) problems.push('Das Enddatum darf nicht vor dem Startdatum liegen.');
            if (get('deadline') && get('date') && get('deadline') > get('date')) problems.push('Die Anmeldefrist muss vor dem Termin liegen.');
            if (problems.length) { error.hidden = false; error.textContent = problems.join(' '); entryForm.reportValidity(); return; }
            const me = currentPersonas()[persona];
            const actions = {
                freistellungen: [{ type: 'freistellung-neu', person: me.name, email: me.email, typ: persona === 'schueler' ? 'schueler' : 'lehrkraft', className: me.className || teacherClass(), reason: `${get('category')}: ${get('reason')}`, beschreibung: get('description'), stunden: get('lessons'), from: get('from'), to: get('to'), vertretung: get('vertretung') || 'Klassenvorstand prüft' }, 'Freistellung lokal eingereicht. In der echten Version startet danach der Genehmigungsablauf.'],
                aktivitaeten: [{ type: 'aktivitaet-neu', title: get('title'), className, date: get('date'), deadline: get('deadline'), capacity: Number(get('capacity')), ort: get('location'), verantwortung: get('responsible'), beschreibung: get('description'), zielgruppe: get('audience') }, 'Schulaktivität lokal angelegt. Anmeldungen sehen Sie jetzt in der Liste.'],
                projekttage: [{ type: 'projekt-neu', title: get('title'), teacher: get('teacher') || me.name, className, date: get('date'), deadline: get('deadline'), capacity: Number(get('capacity')), ort: get('location'), beschreibung: get('description') }, 'Projekt lokal angelegt.'],
                elternbriefe: [{ type: 'elternbrief-neu', title: get('title'), className, sent: isoDay(new Date()), deadline: get('deadline'), recipients: 27 }, 'Elternbrief lokal angelegt. Es wurde nichts versendet.'],
                einsammler: [{ type: 'einsammler-neu', title: get('title'), className, deadline: get('deadline'), total: 27 }, 'Einsammlung lokal angelegt.'],
                krankmeldungen: [{ type: 'krankmeldung-neu', student: get('student'), className, from: get('from'), to: get('to') }, 'Krankmeldung lokal eingereicht. Bitte keine echten Gesundheitsdaten eingeben.'],
                schularbeiten: [{ type: 'schularbeit-neu', subject: get('subject'), className, date: get('date'), teacher: get('teacher') || me.name }, 'Schularbeit lokal eingetragen. Überschneidungen werden angezeigt.'],
                aufgaben: [{ type: 'aufgabe-neu', title: get('title'), role: persona, assignee: me.name, due: get('due') }, 'Aufgabe lokal angelegt.'],
                matura: [{ type: 'matura-einreichen', id: visible('matura')[0]?.id, subjects: get('subjects') }, 'Matura-Anmeldung lokal eingereicht.']
            };
            const [action, message] = actions[module];
            state = applyDemoAction(state, action);
            saveState();
            navigate(module);
            announce(message);
        });
    }

}

document.querySelector('#demo-reset').addEventListener('click', () => {
    state = createDemoData(new Date(), profile);
    tour = {};
    try {
        sessionStorage.removeItem(`${STORAGE_KEY}-bhs`);
        sessionStorage.removeItem(`${STORAGE_KEY}-ahs`);
        localStorage.removeItem(TOUR_KEY);
    } catch { /* Nur Demo. */ }
    saveState();
    navigate('start', true);
    announce('Demo wurde für beide Schulprofile auf den Ausgangszustand zurückgesetzt.');
});

window.addEventListener('hashchange', () => {
    const next = viewFromHash();
    if (next !== view) { view = next; render(); window.scrollTo({ top: 0, behavior: 'instant' }); }
});
syncUrl();
render();

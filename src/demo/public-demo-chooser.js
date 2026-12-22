/**
 * Rollenwahl der öffentlichen Demo. Danach öffnet sich die echte App.
 */

import { DEMO_FICTION_NOTICE, personasForProfile } from './demo-data.js';
import {
    isPublicDemoHost,
    isPublicDemoLocalHost,
    publicDemoAppHref,
    readPublicDemoSession,
    startPublicDemoSession
} from '../shared/public-demo-session.js';

const ROLE_ORDER = [
    ['lehrkraft', 'Lehrkraft / Klassenvorstand', 'bi-mortarboard'],
    ['direktion', 'Direktion', 'bi-building'],
    ['schueler', 'Schüler/in', 'bi-person'],
    ['verwaltung', 'Verwaltung', 'bi-briefcase'],
    ['it', 'Schul-IT', 'bi-pc-display']
];

function hostAllowed() {
    return isPublicDemoHost() || isPublicDemoLocalHost();
}

function readProfile() {
    const pressed = document.querySelector('[data-profile][aria-pressed="true"]');
    return pressed ? pressed.getAttribute('data-profile') : 'bhs';
}

function render() {
    const root = document.getElementById('public-demo-chooser');
    if (!root) return;
    const profile = readProfile();
    const people = personasForProfile(profile);
    const cards = ROLE_ORDER.map(([id, label, icon]) => {
        const person =
            id === 'it'
                ? { name: 'IT Demo', detail: 'Schul-IT der MS365 Demo Schule' }
                : people[id];
        return (
            '<button type="button" class="public-demo-role" data-role="' +
            id +
            '">' +
            '<i class="bi ' +
            icon +
            '" aria-hidden="true"></i>' +
            '<span><strong>' +
            label +
            '</strong><small>' +
            person.name +
            ' · ' +
            person.detail +
            '</small></span>' +
            '</button>'
        );
    }).join('');

    root.innerHTML =
        '<header class="public-demo-chooser__head">' +
        '<p class="public-demo-chooser__brand">MS365-Schul-Tools</p>' +
        '<h1>Wer sind Sie in dieser Demo?</h1>' +
        '<p>Danach sehen Sie dieselbe App wie im Schulalltag, gefüllt mit Daten der fiktiven MS365 Demo Schule. Eine Microsoft-Anmeldung ist nicht nötig.</p>' +
        '</header>' +
        '<div class="public-demo-profiles" role="group" aria-label="Schulprofil">' +
        '<button type="button" data-profile="bhs" aria-pressed="' +
        (profile === 'bhs' ? 'true' : 'false') +
        '">BHS/HAK</button>' +
        '<button type="button" data-profile="ahs" aria-pressed="' +
        (profile === 'ahs' ? 'true' : 'false') +
        '">AHS/Gymnasium</button>' +
        '</div>' +
        '<div class="public-demo-roles">' +
        cards +
        '</div>' +
        '<p class="public-demo-chooser__note">' +
        DEMO_FICTION_NOTICE +
        ' E-Mails, Teams und Power Automate werden hier nicht wirklich ausgeführt.</p>';
}

function enter(role) {
    startPublicDemoSession(role, readProfile());
    location.href = publicDemoAppHref();
}

function bind() {
    const root = document.getElementById('public-demo-chooser');
    if (!root) return;
    root.addEventListener('click', (event) => {
        const profileBtn = event.target.closest('[data-profile]');
        if (profileBtn) {
            root.querySelectorAll('[data-profile]').forEach((btn) => {
                btn.setAttribute('aria-pressed', btn === profileBtn ? 'true' : 'false');
            });
            render();
            return;
        }
        const roleBtn = event.target.closest('[data-role]');
        if (roleBtn) enter(roleBtn.getAttribute('data-role'));
    });
}

if (!hostAllowed()) {
    document.body.innerHTML =
        '<main class="public-demo-chooser"><p>Die öffentliche Demo läuft nur auf demo.ms365.schule.</p></main>';
} else {
    const existing = readPublicDemoSession();
    render();
    bind();
    if (existing && new URLSearchParams(location.search).get('weiter') === '1') {
        location.replace(publicDemoAppHref());
    }
}

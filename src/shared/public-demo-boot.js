/**
 * Startet die öffentliche Demo auf den echten App-Seiten.
 * Ohne Sitzung auf demo.ms365.schule zurück zur Rollenwahl.
 */

import {
    clearPublicDemoSession,
    isPublicDemoActive,
    isPublicDemoHost,
    publicDemoChooserHref,
    publicDemoPerson,
    readPublicDemoSession,
    seedPublicDemoBrowserState
} from './public-demo-session.js';

function redirectToChooser() {
    const href = publicDemoChooserHref();
    if (!/demo\.html(?:$|[?#])/i.test(location.pathname + location.search)) {
        location.replace(href);
    }
}

function ensureStyles() {
    if (document.querySelector('link[data-ms365-public-demo-css="1"]')) return;
    const link = document.createElement('link');
    link.rel = 'stylesheet';
    link.href = new URL('../demo/public-demo.css', import.meta.url).href;
    link.setAttribute('data-ms365-public-demo-css', '1');
    document.head.appendChild(link);
}

function mountBanner(session) {
    if (document.getElementById('ms365PublicDemoBanner')) return;
    const person = publicDemoPerson(session);
    const bar = document.createElement('div');
    bar.id = 'ms365PublicDemoBanner';
    bar.className = 'public-demo-banner';
    bar.setAttribute('role', 'status');
    bar.innerHTML =
        '<p><strong>Öffentliche Demo</strong> · ' +
        (person ? person.name : 'MS365 Demo Schule') +
        ' · fiktive Daten, keine Microsoft-Anmeldung</p>' +
        '<button type="button" class="public-demo-banner__switch">Rolle wechseln</button>';
    const place = () => {
        if (!document.body || bar.parentElement) return;
        document.body.insertBefore(bar, document.body.firstChild);
    };
    if (document.body) place();
    else document.addEventListener('DOMContentLoaded', place, { once: true });
    bar.addEventListener('click', (event) => {
        const button = event.target && event.target.closest && event.target.closest('.public-demo-banner__switch');
        if (!button) return;
        clearPublicDemoSession();
        location.href = publicDemoChooserHref();
    });
}

async function seedToolStores(session) {
    const person = publicDemoPerson(session);
    const owner = person ? { email: person.email, name: person.name } : undefined;
    const jobs = [
        import('../tools/elternbrief/elternbrief-store.js').then((mod) => mod.loadDemoData(owner)),
        import('../tools/krankmeldung/krankmeldung-store.js').then((mod) => mod.loadDemoData()),
        import('../tools/aufgaben/aufgaben-store.js').then((mod) => mod.loadDemoData()),
        import('../tools/ausgaben/ausgaben-store.js').then((mod) => mod.seedDemoIfEmpty()),
        import('../tools/raumplan/raumplan-store.js').then((mod) => mod.seedDemoIfEmpty()),
        import('../tools/kollegium-umfragen/kollegium-umfragen-store.js').then((mod) => mod.seedDemoIfEmpty()),
        import('../tools/technik-meldungen/technik-meldungen-store.js').then((mod) => mod.seedDemoIfEmpty())
    ];
    await Promise.allSettled(jobs);
}

function boot() {
    const session = readPublicDemoSession();
    if (isPublicDemoHost() && !session) {
        redirectToChooser();
        return;
    }
    if (!isPublicDemoActive()) return;

    window.__ms365PublicDemo = true;
    seedPublicDemoBrowserState(session);
    document.documentElement.setAttribute('data-ms365-public-demo', '1');
    ensureStyles();
    mountBanner(session);
    void seedToolStores(session);
}

boot();

/**
 * Guided-Tour-Katalog: Metadaten + Spotlight-Schritte (Point-and-Click).
 * First-Run von Lehrer/IT bleibt separat; hier liegen Bedien-Anleitungen & Schüler-Einstieg.
 */
import { LEHRER_TOOL_GUIDED_TOURS } from './guided-tour-lehrer-tools.js';

/**
 * @typedef {import('./guided-tour-logic.js').GuidedTourAudience} GuidedTourAudience
 * @typedef {{
 *   id: string,
 *   title: string,
 *   shortLabel: string,
 *   description?: string,
 *   audience: GuidedTourAudience | GuidedTourAudience[],
 *   pages: string[] | '*',
 *   triggers: string[],
 *   storageKey: string,
 *   menu?: boolean,
 *   href?: string,
 *   buildSteps: () => Array<Record<string, unknown>>
 * }} GuidedTourDefinition
 */

function waitForSelector(selector, timeoutMs) {
    return new Promise((resolve) => {
        try {
            const existing = document.querySelector(selector);
            if (existing) {
                resolve(existing);
                return;
            }
        } catch {
            resolve(null);
            return;
        }
        const started = Date.now();
        const timer = window.setInterval(() => {
            let el = null;
            try {
                el = document.querySelector(selector);
            } catch {
                el = null;
            }
            if (el || Date.now() - started > (timeoutMs || 2500)) {
                window.clearInterval(timer);
                resolve(el || null);
            }
        }, 120);
    });
}

function openFooterHelp() {
    try {
        if (window.ms365FooterHelp && typeof window.ms365FooterHelp.open === 'function') {
            window.ms365FooterHelp.open();
        }
    } catch {
        /* ignore */
    }
}

function ensurePortalHome() {
    try {
        const home =
            document.querySelector('[data-portal-nav="home"]') ||
            document.querySelector('.dash-portal-shell__nav [data-portal-nav="home"]');
        if (home && typeof home.click === 'function') home.click();
    } catch {
        /* ignore */
    }
}

function clickPortalNav(id) {
    try {
        const btn = document.querySelector('[data-portal-nav="' + id + '"]');
        if (btn && typeof btn.click === 'function') btn.click();
    } catch {
        /* ignore */
    }
}

function clickFrView(view) {
    try {
        const btn = document.querySelector('[data-fr-view="' + view + '"]');
        if (btn && typeof btn.click === 'function') btn.click();
    } catch {
        /* ignore */
    }
}

/** @type {GuidedTourDefinition[]} */
export const GUIDED_TOURS = [
    {
        id: 'portal-lehrer-bedienung',
        title: 'Portal bedienen',
        shortLabel: 'Portal-Tour',
        description: 'Wo Sie klicken: Startseite, Kacheln, Navigation, Hilfe.',
        audience: ['lehrer'],
        pages: ['dashboard'],
        triggers: ['manual', 'menu', 'deeplink'],
        storageKey: 'ms365-guide-portal-lehrer-v1',
        href: 'index.html?guide=portal-lehrer-bedienung',
        buildSteps() {
            return [
                {
                    id: 'hero',
                    selector: '.dash-portal-hero:not(.dash-portal-hero--section), #dashQuickApps',
                    title: 'Ihre Startseite',
                    bodyHtml:
                        '<p>Hier beginnt der Schulalltag: Begrüßung, Kacheln und Schnellzugriff. Die Einrichtung macht die Schul-IT.</p>',
                    placement: 'bottom',
                    before: async () => {
                        ensurePortalHome();
                        await waitForSelector('.dash-portal-hero, #dashQuickApps', 2500);
                    }
                },
                {
                    id: 'tiles',
                    selector: '#dashPortalBriefing:not([hidden]), .dash-portal-section[aria-label="Meine Apps"]',
                    title: 'Kacheln „Für dich“',
                    bodyHtml:
                        '<p>Was ansteht und offen ist. Ein Klick öffnet das Werkzeug. Über <em>Anordnen</em> passen Sie die Kacheln an.</p>',
                    placement: 'top',
                    before: async () => {
                        ensurePortalHome();
                        await waitForSelector(
                            '#dashPortalBriefing:not([hidden]), .dash-portal-section[aria-label="Meine Apps"]',
                            4000
                        );
                    }
                },
                {
                    id: 'nav',
                    selector: '.dash-portal-shell__nav, [data-portal-nav]',
                    title: 'Portal-Navigation',
                    bodyHtml:
                        '<p>Links (oder unten am Handy) die Bereiche: Unterricht, Anträge, Schulalltag, … Nur freigegebene Werkzeuge sind sichtbar.</p>',
                    placement: 'right',
                    padding: 6,
                    before: async () => {
                        ensurePortalHome();
                        await waitForSelector('.dash-portal-shell__nav, [data-portal-nav]', 2000);
                    }
                },
                {
                    id: 'section',
                    selector: '.dash-portal-section[data-portal-section], .dash-portal-shell__main',
                    title: 'Bereich öffnen',
                    bodyHtml:
                        '<p>Ein Bereich bündelt die passenden Werkzeuge. Jede Zeile öffnet genau dieses Tool.</p>',
                    placement: 'top',
                    before: async () => {
                        const preferred =
                            document.querySelector('[data-portal-nav="unterricht"]') ||
                            document.querySelector(
                                '.dash-portal-shell__nav [data-portal-nav]:not([data-portal-nav="home"]):not([data-portal-nav="it-bereich"])'
                            );
                        const id = preferred ? preferred.getAttribute('data-portal-nav') : '';
                        if (id) clickPortalNav(id);
                        else ensurePortalHome();
                        await waitForSelector(
                            '.dash-portal-section[data-portal-section], .dash-portal-shell__main',
                            2000
                        );
                    }
                },
                {
                    id: 'help',
                    selector: '#appFooterHelpBtn, #siteCreditKurtrocks',
                    title: 'Hilfe immer griffbereit',
                    primaryLabel: 'Fertig',
                    bodyHtml:
                        '<p>Unten rechts: Fragezeichen → Anleitungen, Neuigkeiten, Feedback. In jedem Werkzeug gibt es zusätzlich eine kurze Point-and-Click-Anleitung für Lehrkräfte.</p>',
                    placement: 'top',
                    before: async () => {
                        ensurePortalHome();
                        await waitForSelector('#appFooterHelpBtn', 3000);
                        openFooterHelp();
                    }
                }
            ];
        }
    },
    {
        id: 'portal-schueler-einstieg',
        title: 'Dein Schulportal',
        shortLabel: 'Portal-Tour',
        description: 'Kurzer Einstieg für Schülerinnen und Schüler.',
        audience: ['schueler'],
        pages: ['dashboard'],
        triggers: ['first-run', 'manual', 'menu', 'deeplink'],
        storageKey: 'ms365-guide-portal-schueler-v1',
        href: 'index.html?guide=portal-schueler-einstieg',
        buildSteps() {
            return [
                {
                    id: 'hero',
                    selector: '.dash-portal-hero:not(.dash-portal-hero--section), #dashQuickApps',
                    title: 'Willkommen im Portal',
                    bodyHtml:
                        '<p>Hier findest du deine Schultools: Anträge, Termine, Schularbeiten und mehr – genau das, was die Schule freigegeben hat.</p>',
                    placement: 'bottom',
                    before: async () => {
                        ensurePortalHome();
                        await waitForSelector('.dash-portal-hero, #dashQuickApps', 2500);
                    }
                },
                {
                    id: 'apps',
                    selector: '.dash-portal-section[aria-label="Meine Apps"], #dashPortalBriefing:not([hidden])',
                    title: 'Deine Apps und Kacheln',
                    bodyHtml:
                        '<p>Oben siehst du, was ansteht. Darunter die Kurzliste <strong>Meine Apps</strong>. Ein Tipp öffnet das Werkzeug.</p>',
                    placement: 'top',
                    before: async () => {
                        ensurePortalHome();
                        await waitForSelector(
                            '.dash-portal-section[aria-label="Meine Apps"], #dashPortalBriefing',
                            4000
                        );
                    }
                },
                {
                    id: 'nav',
                    selector: '.dash-portal-shell__nav, [data-portal-nav]',
                    title: 'Bereiche links',
                    bodyHtml:
                        '<p>Über die Navigation wechselst du z. B. zu Anträgen oder Schulalltag. Am Handy öffnest du das Menü unten.</p>',
                    placement: 'right',
                    padding: 6,
                    before: async () => {
                        ensurePortalHome();
                        await waitForSelector('.dash-portal-shell__nav, [data-portal-nav]', 2000);
                    }
                },
                {
                    id: 'help',
                    selector: '#appFooterHelpBtn, #siteCreditKurtrocks',
                    title: 'Hilfe und Feedback',
                    primaryLabel: 'Fertig',
                    bodyHtml:
                        '<p>Unten rechts das Fragezeichen: Anleitungen erneut starten oder Feedback senden, wenn etwas unklar ist.</p>',
                    placement: 'top',
                    before: async () => {
                        ensurePortalHome();
                        await waitForSelector('#appFooterHelpBtn', 3000);
                        openFooterHelp();
                    }
                }
            ];
        }
    },
    {
        id: 'it-playbooks-finden',
        title: 'Playbooks finden',
        shortLabel: 'Playbooks',
        description: 'Wo die IT die Einrichtungs-Checklisten startet.',
        audience: ['it'],
        pages: ['dashboard'],
        triggers: ['manual', 'menu', 'deeplink', 'whats-new'],
        storageKey: 'ms365-guide-it-playbooks-v1',
        href: 'index.html?guide=it-playbooks-finden',
        buildSteps() {
            return [
                {
                    id: 'playbooks',
                    selector: '.dash-playbooks-wrap, #dashPlaybooks, [data-dash-playbooks]',
                    title: 'Playbooks = Checklisten',
                    bodyHtml:
                        '<p>Hier liegen die Einrichtungs-Pfade: Schuljahresstart, Blaupause, Freistellung, Schularbeiten, … Abhaken und Ready-Hinweise zeigen, was noch fehlt.</p>',
                    placement: 'bottom',
                    before: async () => {
                        await waitForSelector('.dash-playbooks-wrap, #dashPlaybooks', 3000);
                        try {
                            document.querySelector('.dash-playbooks-wrap')?.scrollIntoView({
                                block: 'center',
                                behavior: 'smooth'
                            });
                        } catch {
                            /* ignore */
                        }
                    }
                },
                {
                    id: 'stammdaten',
                    selector: 'a[href*="tenant.html"], #dashMainHeading, .dashboard-tasks',
                    title: 'Stammdaten und IT-Bereiche',
                    bodyHtml:
                        '<p>Stammdaten und Setup öffnen Sie über die IT-Bereiche bzw. die Stammdaten-Seite. Playbooks verlinken oft direkt dorthin.</p>',
                    placement: 'bottom'
                },
                {
                    id: 'help',
                    selector: '#appFooterHelpBtn, #siteCreditKurtrocks',
                    title: 'Anleitungen jederzeit',
                    primaryLabel: 'Fertig',
                    bodyHtml:
                        '<p>Unter dem Fragezeichen finden Sie geführte Anleitungen und können die IT-Tour erneut starten.</p>',
                    placement: 'top',
                    before: async () => {
                        await waitForSelector('#appFooterHelpBtn', 3000);
                        openFooterHelp();
                    }
                }
            ];
        }
    },
    {
        id: 'freistellung-schueler-bedienung',
        title: 'Freistellung beantragen',
        shortLabel: 'Freistellung',
        description: 'Point-and-Click: Antrag stellen und Status prüfen.',
        audience: ['schueler', 'lehrer', 'it'],
        pages: ['freistellung-planer'],
        triggers: ['manual', 'menu', 'deeplink', 'empty-state', 'whats-new'],
        storageKey: 'ms365-guide-freistellung-schueler-v1',
        href: 'tools/freistellung-planer.html?guide=freistellung-schueler-bedienung',
        buildSteps() {
            return [
                {
                    id: 'header',
                    selector: '.header-tool-indicator, .fr-page-header h1, .tool-workspace-head',
                    title: 'Freistellungen',
                    bodyHtml:
                        '<p>In diesem Werkzeug stellst du Freistellungsanträge und siehst den Status. Oben erkennst du immer, welches Tool offen ist.</p>',
                    placement: 'bottom',
                    before: async () => {
                        await waitForSelector('#frApp, .fr-shell, .tool-workspace-head', 4000);
                    }
                },
                {
                    id: 'nav',
                    selector: '.tool-view-nav, [data-fr-view]',
                    title: 'Ansichten',
                    bodyHtml:
                        '<p>Hier wechselst du zwischen Übersicht, neuem Antrag und weiteren Ansichten – je nachdem, was für dein Konto freigeschaltet ist.</p>',
                    placement: 'bottom',
                    before: async () => {
                        await waitForSelector('.tool-view-nav, [data-fr-view]', 4000);
                    }
                },
                {
                    id: 'antrag',
                    selector: '[data-fr-view="antrag"], #frView',
                    title: 'Neuer Antrag',
                    primaryLabel: 'Weiter',
                    bodyHtml:
                        '<p>Mit <strong>Neuer Antrag</strong> startest du. Formular ausfüllen, Nachweis falls nötig, absenden – die Genehmigung läuft über die Schule (oft Teams/Outlook).</p>',
                    placement: 'left',
                    before: async () => {
                        await waitForSelector('[data-fr-view="antrag"], #frView', 4000);
                    },
                    onPrimary: async () => {
                        clickFrView('antrag');
                        await waitForSelector('#frView, .fr-shell', 1500);
                    }
                },
                {
                    id: 'session',
                    selector: '.tool-workspace-context, .fr-nav__session, .fr-shell',
                    title: 'Dein Konto',
                    bodyHtml:
                        '<p>Hier siehst du Anmeldung und Klasse. Fehlt die Klasse, bitte Sekretariat oder IT – ohne Zuordnung kann der Antrag haken.</p>',
                    placement: 'bottom'
                },
                {
                    id: 'help',
                    selector: '#appFooterHelpBtn, .header-help-link, #siteCreditKurtrocks',
                    title: 'Noch unsicher?',
                    primaryLabel: 'Fertig',
                    bodyHtml:
                        '<p>Fragezeichen unten rechts → diese Anleitung erneut. Bei Problemen Feedback senden oder die Lehrkraft / IT fragen.</p>',
                    placement: 'top',
                    before: async () => {
                        await waitForSelector('#appFooterHelpBtn, .header-help-link', 3000);
                        openFooterHelp();
                    }
                }
            ];
        }
    },
    ...LEHRER_TOOL_GUIDED_TOURS
];

/** @type {Map<string, GuidedTourDefinition>} */
const BY_ID = new Map(GUIDED_TOURS.map((t) => [t.id, t]));

/**
 * @param {string} id
 */
export function getGuidedTourById(id) {
    const key = String(id || '').trim();
    return key ? BY_ID.get(key) || null : null;
}

export function listGuidedTourIds() {
    return GUIDED_TOURS.map((t) => t.id);
}

/**
 * @param {string} id
 */
export function hasGuidedTour(id) {
    return !!getGuidedTourById(id);
}

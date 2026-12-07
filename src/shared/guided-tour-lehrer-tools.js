/**
 * Guided Tours aus Lehrkraft-Sicht für die Alltags-Werkzeuge.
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

function clickAttr(attr, value) {
    if (!attr || value == null || value === '') return;
    try {
        const btn = document.querySelector('[' + attr + '="' + value + '"]');
        if (btn && typeof btn.click === 'function') btn.click();
    } catch {
        /* ignore */
    }
}

/**
 * Einheitliche Point-and-Click-Schritte für Lehrer-Tools.
 * @param {{
 *   appReady: string,
 *   purposeHtml: string,
 *   navBodyHtml?: string,
 *   ctaSelector: string,
 *   ctaTitle: string,
 *   ctaBodyHtml: string,
 *   ctaClickAttr?: string,
 *   ctaClickValue?: string,
 *   listSelector: string,
 *   listTitle: string,
 *   listBodyHtml: string,
 *   extraHelpHtml?: string
 * }} cfg
 */
function buildLehrerToolSteps(cfg) {
    const c = cfg || {};
    const appReady = String(c.appReady || '.header-tool-indicator');
    return [
        {
            id: 'tool',
            selector: '.header-tool-indicator, .header h1',
            title: 'Dieses Werkzeug',
            bodyHtml: '<p>' + String(c.purposeHtml || '') + '</p>',
            placement: 'bottom',
            before: async () => {
                await waitForSelector(appReady, 4500);
            }
        },
        {
            id: 'head',
            selector: '.tool-workspace-head, .header-tool-indicator',
            title: 'Arbeitskopf',
            bodyHtml:
                '<p>Oben stehen Titel und kurze Erklärung der aktuellen Ansicht. Rechts liegen typischerweise Aktualisieren und die Hauptaktion.</p>',
            placement: 'bottom',
            before: async () => {
                await waitForSelector('.tool-workspace-head, ' + appReady, 4000);
            }
        },
        {
            id: 'nav',
            selector: '.tool-view-nav, ' + String(c.ctaSelector || appReady),
            title: 'Ansichten',
            bodyHtml:
                '<p>' +
                String(
                    c.navBodyHtml ||
                        'Über die Leiste wechseln Sie zwischen Übersicht, Neu anlegen und weiteren Ansichten – nur was für Ihre Rolle freigeschaltet ist.'
                ) +
                '</p>',
            placement: 'bottom',
            before: async () => {
                await waitForSelector('.tool-view-nav, ' + String(c.ctaSelector || appReady), 4000);
            }
        },
        {
            id: 'cta',
            selector: String(c.ctaSelector || appReady),
            title: String(c.ctaTitle || 'Hauptaktion'),
            bodyHtml: '<p>' + String(c.ctaBodyHtml || '') + '</p>',
            placement: 'left',
            before: async () => {
                await waitForSelector(String(c.ctaSelector || appReady), 4000);
            },
            onPrimary: async () => {
                clickAttr(c.ctaClickAttr, c.ctaClickValue);
                // Häufige Alternativen: *-view-jump / *-go
                const attr = String(c.ctaClickAttr || '');
                if (attr.endsWith('-view')) {
                    clickAttr(attr.replace(/-view$/, '-view-jump'), c.ctaClickValue);
                    clickAttr(attr.replace(/-view$/, '-go'), c.ctaClickValue);
                }
                await waitForSelector(String(c.listSelector || appReady), 1500);
            }
        },
        {
            id: 'list',
            selector: String(c.listSelector || appReady),
            title: String(c.listTitle || 'Ihre Einträge'),
            bodyHtml: '<p>' + String(c.listBodyHtml || '') + '</p>',
            placement: 'top',
            before: async () => {
                await waitForSelector(String(c.listSelector || appReady), 4000);
            }
        },
        {
            id: 'help',
            selector: '#appFooterHelpBtn, .header-help-link, #siteCreditKurtrocks',
            title: 'Hilfe jederzeit',
            primaryLabel: 'Fertig',
            bodyHtml:
                '<p>Fragezeichen unten rechts → <strong>Anleitungen</strong> startet diese Tour erneut. Unklarheiten bitte als Feedback senden' +
                (c.extraHelpHtml ? ' – ' + String(c.extraHelpHtml) : '') +
                '.</p>',
            placement: 'top',
            before: async () => {
                await waitForSelector('#appFooterHelpBtn, .header-help-link', 3000);
                openFooterHelp();
            }
        }
    ];
}

/**
 * @param {object} meta
 * @param {Parameters<typeof buildLehrerToolSteps>[0]} steps
 */
function defineLehrerToolTour(meta, steps) {
    const page = String(meta.page || '').trim();
    const id = String(meta.id || '').trim();
    return {
        id,
        title: meta.title,
        shortLabel: meta.shortLabel || meta.title,
        description: meta.description || '',
        audience: meta.audience || ['lehrer'],
        pages: [page],
        triggers: meta.triggers || ['manual', 'menu', 'deeplink', 'empty-state', 'whats-new'],
        storageKey: meta.storageKey || 'ms365-guide-' + id + '-v1',
        href: meta.href || ('tools/' + page + '.html?guide=' + id),
        buildSteps() {
            return buildLehrerToolSteps(steps);
        }
    };
}

/** @type {import('./guided-tour-registry.js').GuidedTourDefinition[]} */
export const LEHRER_TOOL_GUIDED_TOURS = [
    defineLehrerToolTour(
        {
            id: 'lehrer-freistellung-bedienung',
            title: 'Freistellungen (Lehrkraft)',
            shortLabel: 'Freistellung',
            description: 'Anträge prüfen, genehmigen und den Stand im Blick behalten.',
            page: 'lehrer-freistellung-planer'
        },
        {
            appReady: '#lfrApp, .fr-shell, .tool-workspace-head',
            purposeHtml:
                'Hier bearbeiten Sie Freistellungen aus Lehrkraft-/KV-/Direktionssicht: offene Anträge, Kalender und Freigaben.',
            ctaSelector: '[data-lfr-view="antrag"], [data-lfr-view], .tool-view-nav',
            ctaTitle: 'Antrag oder Freigabe',
            ctaBodyHtml:
                'Je nach Rolle legen Sie selbst einen Antrag an oder öffnen die Freigabe-Ansicht. Genehmigungen laufen oft über Teams/Outlook (Approvals).',
            ctaClickAttr: 'data-lfr-view',
            ctaClickValue: 'antrag',
            listSelector: '#lfrApp .fr-main, .fr-view, .tool-view-nav',
            listTitle: 'Liste und Status',
            listBodyHtml:
                'In der Übersicht sehen Sie Status und Details. Ein Eintrag öffnet die Detailansicht mit den nächsten Schritten.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'schulaktivitaeten-lehrer-bedienung',
            title: 'Schulaktivitäten',
            shortLabel: 'Aktivitäten',
            description: 'Aktivität anlegen, genehmigen lassen, Überblick behalten.',
            page: 'schulaktivitaeten-planer'
        },
        {
            appReady: '#aktApp, .akt-shell, .tool-workspace-head',
            purposeHtml:
                'Schulaktivitäten planen und begleiten: Antrag, Übersicht und Freigaben in einem ruhigen Planer.',
            ctaSelector: '[data-akt-view="antrag"], [data-akt-view-jump="antrag"], .tool-view-nav',
            ctaTitle: 'Neue Aktivität',
            ctaBodyHtml:
                'Mit <strong>Neue Aktivität</strong> / Antrag starten Sie. Pflichtfelder ausfüllen, absenden – die Schule prüft danach den Antrag.',
            ctaClickAttr: 'data-akt-view',
            ctaClickValue: 'antrag',
            listSelector: '[data-akt-view="liste"], #aktApp .akt-main, .tool-view-nav',
            listTitle: 'Ihre Aktivitäten',
            listBodyHtml:
                'Die Liste zeigt den Stand. Darüber wechseln Sie zu Kalender oder weiteren Ansichten, wenn freigeschaltet.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'schularbeiten-lehrer-bedienung',
            title: 'Schularbeiten planen',
            shortLabel: 'Schularbeiten',
            description: 'Termine eintragen, filtern, Kalender und Liste nutzen.',
            page: 'schularbeiten-planer'
        },
        {
            appReady: '#saApp, .sa-shell, .tool-workspace-head',
            purposeHtml:
                'Schularbeiten und Prüfungen für Ihre Klassen eintragen und den Überblick über Termine behalten.',
            navBodyHtml:
                'Liste, Kalender und Neu liegen in der Ansichtsleiste. Filter grenzen nach Klasse oder Zeitraum ein.',
            ctaSelector: '[data-sa-view="neu"], .sa-top__cta, .tool-view-nav',
            ctaTitle: 'Neue Schularbeit',
            ctaBodyHtml:
                'Hier legen Sie eine neue Schularbeit an: Klasse, Fach, Termin, Hinweise. Speichern übernimmt sie in Liste und Kalender.',
            ctaClickAttr: 'data-sa-view',
            ctaClickValue: 'neu',
            listSelector: '[data-sa-view="liste"], [data-sa-view="kalender"], [data-sa-filters], #saApp',
            listTitle: 'Liste und Kalender',
            listBodyHtml:
                'Wechseln Sie zwischen Liste und Kalender. Filter helfen, wenn viele Termine anstehen.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'elternbrief-lehrer-bedienung',
            title: 'Elternbrief',
            shortLabel: 'Elternbrief',
            description: 'Brief anlegen, Links verteilen, Rücklauf prüfen.',
            page: 'elternbrief'
        },
        {
            appReady: '#ebApp, .eb-shell, .tool-workspace-head',
            purposeHtml:
                'Elternbriefe erstellen und über sichere Links an Klassen oder Gruppen verteilen.',
            ctaSelector: '[data-eb-view="neu"], .tool-view-nav',
            ctaTitle: 'Neuen Brief anlegen',
            ctaBodyHtml:
                'Mit <strong>Neu</strong> starten Sie Text und Empfänger. Danach erzeugen Sie den Link für die Eltern.',
            ctaClickAttr: 'data-eb-view',
            ctaClickValue: 'neu',
            listSelector: '[data-eb-view="liste"], [data-eb-view="links"], #ebApp',
            listTitle: 'Briefe und Links',
            listBodyHtml:
                'Unter Liste und Links finden Sie bestehende Briefe, Kopier-Links und den Stand der Rückläufe.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'einsammler-lehrer-bedienung',
            title: 'Einsammler',
            shortLabel: 'Einsammler',
            description: 'Rückmeldungen oder Unterlagen strukturiert einsammeln.',
            page: 'einsammler'
        },
        {
            appReady: '#einApp, .ein-shell, .tool-workspace-head',
            purposeHtml:
                'Mit dem Einsammler holen Sie Antworten oder Unterlagen von Klassen/Eltern strukturiert ein.',
            ctaSelector: '[data-ein-view="neu"], .tool-view-nav',
            ctaTitle: 'Neuen Vorgang',
            ctaBodyHtml:
                'Legen Sie einen Vorgang an, formulieren Sie die Fragen und teilen Sie den Link. Antworten landen in der Übersicht.',
            ctaClickAttr: 'data-ein-view',
            ctaClickValue: 'neu',
            listSelector: '[data-ein-view="liste"], [data-ein-view="detail"], #einApp',
            listTitle: 'Vorgänge und Antworten',
            listBodyHtml:
                'Die Liste zeigt alle Vorgänge. Ein Klick öffnet Detail und eingehende Antworten.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'krankmeldung-lehrer-bedienung',
            title: 'Krankmeldungen',
            shortLabel: 'Krankmeldung',
            description: 'Meldungen sehen, manuell nachtragen, Inbox abarbeiten.',
            page: 'krankmeldung'
        },
        {
            appReady: '#kmApp, .km-shell, .tool-workspace-head',
            purposeHtml:
                'Krankmeldungen der Schule einsehen und bei Bedarf manuell nachtragen.',
            ctaSelector: '[data-km-view="neu"], .tool-view-nav',
            ctaTitle: 'Manuell melden',
            ctaBodyHtml:
                'Fehlt eine Meldung, tragen Sie sie hier nach. Sonst arbeiten Sie die Inbox der eingegangenen Meldungen ab.',
            ctaClickAttr: 'data-km-view',
            ctaClickValue: 'neu',
            listSelector: '[data-km-view="inbox"], .km-table, #kmApp .km-main, #kmApp',
            listTitle: 'Inbox',
            listBodyHtml:
                'Die Inbox bzw. Tabelle listet aktuelle Meldungen. Filtern und öffnen Sie Einträge für Details.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'termine-lehrer-bedienung',
            title: 'Kalender und Termine',
            shortLabel: 'Termine',
            description: 'Schultermine anlegen und im Kalender behalten.',
            page: 'termine-hub'
        },
        {
            appReady: '#thApp, .ag-shell, .tool-workspace-head',
            purposeHtml:
                'Zentrale Terminübersicht der Schule: Kalender, Listen und neue Termine an einem Ort.',
            ctaSelector: '[data-th-view="neu"], [data-th-go="neu"], .tool-view-nav',
            ctaTitle: 'Neuer Termin',
            ctaBodyHtml:
                'Legen Sie einen Termin an (Titel, Zeitraum, Zielgruppe). Danach erscheint er im Kalender.',
            ctaClickAttr: 'data-th-view',
            ctaClickValue: 'neu',
            listSelector: '[data-th-view="kalender"], [data-th-mode], [data-th-refresh], #thApp',
            listTitle: 'Kalender',
            listBodyHtml:
                'Im Kalender wechseln Sie Ansichten und aktualisieren die Daten. Ein Termin-Klick zeigt Details.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'technik-lehrer-bedienung',
            title: 'Technik-Meldungen',
            shortLabel: 'Technik',
            description: 'Störung oder Wunsch melden und den Stand verfolgen.',
            page: 'technik-meldungen'
        },
        {
            appReady: '#tmApp, .ag-shell, .tool-workspace-head',
            purposeHtml:
                'Technikprobleme und Wünsche melden – die Schul-IT sieht den Eingang und den Status.',
            ctaSelector: '[data-ag-view="neu"], [data-ag-go="neu"], .tool-view-nav',
            ctaTitle: 'Neue Meldung',
            ctaBodyHtml:
                'Kurz beschreiben, Ort/Gerät angeben, absenden. Danach verfolgen Sie den Status unter Meine Meldungen.',
            ctaClickAttr: 'data-ag-view',
            ctaClickValue: 'neu',
            listSelector: '[data-ag-view="uebersicht"], [data-ag-view="zugaenge"], #tmApp',
            listTitle: 'Meine Meldungen',
            listBodyHtml:
                'Die Übersicht zeigt Ihre Meldungen und den Bearbeitungsstand. Zugänge nur, wenn freigeschaltet.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'srdp-lehrer-bedienung',
            title: 'sRDP-Anmeldungen',
            shortLabel: 'sRDP',
            description: 'Prüfungen und Klassenanmeldungen im Überblick.',
            page: 'srdp-anmeldung'
        },
        {
            appReady: '#srdpApp, .srdp-shell, .tool-workspace-head',
            purposeHtml:
                'sRDP-Anmeldungen begleiten: Ihre Prüfungen, Ihre Klasse und die Gesamtliste.',
            navBodyHtml:
                'Lehrkräfte nutzen vor allem „Meine Prüfungen“, „Meine Klasse“ und die Liste – nicht den Schüler-Antrag.',
            ctaSelector: '[data-srdp-view="meine-pruefungen"], [data-srdp-view="meine-klasse"], .tool-view-nav',
            ctaTitle: 'Meine Prüfungen / Klasse',
            ctaBodyHtml:
                'Öffnen Sie Ihre Prüfungen oder Klassenübersicht, um Anmeldungen und Status zu prüfen.',
            ctaClickAttr: 'data-srdp-view',
            ctaClickValue: 'meine-pruefungen',
            listSelector: '[data-srdp-view="liste"], [data-srdp-open-detail], #srdpApp',
            listTitle: 'Anmeldungen',
            listBodyHtml:
                'Die Liste bündelt Anmeldungen. Details öffnen Sie mit einem Klick auf den Eintrag.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'projektwochen-lehrer-bedienung',
            title: 'Projektwochen',
            shortLabel: 'Projektwochen',
            description: 'Angebot anlegen, Plan sehen, Buchungen begleiten.',
            page: 'projektwochen'
        },
        {
            appReady: '#pwApp, .pw-shell, .tool-workspace-head',
            purposeHtml:
                'Projektwochen-Angebote planen und den Belegungsplan im Blick behalten.',
            ctaSelector: '[data-pw-view="neu"], .tool-view-nav',
            ctaTitle: 'Neues Angebot',
            ctaBodyHtml:
                'Legen Sie ein Angebot an (Titel, Plätze, Zeiten). Danach erscheint es unter Meine Angebote und im Plan.',
            ctaClickAttr: 'data-pw-view',
            ctaClickValue: 'neu',
            listSelector: '[data-pw-view="plan"], [data-pw-view="meine"], [data-pw-detail], #pwApp',
            listTitle: 'Plan und Angebote',
            listBodyHtml:
                'Plan und „Meine Angebote“ zeigen Belegung und Details. Ein Eintrag öffnet die Detailansicht.'
        }
    ),
    defineLehrerToolTour(
        {
            id: 'foerderkurse-lehrer-bedienung',
            title: 'Förderkurse',
            shortLabel: 'Förderkurse',
            description: 'Kurs beantragen und eigene Anträge verfolgen.',
            page: 'foerderkurse-planer'
        },
        {
            appReady: '#fkApp, .fk-shell, .tool-workspace-head',
            purposeHtml:
                'Förderkurse beantragen und den Verlauf Ihrer Anträge verfolgen.',
            ctaSelector: '[data-fk-nav="antrag"], [data-fk-view-jump="antrag"], .tool-view-nav',
            ctaTitle: 'Kurs beantragen',
            ctaBodyHtml:
                'Über Antrag starten Sie. Angaben prüfen, absenden – danach sehen Sie den Status unter Meine Anträge.',
            ctaClickAttr: 'data-fk-nav',
            ctaClickValue: 'antrag',
            listSelector: '[data-fk-nav="meine"], [data-fk-nav="liste"], [data-fk-open], #fkApp',
            listTitle: 'Meine Anträge',
            listBodyHtml:
                'Meine Anträge und die Liste zeigen den Stand. Details öffnen Sie über den jeweiligen Eintrag.'
        }
    )
];

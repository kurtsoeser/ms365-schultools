import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createContext, runInContext } from 'node:vm';
import { describe, expect, it } from 'vitest';

const projectRoot = join(dirname(fileURLToPath(import.meta.url)), '..');

function read(rel) {
    return readFileSync(join(projectRoot, rel), 'utf8');
}

function loadHelpApi() {
    const code = read('src/shared/help-page.js');
    const sandbox = {
        console,
        document: {
            readyState: 'complete',
            body: null,
            getElementById() {
                return null;
            },
            addEventListener() {}
        }
    };
    sandbox.window = sandbox;
    const ctx = createContext(sandbox);
    runInContext(code, ctx);
    return sandbox.ms365HelpPage;
}

describe('Hilfe-Seite', () => {
    it('bewahrt die bestehenden Sprungmarken und ergänzt Suche plus Datenschutz', () => {
        const html = read('hilfe.html');
        const requiredIds = [
            'grundprinzip',
            'datenspeicher',
            'voraussetzungen',
            'tool-tenant',
            'tool-kursteams',
            'tool-kursteam-einzeln',
            'tool-kursteam-templates',
            'tool-jahrgang',
            'tool-arge',
            'tool-slg',
            'tool-verwaltung',
            'tool-klassenvorstaende',
            'tool-wtg',
            'tool-personen-verwaltung',
            'tool-eltern-verteiler',
            'tool-teams-archiv',
            'tool-schuljahr',
            'tool-klassen-umbenennen',
            'tool-gruppenerstellung',
            'tool-gaeste-verwalten',
            'windows-cmd',
            'datenschutz',
            'schnellstart',
            'tool-schulregister',
            'faq',
            'hinweise',
            'tool-postfaecher',
            'tool-verteilerlisten',
            'tool-intranet',
            'tool-lehrerliste',
            'tool-schultermine',
            'tool-sharepoint-website',
            'tool-sharepoint-teilen',
            'tool-leere-gruppen',
            'tool-onenote-verteilung',
            'tool-schulstruktur',
            'helpSearch',
            'helpRoot'
        ];
        requiredIds.forEach(function (id) {
            expect(html, 'fehlende id ' + id).toContain('id="' + id + '"');
        });
        expect(html).toContain('src="src/shared/help-page.js"');
        expect(html).toContain('data-help-article');
        expect(html).toContain('data-help-faq');
        expect(html).toContain('Browser-Backup');
        expect(html).toContain('Wie läuft „Speichern“ mit der IT-Sicherungsbibliothek ab?');
        expect(html).toContain('Remote prüfen');
        expect(html).toContain('Upload verifizieren');
        expect(html).toContain('Verantwortliche im Sinne der DSGVO');
        expect(html).toContain('Mark of the Web');
        expect(html).toContain('privacy-copy:help-core:start');
        expect(html).toContain('Betreiber-Dienste');
        expect(html).not.toContain('Es gibt keinen App-Server dieser Software');
    });

    it('deckt die Dashboard-Werkzeuge in der Hilfe ab', () => {
        const html = read('hilfe.html');
        const index = read('index.html');
        const toolIds = [...new Set(
            [...index.matchAll(/data-tool-id="([^"]+)"/g)]
                .map((m) => m[1])
                .filter((id) => /^[a-z0-9-]+$/.test(id))
        )];
        expect(toolIds.length).toBeGreaterThan(10);
        const helpAnchors = {
            jahrgang: 'tool-jahrgang',
            'klassen-merge': 'tool-klassen-merge',
            kursteams: 'tool-kursteams',
            'kursteam-einzeln': 'tool-kursteam-einzeln',
            'kursteam-templates': 'tool-kursteam-templates',
            'arge-fachgruppen': 'tool-arge',
            diplomarbeiten: 'tool-diplomarbeiten',
            spielwiesen: 'tool-spielwiesen',
            klassenchats: 'tool-klassenchats',
            'personen-verwaltung': 'tool-personen-verwaltung',
            lizenzverwaltung: 'tool-lizenzverwaltung',
            'namenskonvention-audit': 'tool-namenskonvention-audit',
            'gaeste-verwalten': 'tool-gaeste-verwalten',
            slg: 'tool-slg',
            'slg-schueler': 'tool-slg',
            'slg-lehrer': 'tool-slg',
            verwaltung: 'tool-verwaltung',
            klassenvorstaende: 'tool-klassenvorstaende',
            'organisations-assistent': 'tool-schuljahr',
            postfaecher: 'tool-postfaecher',
            verteilerlisten: 'tool-verteilerlisten',
            'eltern-verteiler': 'tool-eltern-verteiler',
            'elternsprechtag-bookings': 'tool-elternsprechtag-bookings',
            'sharepoint-intranet-hub': 'tool-intranet',
            'sharepoint-liste-lehrer': 'tool-lehrerliste',
            'sharepoint-liste-schultermine': 'tool-schultermine',
            'sharepoint-liste-schularbeiten': 'tool-schularbeiten-listen',
            'sharepoint-liste-schulaktivitaeten': 'tool-schulaktivitaeten-listen',
            'sharepoint-liste-projektwochen': 'tool-projektwochen-listen',
            projektwochen: 'tool-projektwochen',
            'sharepoint-liste-srdp': 'tool-srdp-anmeldung',
            'schularbeiten-planer': 'tool-schularbeiten-planer',
            'schulaktivitaeten-planer': 'tool-schulaktivitaeten-planer',
            'schulaktivitaeten-setup': 'tool-schulaktivitaeten-setup',
            'pa-schularbeiten-mail': 'tool-pa-schularbeiten-mail',
            'pa-projektwochen-mail': 'tool-pa-projektwochen-mail',
            'pa-erst-setup': 'tool-pa-erst-setup',
            'freistellung-setup': 'tool-freistellung',
            'freistellung-planer': 'tool-freistellung-planer',
            'lehrer-freistellung-planer': 'tool-lehrer-freistellung-planer',
            'lehrer-freistellung-setup': 'tool-lehrer-freistellung-setup',
            'pa-termine-sync': 'tool-pa-termine-sync',
            'pa-antraege': 'tool-pa-antraege',
            'pa-seminar': 'tool-pa-seminar',
            'pa-gast-erinnerung': 'tool-pa-gast',
            'pa-diplom-ordner': 'tool-pa-diplom',
            'pa-schilf': 'tool-pa-schilf',
            'power-automate-rezepte': 'tool-power-automate',
            gruppenerstellung: 'tool-gruppenerstellung',
            'weitere-teams-gruppen': 'tool-wtg',
            'sharepoint-mandant-website': 'tool-sharepoint-website',
            'sharepoint-mandant-teilen': 'tool-sharepoint-teilen',
            'schulstruktur-sync': 'tool-schulstruktur',
            datenhygiene: 'tool-datenhygiene',
            'stammdaten-uebergabe': 'tool-stammdaten-uebergabe',
            'it-berechtigungen': 'tool-it-berechtigungen',
            'stammdaten-backup-abgleich': 'tool-stammdaten-uebergabe',
            'webuntis-stammdaten-import': 'tool-schulregister',
            'cleanup-playbook': 'tool-cleanup-playbook',
            'cleanup-playbook-schuljahr': 'tool-cleanup-playbook',
            'datei-migration': 'tool-datei-migration',
            'nextcloud-teams-migrate': 'tool-nextcloud-teams-migrate',
            'leere-gruppen-report': 'tool-leere-gruppen',
            'teams-archiv': 'tool-teams-archiv',
            'onenote-verteilung': 'tool-onenote-verteilung',
            'schueler-lifecycle': 'tool-schueler-lifecycle',
            'playbook-schuljahresstart': 'tool-playbook-schuljahresstart',
            'playbook-daten-import-verknuepfen': 'tool-playbook-daten-import-verknuepfen',
            'bildungsportal-stammdaten': 'tool-bildungsportal-stammdaten',
            'playbook-intranet': 'tool-playbook-intranet',
            'playbook-eltern': 'tool-playbook-eltern',
            'playbook-elternsprechtag': 'tool-playbook-elternsprechtag',
            'playbook-schularbeiten-planer': 'tool-playbook-schularbeiten-planer',
            'playbook-freistellungen': 'tool-playbook-freistellungen',
            'playbook-kursteams': 'tool-playbook-kursteams',
            'webuntis-sync-monitor': 'tool-webuntis-sync-monitor',
            'raeume-ressourcen': 'tool-raeume-ressourcen',
            'kalender-postfaecher': 'tool-kalender-postfaecher',
            'sharepoint-liste-vertretung': 'tool-vertretung',
            'schul-baseline': 'tool-schul-baseline',
            'klassen-umbenennen': 'tool-klassen-umbenennen',
            'unterrichtsteams-katalog': 'tool-unterrichtsteams-katalog',
            'sharepoint-liste-stammdaten': 'tool-stammdaten-listen',
            datenlandkarte: 'tool-datenlandkarte',
            schulgraph: 'tool-schulgraph',
            schulsprecherwahl: 'tool-schulsprecherwahl',
            'wahlfach-zuteilung': 'tool-wahlfach-zuteilung',
            'sharepoint-liste-wahlfach': 'tool-wahlfach-zuteilung',
            einsammler: 'tool-einsammler',
            'sharepoint-liste-einsammler': 'tool-einsammler',
            elternbrief: 'tool-elternbrief',
            'sharepoint-liste-elternbrief': 'tool-elternbrief',
            krankmeldung: 'tool-krankmeldung',
            'sharepoint-liste-krankmeldung': 'tool-krankmeldung',
            'kollegium-umfragen': 'tool-kollegium-umfragen',
            'sharepoint-liste-kollegium-umfragen': 'tool-kollegium-umfragen',
            ausgaben: 'tool-ausgaben',
            'sharepoint-liste-ausgaben': 'tool-ausgaben',
            'termine-hub': 'tool-termine-hub',
            aufgaben: 'tool-aufgaben',
            'sharepoint-liste-aufgaben': 'tool-aufgaben',
            'technik-meldungen': 'tool-technik-meldungen',
            'sharepoint-liste-technik-meldungen': 'tool-technik-meldungen',
            raumplan: 'tool-raumplan',
            'sharepoint-liste-raumplan': 'tool-raumplan',
            'teams-antrag': 'tool-teams-antrag',
            'sharepoint-liste-teams-antrag': 'tool-teams-antrag',
            'teams-kanaele-bulk': 'tool-teams-kanaele-bulk',
            'srdp-anmeldung': 'tool-srdp-anmeldung',
            'playbook-srdp': 'tool-playbook-srdp',
            'srdp-mail-setup': 'tool-srdp-anmeldung',
            'wahlfach-anmeldung': 'tool-wahlfach-zuteilung',
            'schueler-stammdaten-portal': 'tool-schueler-stammdaten-portal',
            'schul-organigramm': 'tool-schul-organigramm'
        };
        toolIds.forEach(function (id) {
            const anchor = helpAnchors[id];
            expect(anchor, 'kein Hilfe-Anker für Dashboard-Tool ' + id).toBeTruthy();
            expect(html).toContain('id="' + anchor + '"');
        });
    });

    it('filtert Abschnitte über die Volltextsuche', () => {
        const api = loadHelpApi();
        expect(api.normalizeQuery('  Eltern   Verteiler ')).toBe('eltern verteiler');

        const eltern = {
            getAttribute(name) {
                return name === 'data-search' ? 'eltern verteiler gal' : '';
            },
            textContent: 'Eltern-Verteiler Exchange'
        };
        const kurse = {
            getAttribute(name) {
                return name === 'data-search' ? 'kursteam stundenplan' : '';
            },
            textContent: 'Unterrichtsteams anlegen'
        };
        expect(api.matchesQuery(eltern, 'eltern')).toBe(true);
        expect(api.matchesQuery(kurse, 'eltern')).toBe(false);
        expect(api.matchesQuery(kurse, '')).toBe(true);
    });

    it('öffnet Hilfe im selben Tab, ohne target=_blank', () => {
        const files = [
            'index.html',
            'tenant.html',
            'tools/kursteams.html',
            'tools/organisations-assistent.html'
        ];
        files.forEach(function (rel) {
            const html = read(rel);
            const helpLinks = [...html.matchAll(/<a href="[^"]*hilfe\.html[^"]*"[^>]*>/g)].map((m) => m[0]);
            expect(helpLinks.length, 'kein Hilfe-Link in ' + rel).toBeGreaterThan(0);
            helpLinks.forEach(function (tag) {
                expect(tag, rel + ': ' + tag).not.toMatch(/target="_blank"/);
            });
        });
        const gate = read('src/shared/pin-gate.js');
        expect(gate).toContain('isHelpPage');
        expect(gate).toContain('hilfe\\.html');
    });
});

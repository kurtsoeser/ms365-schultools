import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildIdentity } from '../src/shared/identity-resolver.js';
import {
    buildProcessChain,
    canSeeDetail,
    renderNoAccessDetail,
    renderProcessChain
} from '../src/shared/prozesskette.js';
import { renderFreistellungDrawer } from '../src/tools/freistellung-planer/freistellung-planer-detail-ui.js';

const identities = {
    schuelerin: buildIdentity({
        user: { email: 'lena@schule.at' },
        loggedIn: true,
        stammdaten: { student: true, studentClass: '5AHK' }
    }),
    kv: buildIdentity({
        user: { email: 'huber@schule.at' },
        loggedIn: true,
        stammdaten: { teacher: true, kvClasses: ['5AHK'] }
    }),
    lehrer: buildIdentity({
        user: { email: 'novak@schule.at' },
        loggedIn: true,
        stammdaten: { teacher: true }
    }),
    direktion: buildIdentity({
        user: { email: 'direktion@schule.at' },
        loggedIn: true,
        personRoles: { direktion: true }
    }),
    verwaltung: buildIdentity({
        user: { email: 'office@schule.at' },
        loggedIn: true,
        personRoles: { verwaltung: true }
    }),
    it: buildIdentity({ user: { email: 'it@schule.at' }, loggedIn: true, globalAdmin: true }),
    unbekannt: buildIdentity({ user: { email: 'neu@schule.at' }, loggedIn: true })
};

describe('Prozessketten je Workflow', () => {
    it('Freistellung ausstehend: KV/Direktion aktuell, Entscheidung offen', () => {
        const c = buildProcessChain('freistellungen', {
            status: 'Ausstehend',
            beginn: '2026-12-18'
        });
        expect(c.statusLabel).toContain('Wartet auf Entscheidung');
        expect(c.steps.map((s) => s.state)).toEqual(['done', 'current', 'open', 'open']);
        expect(c.responsible).toContain('Klassenvorstand');
        expect(c.realFlow).toContain('SharePoint');
    });

    it('Freistellung genehmigt mit KV-Freigabe: Direktion entscheidet nicht mehr', () => {
        const c = buildProcessChain('freistellungen', {
            status: 'Genehmigt',
            genehmigtVonKv: 'Huber',
            genehmigtAmKv: '2026-12-17',
            beginn: '2026-12-18'
        });
        expect(c.steps.at(-1).state).toBe('current');
        expect(c.nextAction).toContain('kein Schritt offen'.toLowerCase().slice(0, 0) + 'Kein Schritt offen');
    });

    it('Krankmeldung neu: Verwaltung zuständig', () => {
        const c = buildProcessChain('krankmeldungen', { status: 'neu', gemeldetAm: '2026-12-17' });
        expect(c.responsible).toBe('Verwaltung');
        expect(c.steps[1].state).toBe('current');
        expect(c.realFlow).toContain('nur die Anzahl');
    });

    it('Elternbrief Entwurf und gesendet', () => {
        expect(buildProcessChain('elternbrief', { status: 'entwurf' }).nextAction).toContain(
            'Senden freigeben'
        );
        const sent = buildProcessChain('elternbrief', {
            status: 'gesendet',
            empfaengerGesamt: 10,
            gelesen: 4,
            faelligAm: '2026-12-20'
        });
        expect(sent.steps[2].state).toBe('current');
        expect(sent.realFlow).toContain('automatischer Versand findet nicht statt');
    });

    it('Einsammler aktiv und geschlossen', () => {
        expect(buildProcessChain('einsammler', { status: 'aktiv' }).statusLabel).toContain('Aktiv');
        expect(buildProcessChain('einsammler', { status: 'geschlossen' }).nextAction).toContain(
            'Kein Schritt offen'
        );
    });

    it('Schulaktivität KV-Stellungnahme und Nachforderung', () => {
        expect(
            buildProcessChain('schulaktivitaeten', { status: 'kv_stellungnahme' }).responsible
        ).toBe('Klassenvorstand');
        expect(buildProcessChain('schulaktivitaeten', { status: 'nachforderung' }).responsible).toBe(
            'Lehrkraft'
        );
        expect(buildProcessChain('schulaktivitaeten', { status: 'beantragt' }).responsible).toBe(
            'Direktion'
        );
    });

    it('Schularbeit beantragt und fixiert', () => {
        expect(buildProcessChain('schularbeiten', { status: 'beantragt', datum: '2027-01-14' }).steps[1].state).toBe(
            'current'
        );
        expect(buildProcessChain('schularbeiten', { status: 'fixiert', datum: '2027-01-14' }).statusLabel).toBe(
            'Fixiert'
        );
    });

    it('Aufgaben und Technik offen/in Arbeit/erledigt', () => {
        expect(buildProcessChain('aufgaben', { status: 'offen', zuweisungName: 'Huber' }).responsible).toBe(
            'Huber'
        );
        expect(buildProcessChain('technik', { status: 'in_arbeit' }).responsible).toBe('IT');
        expect(buildProcessChain('technik', { status: 'erledigt' }).nextAction).toContain(
            'Kein Schritt offen'
        );
    });
});

describe('Rechte zentral im Detail', () => {
    const frLena = {
        itemId: 'fr1',
        klasse: '5AHK',
        status: 'Ausstehend',
        authorEmail: 'lena@schule.at'
    };
    const frLehrer = {
        itemId: 'fr2',
        klasse: '',
        status: 'Ausstehend',
        authorEmail: 'huber@schule.at'
    };
    const frFremd = {
        itemId: 'fr3',
        klasse: '8A',
        status: 'Ausstehend',
        authorEmail: 'fremd@schule.at'
    };

    it('Schülerin nur eigene Freistellung, keine Lehrer-/Fremd-Freistellung', () => {
        expect(canSeeDetail(identities.schuelerin, 'freistellungen', frLena)).toBe(true);
        expect(canSeeDetail(identities.schuelerin, 'freistellungen', frLehrer)).toBe(false);
        expect(canSeeDetail(identities.schuelerin, 'freistellungen', frFremd)).toBe(false);
    });

    it('KV eigene Klasse, Direktion gesamt, Verwaltung keine Genehmigung/kein Detail', () => {
        expect(canSeeDetail(identities.kv, 'freistellungen', frLena)).toBe(true);
        expect(canSeeDetail(identities.kv, 'freistellungen', frFremd)).toBe(false);
        expect(canSeeDetail(identities.direktion, 'freistellungen', frFremd)).toBe(true);
        expect(canSeeDetail(identities.verwaltung, 'freistellungen', frLena)).toBe(false);
    });

    it('Direktion Krankmeldung nur Anzahl: kein Detail; Verwaltung ja', () => {
        const km = { id: 'km1', klasseCode: '5AHK', status: 'neu', gemeldetVonEmail: 'eltern@x.at' };
        expect(canSeeDetail(identities.direktion, 'krankmeldungen', km)).toBe(false);
        expect(canSeeDetail(identities.verwaltung, 'krankmeldungen', km)).toBe(true);
        expect(canSeeDetail(identities.kv, 'krankmeldungen', km)).toBe(true);
    });

    it('Aufgaben nur Zuständige/Ersteller, Technik IT oder Melder, unbekannt fail-closed', () => {
        const af = { id: 'a1', status: 'offen', zuweisungEmail: 'huber@schule.at', erstelltVonEmail: 'direktion@schule.at' };
        expect(canSeeDetail(identities.kv, 'aufgaben', af)).toBe(true);
        expect(canSeeDetail(identities.lehrer, 'aufgaben', af)).toBe(false);
        const tm = { id: 't1', status: 'offen', melderEmail: 'novak@schule.at' };
        expect(canSeeDetail(identities.it, 'technik', tm)).toBe(true);
        expect(canSeeDetail(identities.lehrer, 'technik', tm)).toBe(true);
        expect(canSeeDetail(identities.schuelerin, 'technik', tm)).toBe(false);
        expect(canSeeDetail(identities.unbekannt, 'freistellungen', frLena)).toBe(false);
        expect(canSeeDetail(null, 'freistellungen', frLena)).toBe(false);
    });

    it('Fremd-Link rendert Kein Zugriff ohne Daten', () => {
        const html = renderProcessChain(identities.schuelerin, 'freistellungen', {
            ...frLehrer,
            schuelerName: 'Mag. Thomas Huber'
        });
        expect(html).toContain('Kein Zugriff');
        expect(html).not.toContain('Huber');
        expect(renderNoAccessDetail({ backHref: 'liste.html' })).toContain('Zurück zur Übersicht');
    });

    it('Eigene Ansicht rendert Kette, nächste Aktion und ehrlichen Praxis-Hinweis', () => {
        const html = renderProcessChain(identities.schuelerin, 'freistellungen', frLena);
        expect(html).toContain('So läuft der Prozess');
        expect(html).toContain('Nächster Schritt');
        expect(html).toContain('In der echten Schule');
        expect(html).not.toContain('Vertretung');
    });
});

describe('Einbindung in Live-Detailansichten', () => {
    it('Freistellung-Drawer zeigt Kette; Schülerin ohne KV-E-Mail/Entscheiden', () => {
        const item = {
            itemId: 'fr1',
            schuelerName: 'Lena Steiner',
            klasse: '5AHK',
            status: 'Ausstehend',
            beginn: '2026-12-18',
            ende: '2026-12-18',
            dayCount: 1,
            kvName: 'Huber',
            kvEmail: 'huber@schule.at',
            authorName: 'Lena Steiner',
            authorEmail: 'lena@schule.at'
        };
        const html = renderFreistellungDrawer({
            detailId: 'fr1',
            items: [item],
            role: 'schueler',
            accountEmail: 'lena@schule.at'
        });
        expect(html).toContain('So läuft der Prozess');
        expect(html).not.toContain('huber@schule.at');
        expect(html).not.toContain('Genehmigen');
    });

    it('alle Ziel-Tools binden die Komponente ein, CSS mobil sicher', () => {
        const files = [
            'src/tools/freistellung-planer/freistellung-planer-detail-ui.js',
            'src/tools/krankmeldung/krankmeldung-ui.js',
            'src/tools/elternbrief/elternbrief-ui.js',
            'src/tools/einsammler/einsammler-ui.js',
            'src/tools/schulaktivitaeten-planer/schulaktivitaeten-planer-detail-ui.js',
            'src/tools/schularbeiten-planer/schularbeiten-planer-ui.js',
            'src/tools/aufgaben/aufgaben-ui.js',
            'src/tools/technik-meldungen/technik-meldungen-ui.js'
        ];
        for (const f of files) {
            expect(readFileSync(f, 'utf8'), f).toContain('renderProcessChain');
        }
        const css = readFileSync('src/shared/prozesskette.css', 'utf8');
        expect(css).toContain('min-height: 44px');
        expect(css).toContain('max-width: 100%');
        expect(css).toContain('overflow-wrap: anywhere');
        expect(readFileSync('src/shared/app-header-chrome.js', 'utf8')).toContain('prozesskette.css');
    });
});

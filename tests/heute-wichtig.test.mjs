import { describe, expect, it } from 'vitest';
import { buildIdentity } from '../src/shared/identity-resolver.js';
import {
    buildCalendarAggregation,
    buildHeuteWichtig,
    calendarDayCounts,
    canSeeWorkEntry,
    workEntriesFromItems
} from '../src/shared/heute-wichtig.js';
import { expandPortalWidgets } from '../src/shared/portal-widgets.js';
import { renderPortalBriefingHtml } from '../src/shared/portal-briefing-ui.js';
import {
    audienceKeyFromIdentity,
    filterEventsByVisibleSources,
    normalizeSettings,
    resolveEnabledSources,
    SOURCE_IDS
} from '../src/tools/termine-hub/termine-hub-settings.js';

const TODAY = '2026-12-17';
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

function sources() {
    return {
        termine: [
            { id: 't1', title: 'Eigener Termin', start: TODAY, end: TODAY, sourceId: 'me' },
            { id: 't2', title: 'Lehrerkonferenz', start: TODAY, end: TODAY, sourceId: 'lehrer' },
            { id: 't3', title: 'Schulveranstaltung', start: '2026-12-18', end: '2026-12-18', sourceId: 'schul' }
        ],
        freistellungen: [
            {
                itemId: 'fr-lena',
                schuelerName: 'Lena Steiner',
                klasse: '5AHK',
                beginn: '2026-12-18',
                ende: '2026-12-18',
                status: 'ausstehend',
                authorEmail: 'lena@schule.at'
            },
            {
                itemId: 'fr-huber',
                schuelerName: 'Mag. Thomas Huber',
                klasse: '',
                beginn: '2026-12-18',
                ende: '2026-12-18',
                status: 'ausstehend',
                authorEmail: 'huber@schule.at'
            },
            {
                itemId: 'fr-fremd',
                schuelerName: 'Fremde Klasse',
                klasse: '8A',
                beginn: '2026-12-18',
                ende: '2026-12-18',
                status: 'ausstehend',
                authorEmail: 'fremd@schule.at'
            }
        ],
        krankmeldungen: [
            {
                id: 'km1',
                schuelerName: 'Lena Steiner',
                klasseCode: '5AHK',
                von: TODAY,
                bis: TODAY,
                status: 'neu',
                gemeldetVonEmail: 'lena@schule.at'
            },
            {
                id: 'km2',
                schuelerName: 'Anderes Kind',
                klasseCode: '8A',
                von: TODAY,
                bis: TODAY,
                status: 'neu',
                gemeldetVonEmail: 'anderes@schule.at'
            }
        ],
        aufgaben: [
            { id: 'a1', title: 'IT-Aufgabe', frist: TODAY, status: 'offen', zuweisungEmail: 'it@schule.at' },
            { id: 'a2', title: 'Office-Aufgabe', frist: TODAY, status: 'offen', zuweisungEmail: 'office@schule.at' }
        ],
        technik: [
            {
                id: 'tm1',
                title: 'Beamer defekt',
                status: 'offen',
                prioritaet: 'dringend',
                melderEmail: 'novak@schule.at',
                gemeldetAm: TODAY
            }
        ],
        schulaktivitaeten: [
            {
                aktivitaetId: 'akt1',
                titel: 'Exkursion 5AHK',
                startdatum: '2026-12-19',
                status: 'beantragt',
                klasseCodes: '5AHK',
                beantragtVon: 'huber@schule.at'
            }
        ],
        einsammler: [
            {
                id: 'ein1',
                titel: 'Fotoeinwilligung',
                faelligAm: '2026-12-19',
                status: 'aktiv',
                klasseCodes: '5AHK',
                erstellerEmail: 'office@schule.at'
            }
        ]
    };
}

function heute(identity) {
    return buildHeuteWichtig(identity, workEntriesFromItems(sources(), identity), { today: TODAY });
}
const titles = (items) => items.map((i) => i.title);

describe('Heute wichtig auf zentraler Identität', () => {
    it('Schülerin sieht keine Lehrer-/fremden Freistellungen und entscheidet nichts', () => {
        const items = heute(identities.schuelerin);
        expect(titles(items)).toContain('Freistellung: Lena Steiner');
        expect(titles(items)).not.toContain('Freistellung: Mag. Thomas Huber');
        expect(titles(items)).not.toContain('Freistellung: Fremde Klasse');
        expect(titles(items)).not.toContain('Lehrerkonferenz');
        expect(items.some((i) => i.action === 'entscheiden')).toBe(false);
        expect(titles(items)).not.toContain('Krankmeldung: Anderes Kind');
    });

    it('KV entscheidet nur eigene Klasse, Lehrer ohne KV entscheidet nicht', () => {
        const kv = heute(identities.kv);
        const lena = kv.find((i) => i.tool === 'freistellungen' && i.title.includes('Lena'));
        expect(lena.action).toBe('entscheiden');
        expect(titles(kv)).not.toContain('Freistellung: Fremde Klasse');
        const lehrer = heute(identities.lehrer);
        expect(lehrer.some((i) => i.action === 'entscheiden')).toBe(false);
        expect(titles(lehrer)).toContain('Technik: Beamer defekt');
    });

    it('Direktion entscheidet gesamt, Krankmeldung nur als Anzahl', () => {
        const items = heute(identities.direktion);
        expect(titles(items)).toContain('Freistellung: Fremde Klasse');
        expect(items.find((i) => i.title.includes('Fremde')).action).toBe('entscheiden');
        expect(titles(items)).toContain('2 neue Krankmeldungen');
        expect(titles(items)).not.toContain('Krankmeldung: Lena Steiner');
    });

    it('Verwaltung hat Eingang ohne Freistellungs-Genehmigung', () => {
        const items = heute(identities.verwaltung);
        expect(titles(items).some((t) => t.startsWith('Freistellung:'))).toBe(false);
        expect(titles(items)).toContain('Krankmeldung: Lena Steiner');
        expect(titles(items)).toContain('Office-Aufgabe');
        expect(items.some((i) => i.action === 'entscheiden')).toBe(false);
    });

    it('IT bekommt Ordnungs-/Technikaufgaben, keine pädagogischen Details', () => {
        const items = heute(identities.it);
        expect(titles(items)).toContain('Technik: Beamer defekt');
        expect(titles(items)).toContain('IT-Aufgabe');
        expect(titles(items).some((t) => t.startsWith('Freistellung:'))).toBe(false);
        expect(titles(items).some((t) => t.startsWith('Krankmeldung:'))).toBe(false);
    });

    it('unbekannt ist fail-closed bis auf eigenen Kalender', () => {
        const items = heute(identities.unbekannt);
        expect(titles(items)).toEqual(['Eigener Termin']);
        expect(canSeeWorkEntry(identities.unbekannt, { tool: 'freistellungen', ownerEmail: 'neu@schule.at' })).toBe(false);
    });

    it('Demo-Seeds werden nicht aggregiert', () => {
        const entries = workEntriesFromItems(
            { krankmeldungen: [{ id: 'd', schuelerName: 'Demo', klasseCode: '5AHK', von: TODAY, status: 'neu', seedTag: 'krankmeldung-demo-v1' }] },
            identities.verwaltung
        );
        expect(entries).toEqual([]);
    });
});

describe('Kalender-Aggregation und Quellen', () => {
    it('filtert Termine/Fristen/Anmeldungen je Identität', () => {
        const entries = workEntriesFromItems(sources(), identities.schuelerin);
        const alle = buildCalendarAggregation(identities.schuelerin, entries);
        expect(titles(alle)).not.toContain('Lehrerkonferenz');
        expect(titles(alle)).not.toContain('Freistellung: Mag. Thomas Huber');
        const fristen = buildCalendarAggregation(identities.schuelerin, entries, { filter: 'fristen' });
        expect(fristen.every((e) => e.calendarCategory === 'fristen')).toBe(true);
        const anmeldungen = buildCalendarAggregation(identities.schuelerin, entries, { filter: 'anmeldungen' });
        expect(titles(anmeldungen)).toContain('Exkursion 5AHK');
        expect(calendarDayCounts(alle)[TODAY]).toBeGreaterThan(0);
    });

    it('Audience aus Identität trennt Direktion/Verwaltung/KV/Schülerin', () => {
        expect(audienceKeyFromIdentity(identities.direktion)).toBe('direktion');
        expect(audienceKeyFromIdentity(identities.verwaltung)).toBe('verwaltung');
        expect(audienceKeyFromIdentity(identities.kv)).toBe('kv');
        expect(audienceKeyFromIdentity(identities.schuelerin)).toBe('schueler');
        expect(audienceKeyFromIdentity(identities.unbekannt)).toBe('self');
        const settings = normalizeSettings({
            schulkalenderUpn: 'schul@x.at',
            lehrerkalenderUpn: 'lehrer@x.at',
            schuelerkalenderUpn: 'schueler@x.at',
            groupCalendars: [{ id: 'g1', displayName: 'Gruppe' }]
        });
        expect(resolveEnabledSources(settings, { audience: 'schueler' }).map((s) => s.id)).not.toContain(SOURCE_IDS.LEHRER);
        expect(resolveEnabledSources(settings, { audience: 'self' }).map((s) => s.id)).toEqual([SOURCE_IDS.ME]);
        expect(resolveEnabledSources(settings, { audience: 'verwaltung' }).map((s) => s.id)).toContain(SOURCE_IDS.SCHUELER);
    });

    it('fremde/ohne Quelle wird nicht durch Aggregation sichtbar', () => {
        const settings = normalizeSettings({ schulkalenderUpn: 'schul@x.at' });
        const filtered = filterEventsByVisibleSources(
            [
                { id: '1', sourceId: 'lehrer', title: 'Fremd' },
                { id: '2', title: 'Ohne Quelle' },
                { id: '3', sourceId: 'tool:freistellungen', title: 'Tool' }
            ],
            settings,
            { audience: 'schueler' }
        );
        expect(filtered).toEqual([]);
        const withTool = filterEventsByVisibleSources(
            [{ id: '3', sourceId: 'tool:freistellungen', title: 'Tool' }],
            settings,
            { audience: 'schueler', toolEntriesFiltered: true }
        );
        expect(withTool.map((e) => e.id)).toEqual(['3']);
    });
});

describe('Startseite', () => {
    it('Heute wichtig steht vor Kacheln, Verwaltung ohne Freistellungs-Kachel', () => {
        const cards = expandPortalWidgets({
            identity: identities.verwaltung,
            now: new Date(2026, 11, 17, 8),
            entries: workEntriesFromItems(sources(), identities.verwaltung),
            freistellung: {
                toolId: 'freistellung-planer',
                title: 'Freistellungen',
                href: 'tools/freistellung-planer.html',
                lines: [{ label: 'Mag. Thomas Huber', meta: 'wartet auf Entscheidung' }]
            }
        });
        expect(cards[0].widgetId).toBe('heute-wichtig');
        expect(cards.map((c) => c.widgetId)).not.toContain('freistellung-liste');
        const html = renderPortalBriefingHtml(cards, { tiles: [] });
        expect(html).toContain('Heute wichtig');
        expect(html).toContain('Krankmeldung: Lena Steiner');
        expect(html).not.toContain('Mag. Thomas Huber');
    });
});

describe('Matura- und Elternsprechtag-Fristen', () => {
    const maturaSources = () => ({
        matura: {
            anmeldeFrist: '2026-12-20',
            haupttermin: '2027-05-05',
            items: [
                { itemId: 'm1', klasse: '5AHK', schuelerEmail: 'lena@schule.at', bestaetigung: true, nacharbeitErledigt: false },
                { itemId: 'm2', klasse: '8A', schuelerEmail: 'fremd@schule.at', bestaetigung: true, nacharbeitErledigt: true }
            ],
            students: [
                { email: 'lena@schule.at', klasse: '5AHK' },
                { email: 'max@schule.at', klasse: '5AHK' },
                { email: 'fremd@schule.at', klasse: '8A' }
            ]
        },
        elternsprechtag: {
            eventDate: '2026-12-19',
            totalSlots: 10,
            slots: [
                { id: 'esp1', datum: '2026-12-19', startLabel: '16:00', lehrkraft: 'huber@schule.at', schuelerEmail: 'lena@schule.at', className: '5AHK', parentName: 'Familie Steiner' },
                { id: 'esp2', datum: '2026-12-19', startLabel: '16:10', lehrkraft: 'novak@schule.at', schuelerEmail: 'fremd@schule.at', className: '8A', parentName: 'Familie Fremd' }
            ]
        }
    });
    const all = (identity) => workEntriesFromItems(maturaSources(), identity);
    const visible = (identity) => buildCalendarAggregation(identity, all(identity));

    it('Schülerin: eigene Matura-Anmeldung und eigene Buchung, keine fremden Namen', () => {
        const items = visible(identities.schuelerin);
        expect(titles(items)).toContain('Matura-Anmeldefrist');
        expect(items.find((i) => i.tool === 'matura').meta).toContain('eigene Anmeldung vorhanden');
        expect(titles(items)).toContain('Elternsprechtag: Buchung 16:00');
        expect(JSON.stringify(items)).not.toContain('Familie');
        expect(titles(items)).not.toContain('Elternsprechtag: Buchung 16:10');
    });

    it('KV: fehlende Anmeldungen eigene Klasse, eigene Buchungen', () => {
        const items = visible(identities.kv);
        expect(items.find((i) => i.tool === 'matura').meta).toContain('1 fehlende Anmeldungen in eigener Klasse');
        expect(titles(items)).toContain('Elternsprechtag: Buchung 16:00');
        expect(titles(items)).not.toContain('Elternsprechtag: Buchung 16:10');
    });

    it('Direktion Gesamtstand/Auslastung, Verwaltung Eingang/Organisation ohne Entscheidung', () => {
        const dir = visible(identities.direktion);
        expect(dir.find((i) => i.tool === 'matura').meta).toContain('2 Anmeldungen gesamt');
        expect(dir.find((i) => i.tool === 'elternsprechtag').meta).toContain('2 von 10 Terminen gebucht');
        expect(titles(dir)).not.toContain('Elternsprechtag: Buchung 16:00');
        const verw = visible(identities.verwaltung);
        expect(verw.find((i) => i.tool === 'matura').meta).toContain('im Eingang');
        expect(verw.find((i) => i.tool === 'matura').meta).toContain('Nacharbeit offen');
        expect(verw.some((i) => i.action === 'entscheiden')).toBe(false);
        expect(JSON.stringify(verw)).not.toContain('Familie');
    });

    it('IT und unbekannt bekommen keine Matura-/Buchungsdetails', () => {
        expect(visible(identities.it).filter((i) => ['matura', 'elternsprechtag'].includes(i.tool))).toEqual([]);
        expect(visible(identities.unbekannt)).toEqual([]);
    });

    it('Kalender-Filter Fristen und Anmeldungen trennen Frist und Buchung', () => {
        const entries = all(identities.schuelerin);
        const fristen = buildCalendarAggregation(identities.schuelerin, entries, { filter: 'fristen' });
        expect(titles(fristen)).toContain('Matura-Anmeldefrist');
        const anmeldungen = buildCalendarAggregation(identities.schuelerin, entries, { filter: 'anmeldungen' });
        expect(titles(anmeldungen)).toContain('Elternsprechtag: Buchung 16:00');
        expect(titles(anmeldungen)).toContain('Matura-Haupttermin');
        expect(anmeldungen.find((i) => i.tool === 'matura').href).toBe('tools/srdp-anmeldung.html');
    });
});

describe('Projekttage-Fristen', () => {
    const pwSources = () => ({
        projekttage: {
            aktionen: [
                { aktionId: 'pw1', title: 'Projekttage Frühjahr', startdatum: '2027-02-08', enddatum: '2027-02-10', buchungAbDefault: '2026-12-20T08:00', status: 'offen' },
                { aktionId: 'pw-demo', title: 'Projektwoche (Demo)', startdatum: '2026-12-21', enddatum: '2026-12-22', status: 'offen' }
            ],
            angebote: [
                { angebotId: 'ang1', aktionId: 'pw1', title: 'Robotik', datum: '2027-02-08', kapazitaet: 20, zielklassen: '5AHK,8A', lehrerEmail: 'huber@schule.at', status: 'freigegeben' },
                { angebotId: 'ang2', aktionId: 'pw1', title: 'Theater', datum: '2027-02-09', kapazitaet: 10, zielklassen: '8A', lehrerEmail: 'novak@schule.at', status: 'beantragt' }
            ],
            attendees: [
                { appointmentId: 'b1', angebotId: 'ang1', angebotTitle: 'Robotik', datum: '2027-02-08', name: 'Lena Steiner', email: 'lena@schule.at', klasse: '5AHK' },
                { appointmentId: 'b2', angebotId: 'ang1', angebotTitle: 'Robotik', datum: '2027-02-08', name: 'Fremdes Kind', email: 'fremd@schule.at', klasse: '8A' }
            ],
            students: [
                { email: 'lena@schule.at', klasse: '5AHK' },
                { email: 'max@schule.at', klasse: '5AHK' },
                { email: 'fremd@schule.at', klasse: '8A' }
            ]
        }
    });
    const visible = (identity) => buildCalendarAggregation(identity, workEntriesFromItems(pwSources(), identity));

    it('Schülerin: Buchungsstart, eigene Buchung und Platz, keine fremden Namen', () => {
        const items = visible(identities.schuelerin);
        expect(titles(items)).toContain('Projekttage: Buchungsstart');
        expect(titles(items)).toContain('Projekttag: Robotik');
        expect(items.find((i) => i.title === 'Projekttag: Robotik').meta).toContain('eigener Platz');
        expect(JSON.stringify(items)).not.toContain('Fremdes Kind');
        expect(JSON.stringify(items)).not.toContain('Demo');
        expect(items.some((i) => i.action === 'entscheiden')).toBe(false);
    });

    it('KV: fehlende Buchungen eigene Klasse plus eigenes Angebot', () => {
        const items = visible(identities.kv);
        expect(items.find((i) => i.title === 'Projekttage: Buchungsstart').meta).toContain('1 Schüler:innen eigener Klasse ohne Buchung');
        expect(titles(items)).toContain('Projekttag-Angebot: Robotik');
        expect(items.find((i) => i.title.includes('Robotik')).meta).toContain('2 von 20 Plätzen gebucht');
        expect(JSON.stringify(items)).not.toContain('Fremdes Kind');
    });

    it('Lehrkraft nur eigene Angebote', () => {
        const items = visible(identities.lehrer);
        expect(titles(items)).toContain('Projekttag-Angebot: Theater');
        expect(titles(items)).not.toContain('Projekttag-Angebot: Robotik');
        expect(items.find((i) => i.title.includes('Theater')).action).toBe('bearbeiten');
    });

    it('Direktion/Verwaltung nur anonymer Gesamtstand, IT/unbekannt nichts', () => {
        const dir = visible(identities.direktion);
        expect(dir.find((i) => i.title === 'Projekttage: Buchungsstart').meta).toContain('1 freigegebene Angebote');
        expect(dir.find((i) => i.title === 'Projekttage: Buchungsstart').meta).toContain('2 Buchungen');
        expect(titles(dir)).not.toContain('Projekttag: Robotik');
        expect(JSON.stringify(dir)).not.toContain('Lena');
        const verw = visible(identities.verwaltung);
        expect(verw.find((i) => i.title === 'Projekttage: Buchungsstart').action).toBe('bearbeiten');
        expect(verw.some((i) => i.action === 'entscheiden')).toBe(false);
        expect(visible(identities.it)).toEqual([]);
        expect(visible(identities.unbekannt)).toEqual([]);
    });

    it('Kalender trennt Buchungsstart als Frist und Projekttag als Anmeldung', () => {
        const entries = workEntriesFromItems(pwSources(), identities.schuelerin);
        const fristen = buildCalendarAggregation(identities.schuelerin, entries, { filter: 'fristen' });
        expect(titles(fristen)).toContain('Projekttage: Buchungsstart');
        const anmeldungen = buildCalendarAggregation(identities.schuelerin, entries, { filter: 'anmeldungen' });
        expect(titles(anmeldungen)).toContain('Projekttag: Robotik');
        expect(anmeldungen.find((i) => i.tool === 'projekttage').href).toBe('tools/projektwochen.html');
    });
});

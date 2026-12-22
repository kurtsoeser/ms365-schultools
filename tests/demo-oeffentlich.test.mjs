import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { DEMO_EMAIL_DOMAIN, DEMO_FICTION_NOTICE, DEMO_PERMISSIONS, PERSONAS, PROFILES, applyDemoAction, canAccessDemoModule, canCreateDemo, canSeeDemoItem, createDemoData, isUsableDemoState, maturaYear, normalizeProfile, personasForProfile, schoolYearStartYear, schularbeitenKonflikte, visibleDemoItems } from '../src/demo/demo-data.js';

describe('öffentliche Demo', () => {
    it('hat vier Personas und keinen IT-Admin', () => {
        expect(Object.keys(PERSONAS)).toEqual(['direktion', 'lehrkraft', 'schueler', 'verwaltung']);
    });

    it('erzeugt aktuelle Relativdaten', () => {
        const now = new Date(2026, 11, 17);
        const data = createDemoData(now);
        expect(data.meta.generatedFor).toBe('2026-12-17');
        expect(data.freistellungen[0].from).toBe('2026-12-20');
        expect(data.elternsprechtag.date).toBe('2026-12-29');
        expect(data.projekttage[0].deadline > data.meta.generatedFor).toBe(true);
        expect(data.matura.year).toBe(2027);
    });

    it('berechnet Schuljahr und Maturajahr', () => {
        expect(schoolYearStartYear(new Date(2027, 0, 15))).toBe(2026);
        expect(schoolYearStartYear(new Date(2027, 8, 1))).toBe(2027);
        expect(maturaYear(new Date(2027, 1, 1))).toBe(2027);
        expect(maturaYear(new Date(2027, 7, 1))).toBe(2028);
    });

    it('ändert Freistellung, Buchung, Anmeldung und Wahl nur lokal', () => {
        let data = createDemoData(new Date(2026, 11, 17));
        data = applyDemoAction(data, { type: 'freistellung-status', id: 'fr-1', status: 'genehmigt' });
        expect(data.freistellungen[0].status).toBe('genehmigt');
        data = applyDemoAction(data, { type: 'elternsprechtag-buchen', id: 'es-2', bookedBy: 'Familie Test' });
        expect(data.elternsprechtag.slots[1].status).toBe('gebucht');
        const before = data.projekttage[0].participants;
        data = applyDemoAction(data, { type: 'projekt-anmelden', id: 'pt-1' });
        expect(data.projekttage[0].participants).toBe(before + 1);
        data = applyDemoAction(data, { type: 'wahl-abstimmen', id: 'wa-1' });
        expect(data.wahl.voted).toBe(true);
        const votes = data.wahl.candidates[0].votes;
        data = applyDemoAction(data, { type: 'wahl-abstimmen', id: 'wa-1' });
        expect(data.wahl.candidates[0].votes).toBe(votes);
    });

    it('bildet BHS/HAK und AHS/Gymnasium mit passender Klassenlogik ab', () => {
        const bhs = createDemoData(new Date(2026, 11, 17), 'bhs');
        const ahs = createDemoData(new Date(2026, 11, 17), 'ahs');
        expect(bhs.meta.schoolName).toBe('MS365 Demo Schule');
        expect(bhs.meta.profileLabel).toBe('BHS/HAK');
        expect(bhs.meta.classNames).toEqual(expect.arrayContaining(['1AHK', '2BHK', '3AHK', '4AHK', '5AHK', '5BHK']));
        expect(bhs.matura.registrations.every((r) => ['5AHK', '5BHK'].includes(r.className))).toBe(true);
        expect(JSON.stringify(bhs)).not.toMatch(/\b[678][A-D]\b/);
        expect(ahs.meta.profileLabel).toBe('AHS/Gymnasium');
        expect(ahs.meta.classNames).toEqual(expect.arrayContaining(['1A', '2B', '3C', '4A', '5B', '6A', '7C', '8A', '8B']));
        expect(ahs.matura.registrations.every((r) => ['8A', '8B'].includes(r.className))).toBe(true);
        expect(JSON.stringify(ahs)).not.toContain('HK');
        expect(personasForProfile('bhs').schueler.detail).toContain('5AHK');
        expect(personasForProfile('ahs').schueler.detail).toContain('8A');
        expect(normalizeProfile('unbekannt')).toBe('bhs');
        expect(Object.keys(PROFILES)).toEqual(['bhs', 'ahs']);
    });

    it('verwendet nur fiktive, nicht zustellbare E-Mail-Adressen', () => {
        for (const profile of ['bhs', 'ahs']) {
            const data = createDemoData(new Date(2026, 11, 17), profile);
            const emails = JSON.stringify(data).match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi) || [];
            expect(emails.length).toBeGreaterThan(10);
            expect(emails.every((mail) => mail.endsWith(`@${DEMO_EMAIL_DOMAIN}`))).toBe(true);
            expect(data.meta.fictionNotice).toBe(DEMO_FICTION_NOTICE);
        }
    });

    it('spielt Top 5 lokal durch und erkennt Schularbeiten-Konflikte', () => {
        let data = createDemoData(new Date(2026, 11, 17), 'bhs');
        expect(schularbeitenKonflikte(data)).toEqual(expect.arrayContaining(['sa-1', 'sa-2']));
        const readBefore = data.elternbriefe[0].read;
        data = applyDemoAction(data, { type: 'elternbrief-gelesen', id: 'eb-1' });
        expect(data.elternbriefe[0].read).toBe(readBefore + 1);
        data = applyDemoAction(data, { type: 'elternbrief-neu', title: 'Elternbrief Test', className: '5AHK', sent: '2026-12-17', deadline: '2026-12-24', recipients: 27 });
        expect(data.elternbriefe[0].title).toBe('Elternbrief Test');
        const doneBefore = data.einsammler[0].done;
        data = applyDemoAction(data, { type: 'einsammler-erledigt', id: 'ei-1' });
        expect(data.einsammler[0].done).toBe(doneBefore + 1);
        data = applyDemoAction(data, { type: 'einsammler-neu', title: 'Einwilligung Test', className: '2BHK', deadline: '2026-12-27', total: 26 });
        expect(data.einsammler[0].status).toBe('offen');
        data = applyDemoAction(data, { type: 'krankmeldung-neu', student: 'Demo Schüler:in', className: '5AHK', from: '2026-12-17', to: '2026-12-19' });
        expect(data.krankmeldungen[0].status).toBe('offen');
        expect(data.krankmeldungen[0].email.endsWith(`@${DEMO_EMAIL_DOMAIN}`)).toBe(true);
        data = applyDemoAction(data, { type: 'krankmeldung-status', id: data.krankmeldungen[0].id, status: 'gesehen' });
        expect(data.krankmeldungen[0].status).toBe('gesehen');
        data = applyDemoAction(data, { type: 'schularbeit-neu', subject: 'Englisch', className: '5AHK', date: data.schularbeiten[0].date, teacher: 'Mag. Petra Novak' });
        expect(schularbeitenKonflikte(data).length).toBeGreaterThanOrEqual(3);
        data = applyDemoAction(data, { type: 'aufgabe-neu', title: 'Testaufgabe', role: 'verwaltung', assignee: 'Sabine Wagner', due: '2026-12-20' });
        expect(data.aufgaben[0].status).toBe('offen');
        data = applyDemoAction(data, { type: 'aufgabe-erledigt', id: data.aufgaben[0].id });
        expect(data.aufgaben[0].status).toBe('erledigt');
    });

    it('zeigt IT-Mockups nur lesend mit Demo-Daten je Profil', () => {
        for (const [profile, matura, forbidden] of [['bhs', '5AHK', /\b[678][A-D]\b/], ['ahs', '8A', /HK/]]) {
            const data = createDemoData(new Date(2026, 11, 17), profile);
            const it = data.itVorschau;
            expect(it.nurMockup).toBe(true);
            expect(it.gruppen.map((g) => g.kind)).toEqual(expect.arrayContaining(['Klassengruppe', 'Sammelgruppe', 'Kursteam', 'ARGE/Fachgruppe', 'Klassenchat']));
            expect(it.user.map((u) => u.group)).toEqual(expect.arrayContaining(['Lehrkräfte', 'Schüler:innen', 'Verwaltung', 'Gäste']));
            expect(it.arge.length).toBeGreaterThanOrEqual(5);
            expect(it.klassenchats.length).toBeGreaterThanOrEqual(6);
            expect(it.schuljahresstart.map((x) => x.step).join(' ')).toMatch(/WebUntis oder Sokrates/);
            expect(it.syncMonitor[0].dryRun).toMatch(/Trockenlauf/);
            expect(it.namenskonventionen.map((x) => x.dryRun).join(' ')).toMatch(/wird erstellt|Konflikt/);
            expect(it.lifecycle.map((x) => x.label).join(' ')).toMatch(/Abschlussjahrgang archivieren/);
            expect(it.berechtigungen.map((x) => x.role)).toEqual(expect.arrayContaining(['Direktion', 'Lehrkraft', 'Schüler:in', 'Verwaltung', 'IT']));
            expect(it.datenlandkarte.map((x) => x.location).join(' ')).toMatch(/Tenant der Schule/);
            expect(it.lizenzSpeicher.map((x) => x.label).join(' ')).toMatch(/A0\/A2\/A3/);
            expect(it.auditProtokoll.map((x) => x.what).join(' ')).toMatch(/erst Trockenlauf/);
            expect(it.supportUebergabe.map((x) => x.label)).toEqual(expect.arrayContaining(['Playbooks', 'Vertretungsregel']));
            expect(JSON.stringify(it)).toContain(matura);
            expect(JSON.stringify(data)).not.toMatch(forbidden);
        }
        const code = readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8');
        expect(code).toContain('IT-Vorschau / Mockup – Live-Demo anfragen');
        expect(code).toContain('Nur in Live-Demo verfügbar');
        expect(code).toMatch(/disabled aria-disabled="true">Nur in Live-Demo verfügbar/);
        expect(code).toContain('Gruppenverwaltung');
        expect(code).toContain('Sync- und Abgleich-Monitor');
        expect(code).toContain('Berechtigungsmatrix');
        expect(code).toContain('Ergebnis für IT');
        expect(code).toContain('Keine Änderung ohne Vorschau');
        expect(code).toContain('Begriffe kurz erklärt');
        expect(code).toContain('id="it-vorschau"');
        expect(code).toContain("data-nav=\"it/${id}\"");
        expect(code).not.toMatch(/data-action="it-/);
    });

    it('review: verwirft alte oder kaputte gespeicherte Demo-Zustände', () => {
        const now = new Date(2026, 11, 17);
        const data = createDemoData(now, 'bhs');
        expect(isUsableDemoState(data, 'bhs', now)).toBe(true);
        expect(isUsableDemoState(data, 'ahs', now)).toBe(false);
        expect(isUsableDemoState(data, 'bhs', new Date(2026, 11, 18))).toBe(false);
        expect(isUsableDemoState({ meta: { profile: 'bhs', generatedFor: '2026-12-17' } }, 'bhs', now)).toBe(false);
        expect(isUsableDemoState(null, 'bhs', now)).toBe(false);
    });

    it('review: begrenzt Eingaben, Kapazitäten und Statuswerte', () => {
        let data = createDemoData(new Date(2026, 11, 17), 'bhs');
        const full = data.projekttage.find((item) => item.participants >= item.capacity);
        data = applyDemoAction(data, { type: 'projekt-anmelden', id: full.id });
        expect(data.projekttage.find((item) => item.id === full.id).participants).toBe(full.capacity);
        data = applyDemoAction(data, { type: 'aktivitaet-neu', title: '<script>alert(1)</script>', className: '4AHK', date: 'kaputt', deadline: '2026-12-20', capacity: 9999 });
        expect(data.aktivitaeten[0].capacity).toBe(200);
        expect(data.aktivitaeten[0].date).toBe('2026-12-17');
        data = applyDemoAction(data, { type: 'freistellung-status', id: 'fr-1', status: '<b>offen</b>' });
        expect(data.freistellungen.find((item) => item.id === 'fr-1').status).toBe('offen');
        data = applyDemoAction(data, { type: 'krankmeldung-neu', student: 'Test', email: 'echt@example.at', className: '5AHK', from: '2026-12-17', to: '2026-12-18' });
        expect(data.krankmeldungen[0].email.endsWith(`@${DEMO_EMAIL_DOMAIN}`)).toBe(true);
    });

    it('Lehrkraft ist Klassenvorstand der Maturaklasse und sieht eigene Klasse', () => {
        for (const [profile, cls, other] of [['bhs','5AHK','5BHK'],['ahs','8A','8B']]) {
            const data = createDemoData(new Date(2026, 11, 17), profile);
            const teacher = data.personas.lehrkraft;
            expect(teacher.label).toContain('Klassenvorstand');
            expect(teacher.className).toBe(cls);
            expect(teacher.detail).toContain(`Klassenvorstand ${cls}`);
            expect(teacher.email.endsWith(`@${DEMO_EMAIL_DOMAIN}`)).toBe(true);
            expect(data.personas.schueler.className).toBe(cls);
            expect(data.matura.registrations.some((r) => r.className === cls && r.status === 'Anmeldung fehlt')).toBe(true);
            expect(data.matura.registrations.some((r) => r.className === other)).toBe(true);
            expect(data.freistellungen.some((f) => f.typ === 'schueler' && f.className === cls && f.from === f.to)).toBe(true);
            expect(data.freistellungen.some((f) => f.typ === 'schueler' && f.className === cls && f.from !== f.to)).toBe(true);
            expect(data.krankmeldungen.some((k) => k.className === cls)).toBe(true);
            expect(data.elternbriefe.some((b) => b.className === cls)).toBe(true);
            expect(data.einsammler.some((e) => e.className === cls)).toBe(true);
            expect(data.schularbeiten.some((a) => a.className === cls)).toBe(true);
            expect(data.kursteams.some((t) => t.className === cls && t.owner === teacher.name)).toBe(true);
        }
        const code = readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8');
        expect(code).toContain('Als Klassenvorstand sehen Sie nur');
        expect(code).toContain('KV genehmigt – Direktion offen');
        expect(code).toContain("const registrations = visible('matura')");
        expect(code).not.toContain("persona === 'verwaltung';\n    const items = scoped(state.freistellungen)");
    });

    it('Direktion sieht Gesamtüberblick und alle Freistellungen', () => {
        for (const profile of ['bhs','ahs']) {
            const data = createDemoData(new Date(2026, 11, 17), profile);
            expect(data.freistellungen.filter((f) => f.status === 'offen').length).toBeGreaterThanOrEqual(4);
            expect(new Set(data.matura.registrations.map((r) => r.className))).toEqual(new Set(data.meta.maturaClasses));
            expect(data.elternsprechtag.slots.some((x) => x.status === 'gebucht')).toBe(true);
            expect(data.wahl.candidates.length).toBeGreaterThan(1);
        }
        const code = readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8');
        expect(code).toContain('Direktionsüberblick: Entscheidungen und Anmeldungen');
        expect(code).toContain('Gesamtüberblick:');
        expect(code).toContain('Entscheiden Sie offene Freistellungsanträge');
        expect(code).toContain('canDecideFreistellung');
    });


    it('mobile App-Shell zeigt nur aktive Rolle und eine Ansicht zur Zeit', () => {
        const html = readFileSync(new URL('../demo.html', import.meta.url), 'utf8');
        const code = readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8');
        const css = readFileSync(new URL('../src/demo/demo.css', import.meta.url), 'utf8');
        expect(html).toContain('public-demo-chooser');
        expect(html).toContain('viewport-fit=cover');
        expect(html).toContain('src/demo/public-demo-chooser.js');
        expect(html).not.toContain('demo-bottom-nav');
        expect(html).not.toContain('demo-it-entry');
        expect(code).toContain('Wer sind Sie in dieser Demo?');
        expect(code).toContain('Danach sehen Sie nur diese Sicht');
        expect(code).toContain('function currentViewHtml()');
        expect(code).toContain('app.innerHTML = currentViewHtml()');
        expect(code).not.toContain("section('Schulalltag'");
        expect(code).not.toContain('${dashboard()}${freistellungen()}');
        expect(code).toContain("window.addEventListener('hashchange'");
        expect(code).toContain('url.hash = `/${view}`');
        expect(code).toContain('data-role-choice');
        expect(code).toContain('renderBottomNav');
        expect(css).toContain('env(safe-area-inset-bottom)');
        expect(css).toContain('overflow-x: clip');
        expect(css).toContain('min-height: 56px');
        expect(css).toContain('min-height: 48px');
        expect(css).toContain('font-size: 16px');
        expect(css).toContain('@media (max-width: 380px)');
        expect(code).toContain('bottomNav.hidden = !roleChosen');
        expect(code).toContain('Alle Bereiche Ihrer Rolle');
    });


    it('zweiter Durchlauf: kompakte Switcher, Details und Kalender', () => {
        const html = readFileSync(new URL('../demo.html', import.meta.url), 'utf8');
        const code = readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8');
        const css = readFileSync(new URL('../src/demo/demo.css', import.meta.url), 'utf8');
        // Kurze Labels, keine abgeschnittenen Rollenbuttons, kein großer Toast.
        expect(code).toContain("lehrkraft: 'Lehrkraft'");
        expect(code).toContain("ahs: 'AHS'");
        expect(code).toContain('class="demo-segment');
        expect(code).not.toContain('Rolle gewechselt:');
        expect(code).not.toContain('Schulprofil gewechselt:');
        expect(css).toContain('.demo-switchers');
        expect(css).toContain('white-space: nowrap');
        expect(css).toContain('clip-path: inset(50%)');
        expect(html).toContain('public-demo-chooser');
        // Detailrouten für alle klickbaren Bereiche.
        expect(code).toContain('function detailView(module, id)');
        expect(code).toContain("data-nav=\"detail/${module}/${esc(id)}\"");
        for (const module of ['freistellungen','elternsprechtag','aktivitaeten','projekttage','matura','wahl','elternbriefe','einsammler','krankmeldungen','schularbeiten','aufgaben','kursteams']) {
            expect(code).toContain(`detailButton('${module}'`);
            expect(code).toContain(`case '${module}':`);
        }
        expect(code).toContain('Nächste Aktion:');
        expect(code).toContain('demo-detail-rows');
        // Kalender mit Monat, Tag und Eintrag-Detail.
        expect(code).toContain('function calendarView(selectedDay)');
        expect(code).toContain('function calendarEvents()');
        expect(code).toContain("data-nav=\"kalender/${iso}\"");
        expect(code).toContain('Eintrag öffnen');
        expect(code).toContain("['kalender','Kalender'");
        expect(css).toContain('.demo-cal-grid');
        expect(css).toContain('repeat(7, minmax(0, 1fr))');
        // Überzeugende Elemente: Fortschritt, Filter, Arbeitsliste, leere Zustände.
        expect(code).toContain('function progress(done, total, label)');
        expect(code).toContain('data-list-filter');
        expect(code).toContain('Heute wichtig');
        expect(code).toContain('Hier ist gerade nichts offen');
        expect(code).toContain("['anmeldungen','Listen'");
    });

    it('dritte Runde: Rollen-Sheet, Prozessketten, ruhiger Kalender', () => {
        const html = readFileSync(new URL('../demo.html', import.meta.url), 'utf8');
        const code = readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8');
        const css = readFileSync(new URL('../src/demo/demo.css', import.meta.url), 'utf8');
        // Header: aktive Rolle als Auswahl mit Sheet statt vier gequetschter Buttons.
        expect(html).toContain('public-demo-chooser');
        expect(html).not.toContain('demo-segmented--persona');
        expect(code).toContain('data-role-toggle');
        expect(code).toContain('data-role-sheet');
        expect(code).toContain('Rolle wechseln – danach sehen Sie nur diese Sicht');
        expect(css).toContain('.demo-role-sheet');
        expect(css).toContain('grid-template-columns: minmax(0, 1fr) 132px');
        // Startseite ohne Doppeltext, E-Mail und Klassenliste.
        expect(code).toContain('Guten Tag,');
        expect(code).not.toContain('Dashboard: ${p.name}');
        expect(code).not.toContain('Demo-Kontakt: ${esc(p.email)} · Klassen:');
        expect(code).toContain('Freistellungen warten');
        // Prozessketten und ehrlicher Praxisablauf im Detail.
        expect(code).toContain('function processChain(module, d)');
        expect(code).toContain('Antrag eingereicht');
        expect(code).toContain('Vertretung informiert');
        expect(code).toContain('In der echten Schule:');
        expect(code).not.toContain('Demo-Detail mit fiktiven Daten');
        // Kalender: Punkte statt Badge über der Zahl, Filter.
        expect(code).toContain('data-cal-filter');
        expect(css).toContain('.demo-cal-day small { position: static;');
        // Einheitliche SVG-Icons statt Buchstaben-Platzhalter.
        expect(code).toContain('function icon(name)');
        expect(code).toContain("icon: 'graduation'");
        expect(code).not.toContain("icon: 'M'");
        expect(code).not.toContain("icon: 'A'");
        // Demo-Hinweis nur auf Start/Rolle/Info.
        expect(code).toContain("['rolle','start','info'].includes(view)");
    });

    it('Berechtigungen: Schülerin sieht keine Lehrer-Freistellungen oder fremden Daten', () => {
        for (const profile of ['bhs','ahs']) {
            const data = createDemoData(new Date(2026, 11, 17), profile);
            const studentFreistellungen = visibleDemoItems(data, 'schueler', 'freistellungen');
            expect(studentFreistellungen.map((f) => f.id)).toEqual(['fr-5']);
            expect(studentFreistellungen[0].person).toBe('Lena Steiner');
            expect(canSeeDemoItem(data, 'schueler', 'freistellungen', 'fr-1')).toBe(false);
            expect(canSeeDemoItem(data, 'schueler', 'freistellungen', 'fr-2')).toBe(false);
            expect(visibleDemoItems(data, 'schueler', 'krankmeldungen')).toEqual([]);
            expect(visibleDemoItems(data, 'schueler', 'matura').map((r) => r.student)).toEqual(['Lena Steiner']);
            expect(visibleDemoItems(data, 'schueler', 'aufgaben').every((a) => a.role === 'schueler')).toBe(true);
            expect(visibleDemoItems(data, 'schueler', 'termine').map((t) => t.id)).not.toContain('te-1');
            expect(visibleDemoItems(data, 'schueler', 'kursteams').every((t) => t.className === data.personas.schueler.className)).toBe(true);
            expect(visibleDemoItems(data, 'schueler', 'aktivitaeten').every((a) => [data.personas.schueler.className, 'alle Klassen'].includes(a.className))).toBe(true);
            expect(visibleDemoItems(data, 'schueler', 'projekttage').every((a) => [data.personas.schueler.className, 'alle Klassen'].includes(a.className))).toBe(true);
        }
        const code = readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8');
        expect(code).toContain('visibleDemoItems(state, persona, module)');
        expect(code).toContain('Kein Zugriff auf diesen Eintrag');
        expect(code).toContain("persona === 'schueler' ? 'Meine Freistellung'");
        expect(code).toContain('canDecideFreistellung(f) ? \'Entscheiden\' : \'Ansehen\'');
        expect(code).not.toContain('scoped(state.');
    });

    it('Berechtigungen: Lehrkraft, Direktion und Verwaltung korrekt begrenzt', () => {
        const data = createDemoData(new Date(2026, 11, 17), 'bhs');
        expect(visibleDemoItems(data, 'lehrkraft', 'freistellungen').map((f) => f.id)).toEqual(expect.arrayContaining(['fr-1','fr-5','fr-6']));
        expect(visibleDemoItems(data, 'lehrkraft', 'freistellungen').map((f) => f.id)).not.toContain('fr-2');
        expect(visibleDemoItems(data, 'lehrkraft', 'matura').every((r) => r.className === '5AHK')).toBe(true);
        expect(visibleDemoItems(data, 'direktion', 'freistellungen').length).toBe(data.freistellungen.length);
        expect(visibleDemoItems(data, 'direktion', 'krankmeldungen')).toEqual([]);
        expect(visibleDemoItems(data, 'verwaltung', 'freistellungen')).toEqual([]);
        expect(canAccessDemoModule('verwaltung', 'freistellungen')).toBe(false);
        expect(visibleDemoItems(data, 'verwaltung', 'krankmeldungen').length).toBe(data.krankmeldungen.length);
        expect(visibleDemoItems(data, 'verwaltung', 'aufgaben').every((a) => a.role === 'verwaltung')).toBe(true);
        expect(DEMO_PERMISSIONS.freistellungen.sehen.schueler).toContain('nur eigene');
        const doc = readFileSync(new URL('../docs/demo-berechtigungen.md', import.meta.url), 'utf8');
        expect(doc).toContain('Schüler:innen sehen niemals Freistellungen von Lehrkräften');
        expect(doc).toContain('Direkte Links ändern nichts an Berechtigungen');
    });

    it('Formulare sind eigene Routen mit Klassenwahl und Zusammenfassung', () => {
        const code = readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8');
        const css = readFileSync(new URL('../src/demo/demo.css', import.meta.url), 'utf8');
        expect(code).toContain("data-nav=\"neu/${module}\"");
        expect(code).toContain("view.startsWith('neu/')");
        expect(code).toContain('function formView(module)');
        expect(code).toContain('Klassen auswählen');
        expect(code).toContain('Mehrfachauswahl möglich');
        expect(code).toContain('Zusammenfassung');
        expect(code).toContain('Eigene Formularseite wie in der App – kein Popup');
        expect(code).toContain('Das Enddatum darf nicht vor dem Startdatum liegen');
        expect(code).toContain('Die Anmeldefrist muss vor dem Termin liegen');
        for (const module of ['freistellungen','aktivitaeten','projekttage','elternbriefe','einsammler','krankmeldungen','schularbeiten','aufgaben']) {
            expect(code).toContain(`case '${module}': return formShell`);
        }
        expect(code).toContain("case 'matura': { const own = visible('matura')[0]; return formShell");
        expect(canCreateDemo('schueler', 'freistellungen')).toBe(true);
        expect(canCreateDemo('schueler', 'aktivitaeten')).toBe(false);
        expect(canCreateDemo('verwaltung', 'freistellungen')).toBe(false);
        expect(css).toContain('.demo-form-page');
        expect(css).toContain('.demo-check-grid');
        expect(code).not.toContain('id="fr-form"');
        expect(code).not.toContain('id="ak-form"');
    });

    it('enthält keine Microsoft-Anbindung im Demo-Code', () => {
        const code = [
            readFileSync(new URL('../demo.html', import.meta.url), 'utf8'),
            readFileSync(new URL('../src/demo/demo-app.js', import.meta.url), 'utf8'),
            readFileSync(new URL('../src/demo/demo-data.js', import.meta.url), 'utf8')
        ].join('\n');
        expect(code).not.toMatch(/msal|graph\.microsoft|login\.microsoftonline|PublicClientApplication/i);
        expect(readFileSync(new URL('../src/demo/public-demo-chooser.js', import.meta.url), 'utf8')).toContain(
            'Eine Microsoft-Anmeldung ist nicht nötig'
        );
        expect(code).toContain('Power Automate und Approvals werden hier nicht wirklich ausgeführt');
        expect(code).toContain('Nur in Live-Demo verfügbar');
        expect(code).toContain('Für IT-Verantwortliche: Microsoft 365 an Ihrer Schule einfach verwalten');
        expect(code).toContain('kein PowerShell-Wissen');
        expect(code).toContain('Geführter IT-Pfad in 5 Schritten');
        expect(code).toContain('Überblick bekommen');
        expect(code).toContain('Schulalltag ermöglichen');
        expect(code).toContain('Lizenz-Ordnungs-Check');
        expect(code).toContain('Schuljahresstart-Paket');
        expect(code).toContain(DEMO_FICTION_NOTICE);
        expect(code).toContain('profile-switcher');
        expect(code).toContain("searchParams.set('profil', profile)");
        expect(code).toContain("searchParams.set('persona', persona)");
        expect(code).toContain('lang="de-AT"');
        expect(code).toContain('rel="canonical" href="https://demo.ms365.schule/demo.html"');
        expect(code).toContain('property="og:title"');
        expect(code).toContain('https://www.ms365.schule/#termin');
        expect(code).not.toContain('id="demo-app" aria-live');
        expect(code).toContain('sessionStorage.removeItem(`${STORAGE_KEY}-bhs`)');
        expect(code).toContain('Ausgebucht');
        const emails = code.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi) || [];
        expect(emails.every((mail) => mail.endsWith(`@${DEMO_EMAIL_DOMAIN}`))).toBe(true);
    });
});

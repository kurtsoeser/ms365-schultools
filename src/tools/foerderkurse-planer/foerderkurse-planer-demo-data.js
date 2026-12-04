/**
 * Demo-Daten Förderkurse (local-first).
 */
import { newAntragId } from './foerderkurse-planer-schema.js';
import { syncTermineFields } from './foerderkurse-planer-logic.js';

/** Demo-Stammdaten für Antrags-Wizard ohne Tenant-Listen. */
export function buildDemoStammdaten() {
    return {
        subjects: [
            { code: 'BWL', name: 'BWL' },
            { code: 'E', name: 'Englisch' },
            { code: 'M', name: 'Mathematik' },
            { code: 'D', name: 'Deutsch' }
        ],
        classes: [
            { code: '5AK', name: '5AK' },
            { code: '3BK', name: '3BK' },
            { code: '4AHW', name: '4AHW' }
        ],
        teachers: [
            { code: 'BEI', name: 'Mag. Beispiel', email: 'fach.beispiel@schule.at' },
            { code: 'ENG', name: 'Ms English', email: 'ms.english@schule.at' },
            { code: 'MAT', name: 'Mag. Mathematik', email: 'mathe@schule.at' },
            { code: 'TL', name: 'Trainingslehrer Demo', email: 'tl.demo@schule.at' }
        ],
        students: []
    };
}

export function buildDemoItems(accountEmail, accountName) {
    const em = String(accountEmail || 'demo@schule.at').toLowerCase();
    const name = String(accountName || 'Demo Person').trim();
    const y = new Date().getFullYear();
    const m = String(new Date().getMonth() + 1).padStart(2, '0');
    const rows = [
        {
            itemId: 'fk-demo-1',
            antragId: newAntragId(),
            titel: '5AK – BWL',
            status: 'beantragt',
            fach: 'BWL',
            klasse: '5AK',
            fachlehrerName: 'Mag. Beispiel',
            fachlehrerEmail: 'fach.beispiel@schule.at',
            trainingslehrerName: '',
            trainingslehrerEmail: '',
            teilnehmendeText: 'Anna, Ben, Clara, Dora, Emil, Franz, Greta, Hanna',
            teilnehmendeEmails:
                'anna@schule.at;ben@schule.at;clara@schule.at;dora@schule.at;emil@schule.at;franz@schule.at;greta@schule.at;hanna@schule.at',
            anzahlTeilnehmende: 8,
            bemerkungen: 'Vorbereitung auf die SA – Bilanzierung.',
            antragstellerName: name,
            antragstellerEmail: em,
            antragstellerTyp: 'schueler',
            termin1Start: `${y}-${m}-15T14:00`,
            termin1Ende: `${y}-${m}-15T14:50`,
            termin2Start: '',
            termin2Ende: '',
            termin3Start: '',
            termin3Ende: '',
            kalenderStatus: 'offen'
        },
        {
            itemId: 'fk-demo-2',
            antragId: newAntragId(),
            titel: '3BK – MAM',
            status: 'koordinator_ok',
            fach: 'MAM',
            klasse: '3BK',
            fachlehrerName: 'Prof. Muster',
            fachlehrerEmail: 'muster@schule.at',
            trainingslehrerName: name,
            trainingslehrerEmail: em,
            teilnehmendeText: 'Gruppe 3BK (10)',
            teilnehmendeEmails:
                's1@schule.at;s2@schule.at;s3@schule.at;s4@schule.at;s5@schule.at;s6@schule.at;s7@schule.at;s8@schule.at;s9@schule.at;s10@schule.at',
            anzahlTeilnehmende: 10,
            bemerkungen: 'Quadratische Gleichungen.',
            antragstellerName: 'KV 3BK',
            antragstellerEmail: 'kv3bk@schule.at',
            antragstellerTyp: 'lehrer',
            termine: [
                { start: `${y}-${m}-18T15:00`, ende: `${y}-${m}-18T15:50` },
                { start: `${y}-${m}-25T15:00`, ende: `${y}-${m}-25T15:50` },
                { start: `${y}-${m}-27T15:00`, ende: `${y}-${m}-27T15:50` },
                { start: `${y}-${m}-28T14:00`, ende: `${y}-${m}-28T14:50` }
            ],
            genehmigtVonKoordinator: 'Koordination',
            genehmigtAmKoordinator: `${y}-${m}-01`,
            kalenderStatus: 'offen'
        },
        {
            itemId: 'fk-demo-3',
            antragId: newAntragId(),
            titel: '2DK – ENWS',
            status: 'genehmigt',
            fach: 'ENWS',
            klasse: '2DK',
            fachlehrerName: 'Ms English',
            fachlehrerEmail: 'english@schule.at',
            trainingslehrerName: 'Ms English',
            trainingslehrerEmail: 'english@schule.at',
            teilnehmendeText: 'Conversation course',
            teilnehmendeEmails:
                'a@schule.at;b@schule.at;c@schule.at;d@schule.at;e@schule.at;f@schule.at;g@schule.at;h@schule.at;i@schule.at',
            anzahlTeilnehmende: 9,
            bemerkungen: 'Conversation course',
            antragstellerName: name,
            antragstellerEmail: em,
            antragstellerTyp: 'lehrer',
            termin1Start: `${y}-${m}-20T13:00`,
            termin1Ende: `${y}-${m}-20T13:50`,
            termin2Start: '',
            termin2Ende: '',
            termin3Start: '',
            termin3Ende: '',
            genehmigtVonKoordinator: 'Koordination',
            genehmigtAmKoordinator: `${y}-${m}-02`,
            genehmigtVonTL: 'Ms English',
            genehmigtAmTL: `${y}-${m}-03`,
            kalenderStatus: 'gesendet'
        },
        {
            itemId: 'fk-demo-4',
            antragId: newAntragId(),
            titel: '4AHW – Mathematik',
            status: 'genehmigt',
            fach: 'Mathematik',
            klasse: '4AHW',
            fachlehrerName: 'Mag. Mathematik',
            fachlehrerEmail: 'mathe@schule.at',
            trainingslehrerName: 'Mag. Mathematik',
            trainingslehrerEmail: 'mathe@schule.at',
            teilnehmendeText: `${name}, Sam, Taylor, Uri, Vera, Willi, Xenia, Yara`,
            teilnehmendeEmails: [
                em,
                'sam@schule.at',
                'taylor@schule.at',
                'uri@schule.at',
                'vera@schule.at',
                'willi@schule.at',
                'xenia@schule.at',
                'yara@schule.at'
            ].join(';'),
            anzahlTeilnehmende: 8,
            bemerkungen: 'Von einer Lehrkraft für die Klasse beantragt – Sie sind Teilnehmer:in.',
            antragstellerName: 'Lehrkraft 4AHW',
            antragstellerEmail: 'lehrer.4ahw@schule.at',
            antragstellerTyp: 'lehrer',
            termin1Start: `${y}-${m}-22T14:00`,
            termin1Ende: `${y}-${m}-22T14:50`,
            termin2Start: '',
            termin2Ende: '',
            termin3Start: '',
            termin3Ende: '',
            genehmigtVonKoordinator: 'Koordination',
            genehmigtAmKoordinator: `${y}-${m}-05`,
            genehmigtVonTL: 'Mag. Mathematik',
            genehmigtAmTL: `${y}-${m}-06`,
            kalenderStatus: 'gesendet'
        }
    ];
    return rows.map((row) => syncTermineFields({ ...row }));
}

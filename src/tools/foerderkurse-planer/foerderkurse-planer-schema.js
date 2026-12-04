/**
 * SharePoint-Listen-Schema: Förderkurse (Trainingskurse / Lernatelier).
 */
import { toGraphColumnBody as toBody } from '../../shared/spo-graph-column.js';

export const LIST_TITLE_DEFAULT = 'Foerderkurse';

/** @typedef {import('../../shared/spo-graph-column.js').GraphColumnDef} GraphColumnDef */

export const STATUS_CHOICES = [
    'entwurf',
    'beantragt',
    'nachforderung',
    'koordinator_ok',
    'genehmigt',
    'abgelehnt',
    'abgesagt'
];

export const STATUS_LABELS = {
    entwurf: 'Entwurf',
    beantragt: 'Beantragt',
    nachforderung: 'Nachforderung',
    koordinator_ok: 'Koordination OK',
    genehmigt: 'Genehmigt',
    abgelehnt: 'Abgelehnt',
    abgesagt: 'Abgesagt'
};

export const KALENDER_STATUS_CHOICES = ['offen', 'gesendet', 'storniert'];

/**
 * Mindestzahl Teilnehmende – vorerst fest im Schema.
 * Setup-Feld später möglich; bis dahin immer 8.
 */
export const MIN_TEILNEHMENDE = 8;

/**
 * Effektive Mindestzahl. Optionaler Override (z. B. künftiges Setup), sonst Schema-Konstante.
 * @param {{ minTeilnehmende?: number }|number|null|undefined} [optsOrNumber]
 * @returns {number}
 */
export function resolveMinTeilnehmende(optsOrNumber) {
    const raw =
        typeof optsOrNumber === 'number'
            ? optsOrNumber
            : optsOrNumber && typeof optsOrNumber === 'object'
              ? optsOrNumber.minTeilnehmende
              : undefined;
    const n = Number(raw);
    if (Number.isFinite(n) && n >= 1) return Math.floor(n);
    return MIN_TEILNEHMENDE;
}

export const DEFAULT_DAUER_MINUTEN = 50;

/** Max. Termine pro Kurs (1–n, App + TermineJson). */
export const MAX_TERMINE = 12;

/** Raster für Klick-Buchung (Minuten). */
export const SLOT_STEP_MINUTEN = 15;

/** @returns {string} */
export function newAntragId() {
    return (
        'fk-' +
        Date.now().toString(36) +
        '-' +
        Math.random().toString(36).slice(2, 10)
    );
}

/** @type {GraphColumnDef[]} */
export const FOERDERKURSE_COLUMNS = [
    {
        name: 'AntragId',
        displayName: 'Antrag-ID',
        text: { allowMultipleLines: false, maxLength: 64 }
    },
    {
        name: 'Status',
        displayName: 'Status',
        choice: { allowTextEntry: false, choices: [...STATUS_CHOICES] }
    },
    {
        name: 'Fach',
        displayName: 'Fach',
        text: { allowMultipleLines: false, maxLength: 120 }
    },
    {
        name: 'Klasse',
        displayName: 'Klasse',
        text: { allowMultipleLines: false, maxLength: 80 }
    },
    {
        name: 'FachlehrerName',
        displayName: 'Fachlehrer:in',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'FachlehrerEmail',
        displayName: 'E-Mail Fachlehrer:in',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'TrainingslehrerName',
        displayName: 'Trainingslehrer:in',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'TrainingslehrerEmail',
        displayName: 'E-Mail Trainingslehrer:in',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'TeilnehmendeText',
        displayName: 'Teilnehmende',
        text: { allowMultipleLines: true, maxLength: 8000 }
    },
    {
        name: 'TeilnehmendeEmails',
        displayName: 'Teilnehmende E-Mails',
        text: { allowMultipleLines: true, maxLength: 8000 }
    },
    {
        name: 'AnzahlTeilnehmende',
        displayName: 'Anzahl Teilnehmende',
        number: { decimalPlaces: 'none' }
    },
    {
        name: 'Bemerkungen',
        displayName: 'Bemerkungen',
        text: { allowMultipleLines: true, maxLength: 8000 }
    },
    {
        name: 'AntragstellerName',
        displayName: 'Antragsteller:in',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'AntragstellerEmail',
        displayName: 'E-Mail Antragsteller:in',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'AntragstellerTyp',
        displayName: 'Antragsteller-Typ',
        choice: { allowTextEntry: false, choices: ['schueler', 'lehrer'] }
    },
    {
        name: 'Termin1Start',
        displayName: 'Termin 1 Beginn',
        dateTime: { displayAs: 'default', format: 'dateTime' }
    },
    {
        name: 'Termin1Ende',
        displayName: 'Termin 1 Ende',
        dateTime: { displayAs: 'default', format: 'dateTime' }
    },
    {
        name: 'Termin2Start',
        displayName: 'Termin 2 Beginn',
        dateTime: { displayAs: 'default', format: 'dateTime' }
    },
    {
        name: 'Termin2Ende',
        displayName: 'Termin 2 Ende',
        dateTime: { displayAs: 'default', format: 'dateTime' }
    },
    {
        name: 'Termin3Start',
        displayName: 'Termin 3 Beginn',
        dateTime: { displayAs: 'default', format: 'dateTime' }
    },
    {
        name: 'Termin3Ende',
        displayName: 'Termin 3 Ende',
        dateTime: { displayAs: 'default', format: 'dateTime' }
    },
    {
        name: 'TermineJson',
        displayName: 'Termine (JSON 1–n)',
        text: { allowMultipleLines: true, maxLength: 8000 }
    },
    {
        name: 'OutlookEventId1',
        displayName: 'Outlook-Event 1',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'OutlookEventId2',
        displayName: 'Outlook-Event 2',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'OutlookEventId3',
        displayName: 'Outlook-Event 3',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'KalenderStatus',
        displayName: 'Kalender-Status',
        choice: { allowTextEntry: false, choices: [...KALENDER_STATUS_CHOICES] }
    },
    {
        name: 'GenehmigtVonKoordinator',
        displayName: 'Genehmigt von (Koordination)',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'GenehmigtAmKoordinator',
        displayName: 'Genehmigt am (Koordination)',
        dateTime: { displayAs: 'default', format: 'dateOnly' }
    },
    {
        name: 'BemerkungKoordinator',
        displayName: 'Bemerkung Koordination',
        text: { allowMultipleLines: true, maxLength: 2000 }
    },
    {
        name: 'GenehmigtVonTL',
        displayName: 'Genehmigt von (Trainingslehrer:in)',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'GenehmigtAmTL',
        displayName: 'Genehmigt am (Trainingslehrer:in)',
        dateTime: { displayAs: 'default', format: 'dateOnly' }
    },
    {
        name: 'BemerkungTL',
        displayName: 'Bemerkung Trainingslehrer:in',
        text: { allowMultipleLines: true, maxLength: 2000 }
    },
    {
        name: 'AbgelehntVon',
        displayName: 'Abgelehnt von',
        text: { allowMultipleLines: false, maxLength: 255 }
    },
    {
        name: 'AbgelehntAm',
        displayName: 'Abgelehnt am',
        dateTime: { displayAs: 'default', format: 'dateOnly' }
    },
    {
        name: 'Ablehnungsgrund',
        displayName: 'Ablehnungsgrund',
        text: { allowMultipleLines: true, maxLength: 2000 }
    },
    {
        name: 'NachforderungsText',
        displayName: 'Nachforderung',
        text: { allowMultipleLines: true, maxLength: 2000 }
    }
];

/**
 * @param {GraphColumnDef} def
 */
export function toGraphColumnBody(def) {
    return toBody(def);
}

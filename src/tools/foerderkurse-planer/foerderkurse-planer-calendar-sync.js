/**
 * Förderkurs-Termine → eigener Outlook-Kalender (/me), Upsert ohne Einladungen.
 * Offizielle Gruppen-Einladungen bleiben bei Power Automate (KalenderStatus).
 */
import { getGraphToken, graphJson } from '../../shared/graph-client.js';
import { filledTermine, buildTitle } from './foerderkurse-planer-logic.js';

export const FK_USER_CALENDAR_SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Calendars.ReadWrite'
];

export const FK_CALENDAR_TZ = 'Europe/Vienna';

const PERSONAL_CAL_LS = 'ms365-fk-personal-cal-v1';

function personalCalStorageKey(antragId, terminIndex, accountEmail) {
    return (
        String(antragId || '').trim() +
        '|t' +
        String(terminIndex || '') +
        '|' +
        String(accountEmail || '')
            .trim()
            .toLowerCase()
    );
}

function graphCalendarWriteHeaders() {
    return {
        Prefer:
            'outlook.timezone="' +
            FK_CALENDAR_TZ +
            '", outlook.send-event-invitations="false"'
    };
}

/**
 * Lokales datetime-local / ISO → Graph dateTime ohne Z (Zeitzone separat).
 * @param {string} localIso
 */
export function toGraphLocalDateTime(localIso) {
    const raw = String(localIso || '').trim();
    if (!raw) return '';
    // bereits lokal: 2026-12-04T14:00 oder mit Sekunden
    const m = raw.match(
        /^(\d{4}-\d{2}-\d{2})[T ](\d{2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?$/
    );
    if (m) {
        const sec = m[4] || '00';
        return m[1] + 'T' + m[2] + ':' + m[3] + ':' + sec;
    }
    const d = new Date(raw);
    if (Number.isNaN(d.getTime())) return '';
    const pad = (n) => String(n).padStart(2, '0');
    return (
        d.getFullYear() +
        '-' +
        pad(d.getMonth() + 1) +
        '-' +
        pad(d.getDate()) +
        'T' +
        pad(d.getHours()) +
        ':' +
        pad(d.getMinutes()) +
        ':' +
        pad(d.getSeconds())
    );
}

/**
 * @param {string} antragId
 * @param {number|string} terminIndex
 * @param {string} accountEmail
 */
export function getFkPersonalCalendarEventId(antragId, terminIndex, accountEmail) {
    try {
        const raw = JSON.parse(localStorage.getItem(PERSONAL_CAL_LS) || '{}');
        return String(raw[personalCalStorageKey(antragId, terminIndex, accountEmail)] || '').trim();
    } catch {
        return '';
    }
}

function setFkPersonalCalendarEventId(antragId, terminIndex, accountEmail, eventId) {
    try {
        const raw = JSON.parse(localStorage.getItem(PERSONAL_CAL_LS) || '{}');
        const key = personalCalStorageKey(antragId, terminIndex, accountEmail);
        if (eventId) raw[key] = String(eventId);
        else delete raw[key];
        localStorage.setItem(PERSONAL_CAL_LS, JSON.stringify(raw));
    } catch {
        /* ignore */
    }
}

/**
 * @param {object} item
 * @param {{ index: number, start: string, ende: string }} termin
 */
export function buildFkOutlookEventBody(item, termin) {
    const title = buildTitle(item);
    const subject = 'Förderkurs ' + title + ' · Termin ' + termin.index;
    const desc = [
        'Förderkurs / Trainingskurs',
        'Fach: ' + (item.fach || ''),
        'Klasse: ' + (item.klasse || ''),
        'Trainingslehrer:in: ' + (item.trainingslehrerName || item.trainingslehrerEmail || ''),
        'Fachlehrer:in: ' + (item.fachlehrerName || item.fachlehrerEmail || ''),
        item.bemerkungen ? 'Bemerkungen: ' + item.bemerkungen : '',
        item.antragId ? 'Antrag: ' + item.antragId : ''
    ]
        .filter(Boolean)
        .join('\n');
    const start = toGraphLocalDateTime(termin.start);
    const end = toGraphLocalDateTime(termin.ende || termin.start);
    if (!start || !end) throw new Error('Termin ' + termin.index + ': ungültige Zeit.');
    return {
        subject,
        body: { contentType: 'text', content: desc },
        isAllDay: false,
        start: { dateTime: start, timeZone: FK_CALENDAR_TZ },
        end: { dateTime: end, timeZone: FK_CALENDAR_TZ },
        categories: ['Förderkurs', 'MS365-Schul-Tools'],
        showAs: 'busy',
        isReminderOn: true,
        reminderMinutesBeforeStart: 30,
        responseRequested: false
    };
}

/**
 * Einen Termin in /me/calendar upserten.
 * @param {object} item
 * @param {{ index: number, start: string, ende: string }} termin
 * @param {{ accountEmail: string }} opts
 */
export async function upsertFkTerminToMyCalendar(item, termin, opts) {
    const email = String((opts && opts.accountEmail) || '')
        .trim()
        .toLowerCase();
    if (!email.includes('@')) {
        throw new Error('Bitte anmelden – der Kalender braucht Ihre Microsoft-Konto-E-Mail.');
    }
    const antragId = String((item && (item.antragId || item.itemId)) || '').trim();
    if (!antragId) throw new Error('Antrag-ID fehlt für Kalender-Sync.');
    const idx = Number(termin && termin.index) || 0;
    if (!idx) throw new Error('Termin-Index fehlt.');

    const body = buildFkOutlookEventBody(item, termin);
    const tok = await getGraphToken(FK_USER_CALENDAR_SCOPES);
    let existingId = getFkPersonalCalendarEventId(antragId, idx, email);

    if (existingId) {
        try {
            await graphJson(
                'PATCH',
                '/me/calendar/events/' + encodeURIComponent(existingId),
                tok,
                body,
                graphCalendarWriteHeaders()
            );
            return { eventId: existingId, created: false, index: idx };
        } catch (err) {
            const msg = err && err.message ? String(err.message) : String(err);
            if (!/404|ErrorItemNotFound|not found/i.test(msg)) throw err;
            existingId = '';
        }
    }

    const created = await graphJson(
        'POST',
        '/me/calendar/events',
        tok,
        body,
        graphCalendarWriteHeaders()
    );
    const eventId = created && created.id != null ? String(created.id) : '';
    if (!eventId) throw new Error('Graph hat keine Event-ID zurückgegeben.');
    setFkPersonalCalendarEventId(antragId, idx, email, eventId);
    return { eventId, created: true, index: idx };
}

/**
 * Alle Termine eines Kurses in den eigenen Outlook-Kalender schreiben.
 * @param {object} item
 * @param {{ accountEmail: string }} opts
 */
export async function syncFkItemToMyCalendar(item, opts) {
    const email = String((opts && opts.accountEmail) || '')
        .trim()
        .toLowerCase();
    const termine = filledTermine(item);
    if (!termine.length) {
        return { ok: 0, fail: 0, created: 0, updated: 0, total: 0, errors: ['Keine Termine.'] };
    }
    let ok = 0;
    let fail = 0;
    let created = 0;
    let updated = 0;
    /** @type {string[]} */
    const errors = [];
    for (let i = 0; i < termine.length; i++) {
        const t = termine[i];
        try {
            const res = await upsertFkTerminToMyCalendar(item, t, { accountEmail: email });
            ok++;
            if (res.created) created++;
            else updated++;
        } catch (e) {
            fail++;
            errors.push(
                'Termin ' +
                    (t.index || i + 1) +
                    ': ' +
                    (e && e.message ? e.message : String(e))
            );
        }
    }
    return { ok, fail, created, updated, total: termine.length, errors };
}

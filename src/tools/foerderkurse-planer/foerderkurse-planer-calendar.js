/**
 * ICS-Export + Termin-Klick-Kalender (Welle D).
 */
import {
    filledTermine,
    resolveInvitees,
    buildTitle,
    normalizeTermine,
    occupiedTermineFromItems,
    toIsoDateOnly
} from './foerderkurse-planer-logic.js';
import { SLOT_STEP_MINUTEN, DEFAULT_DAUER_MINUTEN } from './foerderkurse-planer-schema.js';
import {
    startOfWeekMonday,
    weekDays,
    weekRangeLabelDe,
    monthLabelDe,
    monthGridDays,
    formatTimeHm,
    resolveCalMode,
    WEEK_GRID_START_HOUR,
    WEEK_GRID_END_HOUR
} from '../../shared/ms365-calendar-shell.js';

function esc(s) {
    return String(s == null ? '' : s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function pad(n) {
    return String(n).padStart(2, '0');
}

function toIcsUtc(localIso) {
    const d = new Date(localIso);
    if (isNaN(d.getTime())) return '';
    return (
        d.getUTCFullYear() +
        pad(d.getUTCMonth() + 1) +
        pad(d.getUTCDate()) +
        'T' +
        pad(d.getUTCHours()) +
        pad(d.getUTCMinutes()) +
        pad(d.getUTCSeconds()) +
        'Z'
    );
}

function escapeIcs(text) {
    return String(text || '')
        .replace(/\\/g, '\\\\')
        .replace(/\n/g, '\\n')
        .replace(/,/g, '\\,')
        .replace(/;/g, '\\;');
}

/**
 * @param {object} item
 * @param {{ koordinatorEmail?: string }} [opts]
 */
export function buildIcsForItem(item, opts) {
    const termine = filledTermine(item);
    if (!termine.length) return '';
    const invitees = resolveInvitees(item, {
        includeKoordinator: !!(opts && opts.koordinatorEmail),
        koordinatorEmail: opts && opts.koordinatorEmail
    });
    const title = buildTitle(item);
    const desc = [
        'Förderkurs / Trainingskurs',
        'Fach: ' + (item.fach || ''),
        'Klasse: ' + (item.klasse || ''),
        'Trainingslehrer:in: ' + (item.trainingslehrerName || item.trainingslehrerEmail || ''),
        'Fachlehrer:in: ' + (item.fachlehrerName || item.fachlehrerEmail || ''),
        item.bemerkungen ? 'Bemerkungen: ' + item.bemerkungen : ''
    ]
        .filter(Boolean)
        .join('\\n');

    const lines = [
        'BEGIN:VCALENDAR',
        'VERSION:2.0',
        'PRODID:-MS365-Schul-Tools-Foerderkurse-v1',
        'CALSCALE:GREGORIAN',
        'METHOD:PUBLISH'
    ];
    termine.forEach((t) => {
        const uid = (item.antragId || 'fk') + '-t' + t.index + '@ms365.schule';
        lines.push('BEGIN:VEVENT');
        lines.push('UID:' + uid);
        lines.push('DTSTAMP:' + toIcsUtc(new Date().toISOString()));
        lines.push('DTSTART:' + toIcsUtc(t.start));
        lines.push('DTEND:' + toIcsUtc(t.ende));
        lines.push('SUMMARY:' + escapeIcs('Förderkurs ' + title + ' · Termin ' + t.index));
        lines.push('DESCRIPTION:' + escapeIcs(desc));
        invitees.forEach((inv) => {
            lines.push('ATTENDEE;CN=' + escapeIcs(inv.email) + ':mailto:' + inv.email);
        });
        lines.push('END:VEVENT');
    });
    lines.push('END:VCALENDAR');
    return lines.join('\r\n');
}

/**
 * @param {string} ics
 * @param {string} [filename]
 */
export function downloadIcs(ics, filename) {
    const blob = new Blob([ics], { type: 'text/calendar;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename || 'foerderkurs.ics';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
}

/**
 * @param {Date|string} anchor
 */
export function fkCalAnchorDate(anchor) {
    if (anchor instanceof Date && !Number.isNaN(anchor.getTime())) return new Date(anchor);
    const iso = toIsoDateOnly(anchor) || toIsoDateOnly(new Date());
    return new Date(iso + 'T12:00:00');
}

/**
 * @param {string} dayIso
 * @param {number} hour
 * @param {number} minute
 */
export function slotStartLocal(dayIso, hour, minute) {
    const day = toIsoDateOnly(dayIso);
    if (!day) return '';
    return day + 'T' + pad(hour) + ':' + pad(minute);
}

/**
 * @param {object} hostItem form oder Detail-Item
 * @param {object} state
 * @param {{ prefix?: string, requiredHint?: boolean, excludeItemId?: string }} [opts]
 */
export function renderFkTerminPicker(hostItem, state, opts) {
    const o = opts || {};
    const prefix = o.prefix || 'fk-cal';
    const dauer =
        Number(state && state.defaultDauerMinuten) > 0
            ? Number(state.defaultDauerMinuten)
            : DEFAULT_DAUER_MINUTEN;
    const mode = resolveCalMode(state && state.calMode, { fallback: 'week' });
    const anchor = fkCalAnchorDate(state && state.calAnchorIso);
    const mine = normalizeTermine(hostItem, { dauerMinuten: dauer });
    const occupied = occupiedTermineFromItems(state && state.items, {
        excludeItemId: o.excludeItemId || (hostItem && hostItem.itemId) || ''
    });
    const mineStarts = new Set(mine.map((t) => t.start));

    const toolbar =
        '<div class="fk-cal__toolbar">' +
        '<div class="fk-cal__nav">' +
        '<button type="button" class="fb-btn fb-btn--ghost" data-' +
        prefix +
        '-nav="0">Heute</button>' +
        '<button type="button" class="fb-btn fb-btn--ghost" data-' +
        prefix +
        '-nav="-1" aria-label="Zurück">‹</button>' +
        '<strong class="fk-cal__title">' +
        esc(
            mode === 'month'
                ? monthLabelDe(anchor.getFullYear(), anchor.getMonth())
                : weekRangeLabelDe(startOfWeekMonday(anchor))
        ) +
        '</strong>' +
        '<button type="button" class="fb-btn fb-btn--ghost" data-' +
        prefix +
        '-nav="1" aria-label="Weiter">›</button>' +
        '</div>' +
        '<div class="fk-cal__modes" role="group" aria-label="Kalenderansicht">' +
        ['week', 'month']
            .map(
                (m) =>
                    '<button type="button" class="fk-cal__mode' +
                    (mode === m ? ' is-active' : '') +
                    '" data-' +
                    prefix +
                    '-mode="' +
                    m +
                    '">' +
                    (m === 'week' ? 'Woche' : 'Monat') +
                    '</button>'
            )
            .join('') +
        '</div></div>';

    let body = '';
    if (mode === 'month') {
        const days = monthGridDays(anchor.getFullYear(), anchor.getMonth());
        const today = toIsoDateOnly(new Date());
        body =
            '<div class="fk-cal__month" role="grid" aria-label="Monat">' +
            ['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So']
                .map((d) => '<div class="fk-cal__mhead">' + d + '</div>')
                .join('') +
            days
                .map((d) => {
                    const iso = toIsoDateOnly(d);
                    const inMonth = d.getMonth() === anchor.getMonth();
                    const countMine = mine.filter((t) => String(t.start).startsWith(iso)).length;
                    const countBusy = occupied.filter((t) => String(t.start).startsWith(iso)).length;
                    return (
                        '<button type="button" class="fk-cal__mday' +
                        (inMonth ? '' : ' is-out') +
                        (iso === today ? ' is-today' : '') +
                        '" data-' +
                        prefix +
                        '-day="' +
                        esc(iso) +
                        '"><span class="fk-cal__mnum">' +
                        d.getDate() +
                        '</span>' +
                        (countMine
                            ? '<span class="fk-cal__mdot fk-cal__mdot--mine">' + countMine + '</span>'
                            : '') +
                        (countBusy
                            ? '<span class="fk-cal__mdot fk-cal__mdot--busy">' + countBusy + '</span>'
                            : '') +
                        '</button>'
                    );
                })
                .join('') +
            '</div>' +
            '<p class="fk-field-hint">Tag wählen → Wochenraster zum Buchen.</p>';
    } else {
        const days = weekDays(startOfWeekMonday(anchor));
        const startH = WEEK_GRID_START_HOUR;
        const endH = WEEK_GRID_END_HOUR;
        const step = SLOT_STEP_MINUTEN;
        const slotsPerHour = Math.max(1, Math.round(60 / step));
        const todayIso = toIsoDateOnly(new Date());
        const head =
            '<div class="fk-cal__whead"><div class="fk-cal__gutter" aria-hidden="true"></div><div class="fk-cal__days">' +
            days
                .map((d) => {
                    const iso = toIsoDateOnly(d);
                    let wd = '';
                    try {
                        wd = new Intl.DateTimeFormat('de-AT', { weekday: 'short' }).format(d);
                    } catch {
                        wd = '';
                    }
                    return (
                        '<div class="fk-cal__dayhead' +
                        (iso === todayIso ? ' is-today' : '') +
                        '"><span class="fk-cal__wd">' +
                        esc(wd) +
                        '</span><strong class="fk-cal__dn">' +
                        d.getDate() +
                        '</strong></div>'
                    );
                })
                .join('') +
            '</div></div>';

        const rows = [];
        for (let h = startH; h < endH; h++) {
            for (let s = 0; s < slotsPerHour; s++) {
                const minute = s * step;
                const label = s === 0 ? pad(h) + ':00' : '';
                const cells = days
                    .map((d) => {
                        const iso = toIsoDateOnly(d);
                        const start = slotStartLocal(iso, h, minute);
                        const endeApprox = new Date(new Date(start).getTime() + dauer * 60000);
                        const endeStr =
                            toIsoDateOnly(endeApprox) +
                            'T' +
                            pad(endeApprox.getHours()) +
                            ':' +
                            pad(endeApprox.getMinutes());
                        const isMine = mineStarts.has(start) ||
                            mine.some(
                                (t) =>
                                    t.start <= start &&
                                    t.ende > start
                            );
                        const busyHit = occupied.find(
                            (t) => t.start < endeStr && start < t.ende
                        );
                        let cls = 'fk-cal__slot';
                        let title = formatTimeHm(start) + ' · ' + dauer + ' Min.';
                        let attrs = 'data-' + prefix + '-slot="' + esc(start) + '"';
                        if (isMine) {
                            cls += ' is-mine';
                            title = 'Gewählt – erneut klicken zum Entfernen';
                        } else if (busyHit) {
                            cls += ' is-busy';
                            title = 'Belegt: ' + (busyHit.title || 'anderer Kurs');
                            attrs += ' disabled aria-disabled="true"';
                        } else {
                            cls += ' is-free';
                        }
                        return (
                            '<button type="button" class="' +
                            cls +
                            '" ' +
                            attrs +
                            ' title="' +
                            esc(title) +
                            '"></button>'
                        );
                    })
                    .join('');
                rows.push(
                    '<div class="fk-cal__row">' +
                        '<div class="fk-cal__gutter">' +
                        (label ? '<span>' + label + '</span>' : '') +
                        '</div>' +
                        '<div class="fk-cal__slots">' +
                        cells +
                        '</div></div>'
                );
            }
        }
        body =
            '<div class="fk-cal__week">' +
            head +
            '<div class="fk-cal__wbody">' +
            rows.join('') +
            '</div></div>' +
            '<p class="fk-field-hint">Klick auf freien Slot bucht ' +
            dauer +
            ' Min. (Setup-Dauer). Belegte Flächen = andere Förderkurse.</p>';
    }

    const list =
        '<div class="fk-cal__selected">' +
        '<div class="fk-tn-head"><strong>Gewählte Termine</strong><span class="fk-count">' +
        mine.length +
        '</span></div>' +
        (mine.length
            ? '<ul class="fk-cal__list">' +
              mine
                  .map(
                      (t) =>
                          '<li><span>' +
                          esc(String(t.start).replace('T', ' ')) +
                          ' – ' +
                          esc(formatTimeHm(t.ende)) +
                          '</span><button type="button" class="fb-btn fb-btn--ghost" data-' +
                          prefix +
                          '-remove="' +
                          esc(t.id) +
                          '" aria-label="Termin entfernen">Entfernen</button></li>'
                  )
                  .join('') +
              '</ul>'
            : '<p class="fk-quiet">' +
              (o.requiredHint
                  ? 'Noch kein Termin – vor TL-Freigabe mind. einer nötig.'
                  : 'Optional beim Antrag – später ergänzbar.') +
              '</p>') +
        '</div>';

    return (
        '<div class="fk-cal" data-' +
        prefix +
        '="' +
        esc(prefix) +
        '">' +
        toolbar +
        body +
        list +
        '</div>'
    );
}

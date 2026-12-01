/**
 * Reine Hilfsfunktionen für Elternsprechtag / Microsoft Bookings (ohne DOM/Graph).
 */

const WEEKDAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
const WEEKDAY_DE = {
    sunday: 'Sonntag',
    monday: 'Montag',
    tuesday: 'Dienstag',
    wednesday: 'Mittwoch',
    thursday: 'Donnerstag',
    friday: 'Freitag',
    saturday: 'Samstag'
};

/** @param {string} isoDate YYYY-MM-DD */
export function weekdayFromIsoDate(isoDate) {
    const m = String(isoDate || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return null;
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    const dt = new Date(y, mo - 1, d, 12, 0, 0);
    if (Number.isNaN(dt.getTime())) return null;
    return WEEKDAYS[dt.getDay()] || null;
}

export function weekdayLabelDe(day) {
    return WEEKDAY_DE[day] || String(day || '');
}

/** @param {string} hhmm "15:00" oder "15:00:00" */
export function toBookingsTime(hhmm) {
    const s = String(hhmm || '').trim();
    const m = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
    if (!m) return null;
    const h = Math.min(23, Math.max(0, Number(m[1])));
    const min = Math.min(59, Math.max(0, Number(m[2])));
    const sec = m[3] != null ? Math.min(59, Math.max(0, Number(m[3]))) : 0;
    const pad = function (n) {
        return String(n).padStart(2, '0');
    };
    return pad(h) + ':' + pad(min) + ':' + pad(sec) + '.0000000';
}

/** @param {number} minutes */
export function durationIsoFromMinutes(minutes) {
    const n = Math.round(Number(minutes));
    if (!Number.isFinite(n) || n < 5 || n > 120) return null;
    return 'PT' + n + 'M';
}

/** @param {string|undefined|null} duration ISO-8601-Dauer wie PT10M */
export function parseBookingsDurationMinutes(duration) {
    const m = String(duration || '').trim().match(/^PT(\d+(?:\.\d+)?)M$/i);
    if (!m) return null;
    const n = Math.round(Number(m[1]));
    return Number.isFinite(n) && n >= 5 && n <= 120 ? n : null;
}

/** @param {string|undefined|null} duration */
export function parseIsoDurationHours(duration) {
    const s = String(duration || '').trim();
    let m = s.match(/^P(?:0D)?T(\d+(?:\.\d+)?)H$/i);
    if (m) return Math.round(Number(m[1]));
    m = s.match(/^P(\d+)DT(\d+(?:\.\d+)?)H$/i);
    if (m) return Math.round(Number(m[1]) * 24 + Number(m[2]));
    m = s.match(/^P(\d+(?:\.\d+)?)D$/i);
    if (m) return Math.round(Number(m[1]) * 24);
    return null;
}

/** @param {string|undefined|null} duration */
export function parseIsoDurationDays(duration) {
    const s = String(duration || '').trim();
    const m = s.match(/^P(\d+(?:\.\d+)?)D$/i);
    if (!m) return null;
    const n = Math.round(Number(m[1]));
    return Number.isFinite(n) && n >= 0 ? n : null;
}

/**
 * Übernimmt bekannte Angaben eines bestehenden Bookings-Dienstes in die App.
 * @param {object|null|undefined} service
 * @returns {{ serviceId: string, name: string, date: string, start: string, end: string, duration: number|null, staffMemberIds: string[], webUrl: string }}
 */
export function existingBookingServiceModel(service, customQuestions) {
    const s = service || {};
    const policy = s.schedulingPolicy || {};
    const availability = Array.isArray(policy.customAvailabilities)
        ? policy.customAvailabilities.find(function (item) {
              return item && (
                  item.startDate ||
                  item.endDate ||
                  item.businessHours ||
                  item.timeSlots
              );
          })
        : null;
    const date =
        String((availability && (availability.startDate || availability.endDate)) || '').trim().slice(0, 10);
    let start = '';
    let end = '';
    const businessHours = availability && availability.businessHours;
    const directSlots = availability && availability.timeSlots;
    if (Array.isArray(directSlots) && directSlots.length) {
        start = String(directSlots[0].startTime || '').slice(0, 5);
        end = String(directSlots[0].endTime || '').slice(0, 5);
    } else if (Array.isArray(businessHours)) {
        for (let i = 0; i < businessHours.length; i++) {
            const slots = businessHours[i] && businessHours[i].timeSlots;
            if (Array.isArray(slots) && slots.length) {
                start = String(slots[0].startTime || '').slice(0, 5);
                end = String(slots[0].endTime || '').slice(0, 5);
                break;
            }
        }
    } else if (businessHours && Array.isArray(businessHours.timeSlots)) {
        const slot = businessHours.timeSlots[0];
        start = String(slot && slot.startTime || '').slice(0, 5);
        end = String(slot && slot.endTime || '').slice(0, 5);
    }
    const staffMemberIds = Array.isArray(s.staffMemberIds)
        ? s.staffMemberIds.map(function (id) { return String(id || '').trim(); }).filter(Boolean)
        : [];
    const maximumAdvanceDays = parseIsoDurationDays(policy.maximumAdvance);
    let bookingOpenDate = '';
    if (/^\d{4}-\d{2}-\d{2}$/.test(date) && maximumAdvanceDays != null) {
        const event = new Date(date + 'T12:00:00');
        event.setDate(event.getDate() - maximumAdvanceDays);
        bookingOpenDate =
            event.getFullYear() + '-' +
            String(event.getMonth() + 1).padStart(2, '0') + '-' +
            String(event.getDate()).padStart(2, '0');
    }
    const questions = Array.isArray(customQuestions) ? customQuestions : [];
    const questionById = new Map();
    questions.forEach(function (question) {
        if (question && question.id) questionById.set(String(question.id), question);
    });
    const assignments = Array.isArray(s.customQuestions) ? s.customQuestions : [];
    const resolvedQuestions = assignments.map(function (assignment) {
        const questionId = String((assignment && assignment.questionId) || '').trim();
        const question = questionById.get(questionId) || {};
        return {
            questionId: questionId,
            displayName: String(question.displayName || '').trim(),
            answerInputType: String(question.answerInputType || '').trim(),
            answerOptions: Array.isArray(question.answerOptions) ? question.answerOptions.slice() : [],
            isRequired: !!(assignment && assignment.isRequired)
        };
    }).filter(function (question) {
        return !!question.questionId || !!question.displayName;
    });
    const notes = String(s.notes || s.additionalInformation || '').trim();
    const locationName =
        s.defaultLocation && typeof s.defaultLocation === 'object'
            ? String(s.defaultLocation.displayName || '').trim()
            : String(s.defaultLocation || '').trim();
    return {
        serviceId: String(s.id || '').trim(),
        name: String(s.displayName || '').trim(),
        date: /^\d{4}-\d{2}-\d{2}$/.test(date) ? date : '',
        start: /^\d{2}:\d{2}$/.test(start) ? start : '',
        end: /^\d{2}:\d{2}$/.test(end) ? end : '',
        duration: parseBookingsDurationMinutes(s.defaultDuration),
        bookingOpenDate: bookingOpenDate,
        minimumLeadHours: parseIsoDurationHours(policy.minimumLeadTime),
        maximumAdvanceDays: maximumAdvanceDays,
        maximumAttendeesCount: Number.isFinite(Number(s.maximumAttendeesCount))
            ? Number(s.maximumAttendeesCount)
            : 1,
        allowStaffSelection: policy.allowStaffSelection !== false,
        meetingInvite: policy.isMeetingInviteToCustomersEnabled !== false,
        sendConfirmations: policy.sendConfirmationsToOwner !== false,
        isHiddenFromCustomers: !!s.isHiddenFromCustomers,
        isCustomerAllowedToManageBooking: !!s.isCustomerAllowedToManageBooking,
        isAnonymousJoinEnabled: !!s.isAnonymousJoinEnabled,
        smsNotificationsEnabled: !!s.smsNotificationsEnabled,
        languageTag: String(s.languageTag || '').trim(),
        locationName: locationName,
        notes: notes,
        staffMemberIds: staffMemberIds,
        webUrl: String(s.webUrl || s.bookingPageUrl || s.publicUrl || '').trim(),
        customQuestions: resolvedQuestions
    };
}

/**
 * Wochenmuster für einen Wochentag (Hilfsbau für customAvailabilities / businessHours).
 * @param {{ weekday: string, startTime: string, endTime: string }} opts
 */
export function buildBusinessHoursForDay(opts) {
    const day = String((opts && opts.weekday) || '').toLowerCase();
    const start = opts && opts.startTime;
    const end = opts && opts.endTime;
    if (!WEEKDAYS.includes(day) || !start || !end) return null;
    return WEEKDAYS.map(function (wd) {
        if (wd !== day) {
            return { day: wd, timeSlots: [] };
        }
        return {
            day: wd,
            timeSlots: [{ startTime: start, endTime: end }]
        };
    });
}

/**
 * Kalendertage zwischen zwei ISO-Daten (to − from), ganzzahlig.
 * @param {string} fromIso
 * @param {string} toIso
 */
export function calendarDaysBetween(fromIso, toIso) {
    const a = String(fromIso || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    const b = String(toIso || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!a || !b) return null;
    const d0 = new Date(Number(a[1]), Number(a[2]) - 1, Number(a[3]), 12, 0, 0);
    const d1 = new Date(Number(b[1]), Number(b[2]) - 1, Number(b[3]), 12, 0, 0);
    if (Number.isNaN(d0.getTime()) || Number.isNaN(d1.getTime())) return null;
    return Math.round((d1.getTime() - d0.getTime()) / 86400000);
}

/**
 * maximumAdvance so, dass der Sprechtag erst ab bookingOpenDate buchbar wird.
 * @param {string} bookingOpenIso
 * @param {string} eventIso
 */
export function maximumAdvanceForOpenDate(bookingOpenIso, eventIso) {
    const days = calendarDaysBetween(bookingOpenIso, eventIso);
    if (days == null) return null;
    if (days < 0) return null;
    return 'P' + Math.max(0, Math.min(365, days)) + 'D';
}

/**
 * Dienst-Scheduling: generell nicht buchbar, nur am konkreten Sprechtag.
 * Freischaltung über maximumAdvance (ab bookingOpenDate).
 * @param {{ eventDate: string, startHhmm: string, endHhmm: string, durationMin: number, bookingOpenDate: string }} opts
 */
export function buildSingleDayServiceSchedulingPolicy(opts) {
    const eventDate = String((opts && opts.eventDate) || '').trim();
    const openDate = String((opts && opts.bookingOpenDate) || '').trim();
    const weekday = weekdayFromIsoDate(eventDate);
    const startTime = toBookingsTime(opts && opts.startHhmm);
    const endTime = toBookingsTime(opts && opts.endHhmm);
    const duration = durationIsoFromMinutes(opts && opts.durationMin);
    const maxAdvance = maximumAdvanceForOpenDate(openDate || eventDate, eventDate);
    if (!weekday || !startTime || !endTime || !duration || !maxAdvance) return null;
    const hours = buildBusinessHoursForDay({
        weekday: weekday,
        startTime: startTime,
        endTime: endTime
    });
    if (!hours) return null;
    return {
        allowStaffSelection: true,
        timeSlotInterval: duration,
        minimumLeadTime: 'PT30M',
        maximumAdvance: maxAdvance,
        sendConfirmationsToOwner: true,
        isMeetingInviteToCustomersEnabled: true,
        generalAvailability: {
            availabilityType: 'notBookable'
        },
        customAvailabilities: [
            {
                '@odata.type': '#microsoft.graph.bookingsAvailabilityWindow',
                availabilityType: 'customWeeklyHours',
                startDate: eventDate,
                endDate: eventDate,
                businessHours: hours
            }
        ]
    };
}

/**
 * @param {{ teachers: Array<{ code?: string, name?: string, email?: string }>, selectedEmails?: Set<string>|null }} input
 */
export function normalizeTeacherRows(input) {
    const list = Array.isArray(input && input.teachers) ? input.teachers : [];
    const selected = input && input.selectedEmails instanceof Set ? input.selectedEmails : null;
    return list
        .map(function (t) {
            const email = String((t && t.email) || '')
                .trim()
                .toLowerCase();
            const code = String((t && t.code) || '')
                .trim()
                .toUpperCase();
            const name = String((t && t.name) || '').trim() || code || email;
            if (!email) {
                return {
                    code: code,
                    name: name,
                    email: '',
                    selected: false,
                    skipReason: 'keine E-Mail'
                };
            }
            return {
                code: code,
                name: name,
                email: email,
                selected: selected ? selected.has(email) : true,
                skipReason: ''
            };
        })
        .filter(function (t) {
            return t.email || t.code || t.name;
        })
        .sort(function (a, b) {
            return String(a.name || a.code).localeCompare(String(b.name || b.code), 'de');
        });
}

/**
 * @param {string} a
 * @param {string} b
 */
export function emailsEqual(a, b) {
    return String(a || '')
        .trim()
        .toLowerCase() ===
        String(b || '')
            .trim()
            .toLowerCase();
}

/**
 * Vorschlag für Dienstnamen im Schulstil: „Termin Elternsprechtag 2026“.
 * @param {string} isoDate
 */
export function defaultServiceNameForDate(isoDate) {
    const m = String(isoDate || '').trim().match(/^(\d{4})-/);
    const year = m ? m[1] : String(new Date().getFullYear());
    return 'Termin Elternsprechtag ' + year;
}

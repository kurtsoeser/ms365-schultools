/**
 * Validierung, Statusübergänge, Filter, Invitees – Förderkurse.
 */
import {
    STATUS_CHOICES,
    STATUS_LABELS,
    resolveMinTeilnehmende,
    DEFAULT_DAUER_MINUTEN,
    MAX_TERMINE
} from './foerderkurse-planer-schema.js';
import {
    toIsoDateOnly,
    toIsoDateTimeLocal,
    toSharePointDateTime,
    toDateTimeMs,
    hasClockTime
} from '../freistellung-planer/freistellung-planer-logic.js';

export {
    toIsoDateOnly,
    toIsoDateTimeLocal,
    toSharePointDateTime,
    toDateTimeMs,
    hasClockTime
};

/**
 * @param {string} status
 */
export function normalizeStatus(status) {
    const s = String(status || '')
        .trim()
        .toLowerCase()
        .replace(/\s+/g, '_');
    const aliases = {
        ausstehend: 'beantragt',
        draft: 'entwurf',
        approved: 'genehmigt',
        rejected: 'abgelehnt',
        cancelled: 'abgesagt',
        canceled: 'abgesagt'
    };
    const mapped = aliases[s] || s;
    const hit = STATUS_CHOICES.find((x) => x === mapped);
    return hit || 'beantragt';
}

/**
 * @param {string} status
 */
export function statusLabel(status) {
    const n = normalizeStatus(status);
    return STATUS_LABELS[n] || n;
}

/**
 * @param {string} text
 * @returns {string[]}
 */
export function parseTeilnehmendeLines(text) {
    return String(text || '')
        .split(/[\n;,]+/)
        .map((s) => s.trim())
        .filter(Boolean);
}

/**
 * @param {string} emailsText
 * @returns {string[]}
 */
export function parseEmailList(emailsText) {
    const out = [];
    const seen = new Set();
    parseTeilnehmendeLines(emailsText).forEach((raw) => {
        const m = String(raw)
            .toLowerCase()
            .match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/i);
        const em = m ? m[0].toLowerCase() : '';
        if (em && !seen.has(em)) {
            seen.add(em);
            out.push(em);
        }
    });
    return out;
}

/**
 * @param {object} draft
 * @returns {number}
 */
export function countTeilnehmende(draft) {
    if (draft && Array.isArray(draft.teilnehmende) && draft.teilnehmende.length) {
        const seen = new Set();
        draft.teilnehmende.forEach((row) => {
            const em = String((row && row.email) || '')
                .trim()
                .toLowerCase();
            if (em.includes('@')) seen.add(em);
        });
        if (seen.size) return seen.size;
    }
    const emails = parseEmailList(draft && draft.teilnehmendeEmails);
    if (emails.length) return emails.length;
    return parseTeilnehmendeLines(draft && draft.teilnehmendeText).length;
}

/**
 * @param {string} startLocal
 * @param {number} dauerMin
 */
export function endFromStartAndDauer(startLocal, dauerMin) {
    const start = toIsoDateTimeLocal(startLocal);
    if (!start) return '';
    const ms = toDateTimeMs(start);
    if (!Number.isFinite(ms)) return '';
    const d = Number(dauerMin) > 0 ? Number(dauerMin) : DEFAULT_DAUER_MINUTEN;
    const end = new Date(ms + d * 60 * 1000);
    const pad = (n) => String(n).padStart(2, '0');
    return (
        end.getFullYear() +
        '-' +
        pad(end.getMonth() + 1) +
        '-' +
        pad(end.getDate()) +
        'T' +
        pad(end.getHours()) +
        ':' +
        pad(end.getMinutes())
    );
}

/**
 * @param {object} draft
 * @param {{
 *   requireMinTeilnehmende?: boolean,
 *   minTeilnehmende?: number,
 *   forSubmit?: boolean,
 *   step?: number,
 *   stammdaten?: { subjects?: object[], classes?: object[], teachers?: object[], faecher?: string[], klassen?: string[] },
 *   requireCatalog?: boolean
 * }} [opts]
 */
export function validateAntrag(draft, opts) {
    const o = opts || {};
    const forSubmit = o.forSubmit !== false;
    const requireMin = o.requireMinTeilnehmende !== false;
    const minTn = resolveMinTeilnehmende(o);
    const step = o.step == null ? null : Number(o.step);
    const stam = o.stammdaten || null;
    const requireCatalog = !!stam && o.requireCatalog !== false;
    const errors = [];

    const subjects = (stam && (stam.subjects || stam.faecher)) || [];
    const classes = (stam && (stam.classes || stam.klassen)) || [];
    const teachers = (stam && stam.teachers) || [];
    const fachLabels = subjects.map((s) =>
        String((s && (s.name || s.code || s)) || '')
            .trim()
            .toLowerCase()
    );
    const klasseLabels = classes.map((c) =>
        String((c && (c.name || c.code || c)) || '')
            .trim()
            .toLowerCase()
    );
    const teacherEmails = new Set(
        teachers
            .map((t) =>
                String((t && t.email) || '')
                    .trim()
                    .toLowerCase()
            )
            .filter((e) => e.includes('@'))
    );

    if (step == null || step === 0 || forSubmit) {
        if (!String(draft.fach || '').trim()) errors.push('Fach fehlt.');
        else if (requireCatalog && fachLabels.length && !fachLabels.includes(String(draft.fach).trim().toLowerCase())) {
            errors.push('Fach bitte aus der Fächerliste wählen.');
        }
        if (!String(draft.klasse || '').trim()) errors.push('Klasse fehlt.');
        else if (
            requireCatalog &&
            klasseLabels.length &&
            !klasseLabels.includes(String(draft.klasse).trim().toLowerCase())
        ) {
            errors.push('Klasse bitte aus der Klassenliste wählen.');
        }
        if (!String(draft.fachlehrerEmail || '').trim().includes('@')) {
            errors.push('Fachlehrer:in fehlt.');
        } else if (
            requireCatalog &&
            teacherEmails.size &&
            !teacherEmails.has(String(draft.fachlehrerEmail).trim().toLowerCase())
        ) {
            errors.push('Fachlehrer:in bitte aus der Lehrerliste wählen.');
        }
        if (
            String(draft.trainingslehrerEmail || '')
                .trim()
                .includes('@') &&
            requireCatalog &&
            teacherEmails.size &&
            !teacherEmails.has(String(draft.trainingslehrerEmail).trim().toLowerCase())
        ) {
            errors.push('Trainingslehrer:in bitte aus der Lehrerliste wählen.');
        }
        if (requireCatalog && (!fachLabels.length || !klasseLabels.length || !teacherEmails.size)) {
            errors.push(
                'Schul-Stammdaten unvollständig (Fächer/Klassen/Lehrer). Bitte IT: Listen prüfen.'
            );
        }
    }

    const n = countTeilnehmende(draft);
    if (requireMin && (forSubmit || step === 1 || step == null)) {
        if (n < minTn) {
            errors.push('Mindestens ' + minTn + ' Teilnehmer:innen nötig (aktuell ' + n + ').');
        }
    }

    if (step == null || forSubmit) {
        if (!String(draft.antragstellerEmail || '').trim().includes('@')) {
            errors.push('Antragsteller-E-Mail fehlt (Anmeldung).');
        }
    }

    if (step == null || step === 2 || forSubmit) {
        const slots = normalizeTermine(draft);
        const starts = [];
        slots.forEach((slot, i) => {
            const label = 'Termin ' + (i + 1);
            if (!slot.start && !slot.ende) return;
            if (slot.start && !slot.ende) errors.push(label + ': Ende fehlt.');
            if (!slot.start && slot.ende) errors.push(label + ': Beginn fehlt.');
            if (slot.start && slot.ende && toDateTimeMs(slot.ende) <= toDateTimeMs(slot.start)) {
                errors.push(label + ': Ende muss nach Beginn liegen.');
            }
            if (slot.start) starts.push(slot.start);
        });
        if (new Set(starts).size !== starts.length) {
            errors.push('Doppelte Termin-Beginnzeiten.');
        }
        if (slots.length > MAX_TERMINE) {
            errors.push('Höchstens ' + MAX_TERMINE + ' Termine möglich.');
        }
    }
    return { ok: errors.length === 0, errors, anzahl: n };
}

/**
 * @param {object} item
 * @param {{ as?: string }} [opts]
 */
export function validateKoordinatorOk(item, opts) {
    const errors = [];
    if (!String(item.trainingslehrerEmail || '').trim().includes('@')) {
        errors.push('Trainingslehrer:in muss vor der Freigabe gesetzt sein.');
    }
    if (opts && opts.as === 'tl') {
        if (!normalizeTermine(item).length) {
            errors.push('Mindestens ein Termin mit Datum und Zeit nötig.');
        }
    }
    return { ok: errors.length === 0, errors };
}

/**
 * Erlaubte Statusübergänge (App).
 * @param {string} from
 * @param {string} to
 * @param {string} role einreicher|koordinator|trainingslehrer|admin
 */
export function canTransition(from, to, role) {
    const f = normalizeStatus(from);
    const t = normalizeStatus(to);
    const r = String(role || '');
    if (f === t) return true;
    if (r === 'admin' || r === 'koordinator') {
        if (f === 'beantragt' && (t === 'koordinator_ok' || t === 'nachforderung' || t === 'abgelehnt'))
            return true;
        if (f === 'nachforderung' && (t === 'beantragt' || t === 'abgelehnt' || t === 'koordinator_ok'))
            return true;
        if (f === 'genehmigt' && t === 'abgesagt') return true;
        if (f === 'entwurf' && t === 'beantragt') return true;
    }
    if (r === 'trainingslehrer' || r === 'admin' || r === 'koordinator') {
        if (f === 'koordinator_ok' && (t === 'genehmigt' || t === 'abgelehnt')) return true;
    }
    if (r === 'einreicher' || r === 'admin') {
        if (f === 'entwurf' && t === 'beantragt') return true;
        if (f === 'nachforderung' && t === 'beantragt') return true;
    }
    return false;
}

/**
 * Zielstatus einer Detail-Aktion.
 * @param {string} action
 * @returns {string|''}
 */
export function targetStatusForAction(action) {
    const a = String(action || '');
    if (a === 'koord-ok') return 'koordinator_ok';
    if (a === 'nachforderung') return 'nachforderung';
    if (a === 'ablehnen') return 'abgelehnt';
    if (a === 'tl-ok') return 'genehmigt';
    if (a === 'absagen') return 'abgesagt';
    if (a === 'resubmit') return 'beantragt';
    return '';
}

/**
 * @param {string} kalenderStatus
 */
export function normalizeKalenderStatus(kalenderStatus) {
    const s = String(kalenderStatus || '')
        .trim()
        .toLowerCase();
    if (s === 'gesendet' || s === 'sent') return 'gesendet';
    if (s === 'storniert' || s === 'cancelled' || s === 'canceled') return 'storniert';
    return 'offen';
}

/**
 * Kalender nicht zurücksetzen, wenn PA/App bereits gesendet hat.
 * @param {object} item
 * @param {string} nextStatus
 */
export function resolveKalenderStatusForTransition(item, nextStatus) {
    const cur = normalizeKalenderStatus(item && item.kalenderStatus);
    const st = normalizeStatus(nextStatus);
    if (st === 'abgesagt') return 'storniert';
    if (st === 'abgelehnt') return cur === 'gesendet' ? 'storniert' : cur;
    if (st === 'genehmigt') return cur === 'gesendet' ? 'gesendet' : 'offen';
    return cur;
}

/**
 * Prüft, ob ein Live-Status die gewünschte Aktion noch zulässt (Doppelweg PA/App).
 * @param {object} liveItem
 * @param {string} action
 * @param {string} role
 * @returns {{ ok: boolean, noop?: boolean, message?: string, targetStatus?: string }}
 */
export function evaluateDualPathAction(liveItem, action, role) {
    const target = targetStatusForAction(action);
    if (!target) return { ok: false, message: 'Unbekannte Aktion.' };
    const from = normalizeStatus(liveItem && liveItem.status);
    if (from === target) {
        return {
            ok: true,
            noop: true,
            targetStatus: target,
            message:
                'Status ist bereits „' +
                statusLabel(target) +
                '“ (vermutlich über Teams/Approvals). Keine erneute Änderung nötig.'
        };
    }
    if (!canTransition(from, target, role)) {
        return {
            ok: false,
            targetStatus: target,
            message:
                'Aktion nicht mehr möglich: aktueller Status ist „' +
                statusLabel(from) +
                '“. Vermutlich bereits in Teams/Approvals oder in der App entschieden. Bitte Ansicht aktualisieren.'
        };
    }
    return { ok: true, targetStatus: target };
}

/**
 * @param {string} a
 * @param {string} b
 */
export function emailsMatch(a, b) {
    const x = String(a || '')
        .trim()
        .toLowerCase();
    const y = String(b || '')
        .trim()
        .toLowerCase();
    return !!x && !!y && x === y;
}

/**
 * @param {object} item
 * @param {string} accountEmail
 */
export function itemOwnedByAccount(item, accountEmail) {
    return emailsMatch(item && item.antragstellerEmail, accountEmail);
}

/**
 * @param {object} item
 * @param {string} accountEmail
 */
export function itemHasParticipant(item, accountEmail) {
    const em = String(accountEmail || '')
        .trim()
        .toLowerCase();
    if (!em) return false;
    return parseEmailList(item && item.teilnehmendeEmails).includes(em);
}

/**
 * @param {object} item
 * @param {string} accountEmail
 */
export function itemIsTrainingslehrer(item, accountEmail) {
    return emailsMatch(item && item.trainingslehrerEmail, accountEmail);
}

/**
 * @param {object} item
 * @param {string} accountEmail
 */
export function itemIsFachlehrer(item, accountEmail) {
    return emailsMatch(item && item.fachlehrerEmail, accountEmail);
}

/**
 * @param {object[]} items
 * @param {object} filters
 * @param {{ scope: string, accountEmail?: string, koordinatorEmails?: string[] }} scope
 */
export function filterItems(items, filters, scope) {
    const f = filters || {};
    const email = String(scope.accountEmail || '')
        .trim()
        .toLowerCase();
    const scopeMode = String(scope.scope || 'mine');
    const koord = (scope.koordinatorEmails || []).map((e) => String(e).toLowerCase());
    const isKoord = email && koord.some((k) => emailsMatch(k, email));

    return (items || []).filter((it) => {
        if (scopeMode === 'mine_owned') {
            if (!itemOwnedByAccount(it, email)) return false;
        } else if (scopeMode === 'mine_participant') {
            // Mitwirkung: Teilnehmer, aber nicht selbst eingereicht
            if (!itemHasParticipant(it, email) || itemOwnedByAccount(it, email)) return false;
        } else if (scopeMode === 'mine') {
            if (
                !itemOwnedByAccount(it, email) &&
                !itemHasParticipant(it, email) &&
                !itemIsFachlehrer(it, email) &&
                !itemIsTrainingslehrer(it, email)
            ) {
                return false;
            }
        } else if (scopeMode === 'mine_lehrer') {
            // Lehrkraft: Kurse als TL oder Fachlehrer:in (nicht nur Schüler-Mitwirkung)
            if (!itemIsTrainingslehrer(it, email) && !itemIsFachlehrer(it, email)) {
                return false;
            }
        } else if (scopeMode === 'inbox_koord') {
            if (!isKoord && scope.role !== 'admin' && scope.role !== 'koordinator') return false;
            const st = normalizeStatus(it.status);
            if (st !== 'beantragt' && st !== 'nachforderung') return false;
        } else if (scopeMode === 'inbox_tl') {
            if (
                !itemIsTrainingslehrer(it, email) &&
                scope.role !== 'admin' &&
                scope.role !== 'koordinator'
            ) {
                return false;
            }
            if (normalizeStatus(it.status) !== 'koordinator_ok') return false;
        } else if (scopeMode === 'all') {
            /* admin / koordinator */
        }

        if (f.status && normalizeStatus(it.status) !== normalizeStatus(f.status)) return false;
        if (f.fach && String(it.fach || '') !== String(f.fach)) return false;
        if (f.klasse && String(it.klasse || '') !== String(f.klasse)) return false;
        if (f.q) {
            const hay = [
                it.fach,
                it.klasse,
                it.bemerkungen,
                it.fachlehrerName,
                it.trainingslehrerName,
                it.teilnehmendeText,
                it.antragstellerName
            ]
                .join(' ')
                .toLowerCase();
            if (!hay.includes(String(f.q).trim().toLowerCase())) return false;
        }
        return true;
    });
}

/**
 * @param {string|unknown} raw
 * @returns {{ id?: string, start: string, ende: string }[]}
 */
export function parseTermineJson(raw) {
    if (Array.isArray(raw)) return raw;
    const s = String(raw || '').trim();
    if (!s) return [];
    try {
        const parsed = JSON.parse(s);
        return Array.isArray(parsed) ? parsed : [];
    } catch {
        return [];
    }
}

/**
 * @param {{ start: string, ende: string }[]} list
 */
export function serializeTermineJson(list) {
    const clean = (Array.isArray(list) ? list : [])
        .map((t) => ({
            start: toIsoDateTimeLocal(t && t.start) || '',
            ende: toIsoDateTimeLocal(t && t.ende) || ''
        }))
        .filter((t) => t.start && t.ende);
    return JSON.stringify(clean);
}

/**
 * Termine aus Array, TermineJson oder Legacy Termin1..3.
 * @param {object} item
 * @param {{ dauerMinuten?: number }} [opts]
 * @returns {{ id: string, index: number, start: string, ende: string }[]}
 */
export function normalizeTermine(item, opts) {
    const dauer =
        Number(opts && opts.dauerMinuten) > 0
            ? Number(opts.dauerMinuten)
            : DEFAULT_DAUER_MINUTEN;
    /** @type {{ id?: string, start?: string, ende?: string }[]} */
    let raw = [];
    if (Array.isArray(item && item.termine) && item.termine.length) {
        raw = item.termine;
    } else {
        const fromJson = parseTermineJson(item && (item.termineJson || item.TermineJson));
        if (fromJson.length) raw = fromJson;
        else {
            for (let i = 1; i <= 3; i++) {
                raw.push({
                    id: 'legacy-' + i,
                    start: item && item['termin' + i + 'Start'],
                    ende: item && item['termin' + i + 'Ende']
                });
            }
        }
    }
    const seen = new Set();
    const out = [];
    raw.forEach((t, i) => {
        const start = toIsoDateTimeLocal(t && t.start);
        if (!start || seen.has(start)) return;
        seen.add(start);
        const ende =
            toIsoDateTimeLocal(t && t.ende) || endFromStartAndDauer(start, dauer);
        if (!ende || toDateTimeMs(ende) <= toDateTimeMs(start)) return;
        out.push({
            id: String((t && t.id) || 't-' + start.replace(/[^\d]/g, '')),
            index: out.length + 1,
            start,
            ende
        });
        void i;
    });
    out.sort((a, b) => toDateTimeMs(a.start) - toDateTimeMs(b.start));
    out.forEach((t, i) => {
        t.index = i + 1;
    });
    return out.slice(0, MAX_TERMINE);
}

/**
 * Schreibt termine + termineJson + Termin1..3 (PA-Spiegel).
 * @param {object} item
 * @param {{ dauerMinuten?: number }} [opts]
 */
export function syncTermineFields(item, opts) {
    if (!item || typeof item !== 'object') return item;
    const list = normalizeTermine(item, opts);
    item.termine = list;
    item.termineJson = serializeTermineJson(list);
    for (let i = 1; i <= 3; i++) {
        const t = list[i - 1];
        item['termin' + i + 'Start'] = t ? t.start : '';
        item['termin' + i + 'Ende'] = t ? t.ende : '';
    }
    return item;
}

/**
 * @param {string} aStart
 * @param {string} aEnde
 * @param {string} bStart
 * @param {string} bEnde
 */
export function termineOverlap(aStart, aEnde, bStart, bEnde) {
    const as = toDateTimeMs(aStart);
    const ae = toDateTimeMs(aEnde);
    const bs = toDateTimeMs(bStart);
    const be = toDateTimeMs(bEnde);
    if (!(as && ae && bs && be)) return false;
    return as < be && bs < ae;
}

/**
 * Belegte Blöcke anderer Kurse (App-Liste).
 * @param {object[]} items
 * @param {{ excludeItemId?: string }} [opts]
 */
export function occupiedTermineFromItems(items, opts) {
    const exclude = String((opts && opts.excludeItemId) || '');
    const out = [];
    (items || []).forEach((it) => {
        if (!it) return;
        if (exclude && String(it.itemId) === exclude) return;
        const st = normalizeStatus(it.status);
        if (st === 'entwurf' || st === 'abgelehnt' || st === 'abgesagt') return;
        normalizeTermine(it).forEach((t) => {
            out.push({
                ...t,
                title: buildTitle(it) || it.fach || 'Kurs',
                itemId: it.itemId,
                status: st
            });
        });
    });
    return out;
}

/**
 * Slot klicken: hinzufügen oder eigenen Termin entfernen.
 * @param {object} item
 * @param {string} startLocal
 * @param {{ dauerMinuten?: number, occupied?: object[], max?: number }} [opts]
 */
export function toggleTerminAt(item, startLocal, opts) {
    const o = opts || {};
    const dauer = Number(o.dauerMinuten) > 0 ? Number(o.dauerMinuten) : DEFAULT_DAUER_MINUTEN;
    const max = Number(o.max) > 0 ? Number(o.max) : MAX_TERMINE;
    const start = toIsoDateTimeLocal(startLocal);
    if (!start) return { ok: false, message: 'Ungültige Startzeit.' };
    const ende = endFromStartAndDauer(start, dauer);
    const list = normalizeTermine(item, { dauerMinuten: dauer });
    const mineIdx = list.findIndex((t) => t.start === start || termineOverlap(t.start, t.ende, start, ende));
    if (mineIdx >= 0) {
        // Nur exakter Start oder Überlappung mit eigenem Slot → entfernen
        if (list[mineIdx].start === start || termineOverlap(list[mineIdx].start, list[mineIdx].ende, start, ende)) {
            list.splice(mineIdx, 1);
            item.termine = list;
            syncTermineFields(item, { dauerMinuten: dauer });
            return { ok: true, removed: true, termine: list };
        }
    }
    const busy = (o.occupied || []).some((b) => termineOverlap(b.start, b.ende, start, ende));
    if (busy) return { ok: false, message: 'Slot ist durch einen anderen Förderkurs belegt.' };
    if (list.length >= max) {
        return { ok: false, message: 'Höchstens ' + max + ' Termine möglich.' };
    }
    list.push({
        id: 't-' + start.replace(/[^\d]/g, ''),
        start,
        ende
    });
    item.termine = list;
    syncTermineFields(item, { dauerMinuten: dauer });
    return { ok: true, added: true, termine: normalizeTermine(item, { dauerMinuten: dauer }) };
}

/**
 * @param {object} item
 * @param {string} terminIdOrStart
 * @param {{ dauerMinuten?: number }} [opts]
 */
export function removeTermin(item, terminIdOrStart, opts) {
    const key = String(terminIdOrStart || '');
    const list = normalizeTermine(item, opts).filter(
        (t) => t.id !== key && t.start !== key && String(t.index) !== key
    );
    item.termine = list;
    syncTermineFields(item, opts);
    return list;
}

/**
 * @param {object} item
 * @returns {{ index: number, start: string, ende: string, id: string }[]}
 */
export function filledTermine(item) {
    return normalizeTermine(item);
}

/**
 * @param {object} item
 * @param {{ includeKoordinator?: boolean, koordinatorEmail?: string }} [opts]
 * @returns {{ email: string, role: string }[]}
 */
export function resolveInvitees(item, opts) {
    const o = opts || {};
    const seen = new Set();
    /** @type {{ email: string, role: string }[]} */
    const out = [];
    function add(email, role) {
        const em = String(email || '')
            .trim()
            .toLowerCase();
        if (!em.includes('@') || seen.has(em)) return;
        seen.add(em);
        out.push({ email: em, role });
    }
    add(item.trainingslehrerEmail, 'trainingslehrer');
    add(item.fachlehrerEmail, 'fachlehrer');
    add(item.antragstellerEmail, 'antragsteller');
    parseEmailList(item.teilnehmendeEmails).forEach((em) => add(em, 'teilnehmer'));
    if (o.includeKoordinator) add(o.koordinatorEmail, 'koordinator');
    return out;
}

/**
 * @param {object} item
 */
export function buildTitle(item) {
    const k = String(item.klasse || '').trim();
    const f = String(item.fach || '').trim();
    if (k && f) return k + ' – ' + f;
    return f || k || 'Förderkurs';
}

/**
 * Timeline-Einträge für den Drawer.
 * @param {object} item
 */
export function buildTimeline(item) {
    const steps = [];
    steps.push({
        id: 'antrag',
        label: 'Antrag',
        done: normalizeStatus(item.status) !== 'entwurf',
        meta: item.antragstellerName || item.antragstellerEmail || ''
    });
    steps.push({
        id: 'koord',
        label: 'Koordination',
        done: ['koordinator_ok', 'genehmigt', 'abgesagt'].includes(normalizeStatus(item.status)),
        meta: item.genehmigtVonKoordinator || '',
        failed: normalizeStatus(item.status) === 'abgelehnt' && !item.genehmigtVonKoordinator
    });
    steps.push({
        id: 'tl',
        label: 'Trainingslehrer:in',
        done: ['genehmigt', 'abgesagt'].includes(normalizeStatus(item.status)),
        meta: item.genehmigtVonTL || item.trainingslehrerName || '',
        failed: normalizeStatus(item.status) === 'abgelehnt' && !!item.genehmigtVonKoordinator
    });
    const kal = normalizeKalenderStatus(item.kalenderStatus);
    steps.push({
        id: 'kalender',
        label: 'Kalender',
        done: kal === 'gesendet',
        meta: kal,
        failed: kal === 'storniert'
    });
    return steps;
}

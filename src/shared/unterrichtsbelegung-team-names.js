/**
 * Teamnamen / Gruppenmail für Unterrichtsbelegung (gleiche Bausteine wie Kursteams-Muster).
 */

function normStr(v) {
    return String(v ?? '').trim();
}

function normCode(v) {
    return normStr(v).toUpperCase();
}

function sanitizeGruppenmailPart(value) {
    return normStr(value).replace(/\s+/g, '-');
}

/** Standardmuster: Schuljahr | Klasse | Fach */
export function defaultBelegungTeamNamePattern() {
    return [
        { type: 'yearPrefix' },
        { type: 'text', value: ' | ' },
        { type: 'klasse' },
        { type: 'text', value: ' | ' },
        { type: 'fach' }
    ];
}

/**
 * @param {object[]} pattern
 * @param {{ yearPrefix?: string, klasse?: string, fach?: string, gruppe?: string, lehrer?: string }} ctx
 */
export function buildBelegungTeamNameFromPattern(pattern, ctx) {
    const c = ctx && typeof ctx === 'object' ? ctx : {};
    const parts = [];
    (Array.isArray(pattern) ? pattern : defaultBelegungTeamNamePattern()).forEach(function (p) {
        if (!p || typeof p !== 'object') return;
        if (p.type === 'text') parts.push(String(p.value ?? ''));
        else if (p.type === 'yearPrefix') parts.push(String(c.yearPrefix ?? ''));
        else if (p.type === 'klasse') parts.push(String(c.klasse ?? ''));
        else if (p.type === 'fach') parts.push(String(c.fach ?? ''));
        else if (p.type === 'gruppe') parts.push(String(c.gruppe ?? ''));
        else if (p.type === 'lehrer') parts.push(String(c.lehrer ?? ''));
    });
    return parts.join('');
}

/**
 * @param {object[]} pattern
 * @param {{ yearPrefix?: string, klasse?: string, fach?: string, gruppe?: string, lehrer?: string }} ctx
 */
export function buildBelegungGruppenmailFromPattern(pattern, ctx) {
    const c = ctx && typeof ctx === 'object' ? ctx : {};
    const segments = [];
    (Array.isArray(pattern) ? pattern : defaultBelegungTeamNamePattern()).forEach(function (p) {
        if (!p || typeof p !== 'object' || p.type === 'text') return;
        let v = '';
        if (p.type === 'yearPrefix') v = sanitizeGruppenmailPart(c.yearPrefix);
        else if (p.type === 'klasse') v = sanitizeGruppenmailPart(c.klasse);
        else if (p.type === 'fach') v = sanitizeGruppenmailPart(c.fach);
        else if (p.type === 'gruppe') v = sanitizeGruppenmailPart(c.gruppe);
        else if (p.type === 'lehrer') v = sanitizeGruppenmailPart(c.lehrer);
        if (v) segments.push(v);
    });
    return segments.join('-').toLowerCase();
}

/**
 * Zeile ist bereit für Teamnamen (Klasse + Fach + Lehrkraft).
 * @param {object} row
 */
export function belegungRowReadyForTeamName(row) {
    const r = row && typeof row === 'object' ? row : {};
    const klasse = normStr(r.klasse);
    const fach = normStr(r.fach);
    const code = normCode(r.lehrerCode);
    const email = normStr(r.lehrerEmail).toLowerCase();
    return !!(klasse && fach && (code || (email && email.indexOf('@') !== -1)));
}

/**
 * Fehlende teamName/gruppenmail aus Muster erzeugen.
 * @param {object[]} rows
 * @param {{ yearPrefix?: string, pattern?: object[], onlyMissing?: boolean }} [opts]
 * @returns {{ rows: object[], filled: number, skipped: number }}
 */
export function applyTeamNamesToBelegungRows(rows, opts) {
    const o = opts && typeof opts === 'object' ? opts : {};
    const yearPrefix = normStr(o.yearPrefix);
    const pattern = Array.isArray(o.pattern) ? o.pattern : defaultBelegungTeamNamePattern();
    const onlyMissing = o.onlyMissing !== false;
    let filled = 0;
    let skipped = 0;
    const next = (Array.isArray(rows) ? rows : []).map(function (row) {
        const r = Object.assign({}, row);
        if (!belegungRowReadyForTeamName(r)) {
            skipped += 1;
            return r;
        }
        const hasName = !!normStr(r.teamName);
        const hasNick = !!normStr(r.gruppenmail);
        if (onlyMissing && hasName && hasNick) return r;
        const ctx = {
            yearPrefix: yearPrefix,
            klasse: normStr(r.klasse),
            fach: normStr(r.fach),
            gruppe: normStr(r.gruppe),
            lehrer: normCode(r.lehrerCode) || normStr(r.lehrerEmail).split('@')[0]
        };
        if (!hasName || !onlyMissing) {
            r.teamName = buildBelegungTeamNameFromPattern(pattern, ctx);
        }
        if (!hasNick || !onlyMissing) {
            r.gruppenmail = buildBelegungGruppenmailFromPattern(pattern, ctx);
        }
        filled += 1;
        return r;
    });
    return { rows: next, filled: filled, skipped: skipped };
}

export default {
    defaultBelegungTeamNamePattern,
    buildBelegungTeamNameFromPattern,
    buildBelegungGruppenmailFromPattern,
    belegungRowReadyForTeamName,
    applyTeamNamesToBelegungRows
};

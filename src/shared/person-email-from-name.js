/**
 * Erzeugt MS365-/Schul-E-Mail-Kandidaten aus Vor- und Nachnamen.
 * Berücksichtigt Umlaute, Leerzeichen/Bindestriche (Doppelnamen) und Kollisionen.
 *
 * firstNameMode:
 * - 'first' (Standard): nur der erste Vorname → Anna-Sophie → anna.nachname@…
 * - 'all': alle Vornamen → anna.sophie.nachname@…
 */
(function () {
    'use strict';

    var PATTERNS = [
        { id: 'vorname.nachname', label: 'vorname.nachname' },
        { id: 'nachname.vorname', label: 'nachname.vorname' },
        { id: 'v.nachname', label: 'v.nachname' },
        { id: 'vorname.n', label: 'vorname.n' },
        { id: 'vorname_nachname', label: 'vorname_nachname' },
        { id: 'nachname_vorname', label: 'nachname_vorname' }
    ];

    var FIRST_NAME_MODES = [
        { id: 'first', label: 'Nur 1. Vorname' },
        { id: 'all', label: 'Alle Vornamen' }
    ];

    function normStr(v) {
        return String(v == null ? '' : v).trim();
    }

    /** @returns {'first'|'all'} */
    function resolveFirstNameMode(mode) {
        const m = String(mode == null ? 'first' : mode)
            .trim()
            .toLowerCase();
        if (m === 'all' || m === 'alle' || m === 'full' || m === 'complete') return 'all';
        return 'first';
    }

    function stripDiacritics(s) {
        return String(s || '')
            .replace(/ä/g, 'ae')
            .replace(/ö/g, 'oe')
            .replace(/ü/g, 'ue')
            .replace(/Ä/g, 'Ae')
            .replace(/Ö/g, 'Oe')
            .replace(/Ü/g, 'Ue')
            .replace(/ß/g, 'ss')
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '');
    }

    function sanitizeToken(s) {
        return stripDiacritics(normStr(s))
            .toLowerCase()
            .replace(/[^a-z0-9]+/g, '')
            .replace(/^-+|-+$/g, '');
    }

    /** Teile bei Leerzeichen und Bindestrich, leere Tokens verwerfen. */
    function nameParts(s) {
        return normStr(s)
            .split(/[\s\-]+/)
            .map(sanitizeToken)
            .filter(Boolean);
    }

    function joinParts(parts, sep) {
        return (parts || []).filter(Boolean).join(sep || '');
    }

    /** Vorname-Tokens für das Primärmuster (erster vs. alle). */
    function givenPartsForPattern(vorname, firstNameMode) {
        const parts = nameParts(vorname);
        if (!parts.length) return [];
        if (resolveFirstNameMode(firstNameMode) === 'all') return parts;
        return [parts[0]];
    }

    /**
     * Varianten für einen Namensblock (Vor- oder Nachname), z. B. „Devran Eren“ / „Al Akrad“.
     * @returns {string[]}
     */
    function blockVariants(raw) {
        const parts = nameParts(raw);
        if (!parts.length) return [''];
        if (parts.length === 1) return [parts[0]];
        const out = [];
        const seen = new Set();
        function add(v) {
            const t = sanitizeToken(v);
            if (!t || seen.has(t)) return;
            seen.add(t);
            out.push(t);
        }
        add(parts[0]);
        add(joinParts(parts, ''));
        add(joinParts(parts, '.'));
        add(parts[0] + joinParts(parts.slice(1), ''));
        add(parts[0].charAt(0) + joinParts(parts.slice(1), ''));
        add(parts[0].charAt(0) + '.' + joinParts(parts.slice(1), '.'));
        add(
            joinParts(
                parts.map(function (p) {
                    return p.charAt(0);
                }),
                ''
            )
        );
        return out;
    }

    function patternLocal(patternId, vorname, nachname, firstNameMode, kuerzel) {
        const logic = window.ms365PersonEmailPatternLogic;
        if (logic && typeof logic.localPartFromEmailPatternId === 'function') {
            return logic.localPartFromEmailPatternId(patternId, {
                vorname: vorname,
                nachname: nachname,
                kuerzel: kuerzel,
                firstNameMode: firstNameMode
            });
        }
        const id = String(patternId || 'vorname.nachname').toLowerCase();
        const vParts = givenPartsForPattern(vorname, firstNameMode);
        const nParts = nameParts(nachname);
        const v0 = vParts[0] || '';
        const n0 = nParts[0] || '';
        const vAll = joinParts(vParts, '');
        const nAll = joinParts(nParts, '');
        const vDot = joinParts(vParts, '.') || vAll;
        const nDot = joinParts(nParts, '.') || nAll;

        if (id === 'nachname.vorname') return nDot && vDot ? nDot + '.' + vDot : nAll + vAll;
        if (id === 'v.nachname') return v0 && nDot ? v0.charAt(0) + '.' + nDot : (v0.charAt(0) || '') + nAll;
        if (id === 'vorname.n') return vDot && n0 ? vDot + '.' + n0.charAt(0) : vAll + (n0.charAt(0) || '');
        if (id === 'nachname.v3') {
            const v3 = v0 ? v0.slice(0, 3) : '';
            return nDot && v3 ? nDot + '.' + v3 : nAll + v3;
        }
        if (id === 'vorname_nachname') return vAll && nAll ? vAll + '_' + nAll : vAll || nAll;
        if (id === 'nachname_vorname') return nAll && vAll ? nAll + '_' + vAll : nAll || vAll;
        // default vorname.nachname
        return vDot && nDot ? vDot + '.' + nDot : vAll || nAll;
    }

    /**
     * Alle sinnvollen Local-Parts für eine Person (Primärmuster zuerst, dann Doppelname-Varianten).
     */
    function localPartCandidates(vorname, nachname, patternId, firstNameMode, kuerzel) {
        function cleanLocal(s) {
            return stripDiacritics(normStr(s))
                .toLowerCase()
                .replace(/[^a-z0-9._-]+/g, '')
                .replace(/^[._-]+|[._-]+$/g, '');
        }
        const seen = new Set();
        const out = [];
        function add(v) {
            const t = cleanLocal(v);
            if (!t || seen.has(t)) return;
            seen.add(t);
            out.push(t);
        }

        const mode = resolveFirstNameMode(firstNameMode);
        add(patternLocal(patternId, vorname, nachname, mode, kuerzel));
        if (String(patternId || '').startsWith('build:')) {
            return out;
        }

        const vVars = blockVariants(vorname);
        const nVars = blockVariants(nachname);
        const id = String(patternId || 'vorname.nachname').toLowerCase();
        vVars.forEach(function (v) {
            nVars.forEach(function (n) {
                if (!v && !n) return;
                if (id === 'nachname.vorname') add(n && v ? n + '.' + v : n || v);
                else if (id === 'v.nachname') add(v && n ? v.charAt(0) + '.' + n : (v.charAt(0) || '') + n);
                else if (id === 'vorname.n') add(v && n ? v + '.' + n.charAt(0) : v + (n.charAt(0) || ''));
                else if (id === 'nachname.v3') add(n && v ? n + '.' + v.slice(0, 3) : n || v.slice(0, 3));
                else if (id === 'vorname_nachname') add(v && n ? v + '_' + n : v || n);
                else if (id === 'nachname_vorname') add(n && v ? n + '_' + v : n || v);
                else add(v && n ? v + '.' + n : v || n);
            });
        });

        const primary = cleanLocal(patternLocal(patternId, vorname, nachname, mode, kuerzel));
        if (primary) {
            const idx = out.indexOf(primary);
            if (idx > 0) {
                out.splice(idx, 1);
                out.unshift(primary);
            }
        }
        return out;
    }

    function buildEmail(local, domain) {
        const loc = normStr(local).toLowerCase();
        const dom = normStr(domain).replace(/^@+/, '').toLowerCase();
        if (!loc || !dom) return '';
        return loc + '@' + dom;
    }

    /**
     * @param {{ givenName?: string, surname?: string, foreName?: string, longName?: string, name?: string, email?: string }} person
     * @param {{ domain: string, pattern?: string, firstNameMode?: string, usedEmails?: Set<string>|string[], preferExisting?: boolean }} opts
     * @returns {{ email: string, generated: boolean, candidates: string[], pattern: string, firstNameMode: string, conflict: boolean }}
     */
    function suggestEmail(person, opts) {
        const o = opts && typeof opts === 'object' ? opts : {};
        const domain = normStr(o.domain).replace(/^@+/, '');
        const pattern = String(o.pattern || 'vorname.nachname');
        const firstNameMode = resolveFirstNameMode(o.firstNameMode);
        const preferExisting = o.preferExisting !== false;
        const used = o.usedEmails instanceof Set ? o.usedEmails : new Set(Array.isArray(o.usedEmails) ? o.usedEmails : []);

        const existing = normStr(person && person.email).toLowerCase();
        if (preferExisting && existing.indexOf('@') !== -1) {
            return {
                email: existing,
                generated: false,
                candidates: [existing],
                pattern: pattern,
                firstNameMode: firstNameMode,
                conflict: false
            };
        }

        let given = normStr(person && (person.givenName || person.foreName || person.vorname));
        let sur = normStr(person && (person.surname || person.longName || person.familienname || person.nachname));
        if ((!given || !sur) && person && person.name) {
            const bits = normStr(person.name).split(/\s+/).filter(Boolean);
            if (!given && bits.length) given = bits[0];
            if (!sur && bits.length > 1) sur = bits.slice(1).join(' ');
        }

        const locals = localPartCandidates(
            given,
            sur,
            pattern,
            firstNameMode,
            normStr(person && (person.code || person.kuerzel)).toUpperCase()
        );
        const candidates = locals
            .map(function (loc) {
                return buildEmail(loc, domain);
            })
            .filter(Boolean);

        let chosen = '';
        let conflict = false;
        for (let i = 0; i < candidates.length; i++) {
            const em = candidates[i];
            if (!used.has(em)) {
                chosen = em;
                break;
            }
        }
        if (!chosen && candidates.length) {
            chosen = candidates[0];
            conflict = true;
        }

        return {
            email: chosen,
            generated: !!chosen,
            candidates: candidates,
            pattern: pattern,
            firstNameMode: firstNameMode,
            conflict: conflict
        };
    }

    /**
     * Weist einer Liste Mails zu; bestehende Mails bleiben (Standard), neue werden vergeben und in usedEmails eingetragen.
     * @param {array} people
     * @param {{ domain: string, pattern?: string, firstNameMode?: string, preferExisting?: boolean }} opts
     */
    function assignEmails(people, opts) {
        const o = opts && typeof opts === 'object' ? opts : {};
        const preferExisting = o.preferExisting !== false;
        const used = new Set();
        if (preferExisting) {
            (people || []).forEach(function (p) {
                const em = normStr(p && p.email).toLowerCase();
                if (em.indexOf('@') !== -1) used.add(em);
            });
        }
        return (people || []).map(function (p) {
            const prev = normStr(p && p.email).toLowerCase();
            const sug = suggestEmail(p, {
                domain: o.domain,
                pattern: o.pattern,
                firstNameMode: o.firstNameMode,
                usedEmails: used,
                preferExisting: preferExisting
            });
            if (sug.email) used.add(sug.email);
            const next = sug.email || prev;
            return Object.assign({}, p, {
                email: next,
                emailMeta: {
                    generated: !!sug.generated && (!preferExisting || !prev),
                    rebuilt: !preferExisting && !!sug.generated,
                    candidates: sug.candidates,
                    pattern: sug.pattern,
                    firstNameMode: sug.firstNameMode,
                    conflict: sug.conflict
                }
            });
        });
    }

    /**
     * Erzeugt E-Mails für alle Personen neu aus dem Muster (bestehende Adressen werden überschrieben).
     * @param {array} people
     * @param {{ domain: string, pattern?: string, firstNameMode?: string }} opts
     * @returns {{ people: array, changed: number, unchanged: number, empty: number, total: number }}
     */
    function rebuildEmails(people, opts) {
        const list = people || [];
        const before = list.map(function (p) {
            return normStr(p && p.email).toLowerCase();
        });
        const assigned = assignEmails(list, Object.assign({}, opts || {}, { preferExisting: false }));
        let changed = 0;
        let unchanged = 0;
        let empty = 0;
        assigned.forEach(function (p, i) {
            const em = normStr(p && p.email).toLowerCase();
            if (!em) {
                empty += 1;
                return;
            }
            if (em !== before[i]) changed += 1;
            else unchanged += 1;
        });
        return {
            people: assigned,
            changed: changed,
            unchanged: unchanged,
            empty: empty,
            total: assigned.length
        };
    }

    window.ms365PersonEmailFromName = {
        PATTERNS: PATTERNS,
        patterns: PATTERNS,
        FIRST_NAME_MODES: FIRST_NAME_MODES,
        firstNameModes: FIRST_NAME_MODES,
        resolveFirstNameMode: resolveFirstNameMode,
        stripDiacritics: stripDiacritics,
        sanitizeToken: sanitizeToken,
        nameParts: nameParts,
        givenPartsForPattern: givenPartsForPattern,
        blockVariants: blockVariants,
        localPartCandidates: localPartCandidates,
        patternLocal: patternLocal,
        buildEmail: buildEmail,
        suggestEmail: suggestEmail,
        assignEmails: assignEmails,
        rebuildEmails: rebuildEmails
    };
})();

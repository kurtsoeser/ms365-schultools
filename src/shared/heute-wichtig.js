/**
 * „Heute wichtig“ + Kalender-Aggregation auf der zentralen Identität.
 *
 * Eine Quelle für Start-Arbeitsliste und Kalender: Einträge aus den
 * vorhandenen Tool-Daten werden hier normalisiert und ausschließlich
 * über Identität + Tool-Rechte gefiltert. Fail-closed: unbekannte
 * Identität bekommt keine Tool-Einträge (nur den eigenen Kalender).
 * UI-Filter ersetzen keine SharePoint-/Graph-Rechte im Tenant.
 */

export const HEUTE_WICHTIG_MAX = 8;

const TOOL_ID_TO_IDENTITY_TOOL = {
    'freistellung-planer': 'freistellungen',
    'lehrer-freistellung-planer': 'freistellungen',
    krankmeldung: 'krankmeldungen',
    einsammler: 'einsammler',
    elternbrief: 'elternbrief',
    'schulaktivitaeten-planer': 'schulaktivitaeten',
    'schularbeiten-planer': 'schularbeiten',
    aufgaben: 'aufgaben',
    'technik-meldungen': 'technik',
    'termine-hub': 'termine',
    'srdp-anmeldung': 'matura',
    srdp: 'matura',
    elternsprechtag: 'elternsprechtag',
    'elternsprechtag-bookings': 'elternsprechtag',
    projektwochen: 'projekttage',
    projekttage: 'projekttage'
};

const TOOL_HREF = {
    freistellungen: 'tools/freistellung-planer.html',
    krankmeldungen: 'tools/krankmeldung.html',
    einsammler: 'tools/einsammler.html',
    elternbrief: 'tools/elternbrief.html',
    schulaktivitaeten: 'tools/schulaktivitaeten-planer.html',
    schularbeiten: 'tools/schularbeiten-planer.html',
    aufgaben: 'tools/aufgaben.html',
    technik: 'tools/technik-meldungen.html',
    termine: 'tools/termine-hub.html',
    matura: 'tools/srdp-anmeldung.html',
    elternsprechtag: 'tools/elternsprechtag.html',
    projekttage: 'tools/projektwochen.html',
    it: 'tools/rechte-uebersicht.html'
};

const TOOL_LABEL = {
    freistellungen: 'Freistellung',
    krankmeldungen: 'Krankmeldung',
    einsammler: 'Einsammler',
    elternbrief: 'Elternbrief',
    schulaktivitaeten: 'Schulaktivität',
    schularbeiten: 'Schularbeit',
    aufgaben: 'Aufgabe',
    technik: 'Technik',
    termine: 'Termin',
    matura: 'Matura',
    elternsprechtag: 'Elternsprechtag',
    projekttage: 'Projekttage',
    it: 'IT-Ordnung'
};

function norm(v) {
    return String(v || '').trim().toLowerCase();
}
function text(v) {
    return String(v || '').trim();
}
function isoDay(v) {
    const m = /^(\d{4}-\d{2}-\d{2})/.exec(String(v || ''));
    return m ? m[1] : '';
}
export function heuteIso(now) {
    const d = now instanceof Date ? now : now ? new Date(now) : new Date();
    if (Number.isNaN(d.getTime())) return '';
    const p = (n) => String(n).padStart(2, '0');
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
}
function addDays(iso, days) {
    const d = new Date(iso + 'T12:00:00');
    if (Number.isNaN(d.getTime())) return iso;
    d.setDate(d.getDate() + days);
    return heuteIso(d);
}
function classList(v) {
    if (Array.isArray(v)) return v.map(text).filter(Boolean);
    return String(v || '')
        .split(/[;,]/)
        .map(text)
        .filter(Boolean);
}
function rolesOf(identity) {
    return Array.isArray(identity && identity.roles) ? identity.roles.map(norm) : [];
}
function emailOf(identity) {
    return norm(identity && identity.user && identity.user.email);
}
function permsOf(identity, tool) {
    const p = identity && identity.toolPermissions && identity.toolPermissions[tool];
    return p && typeof p === 'object' ? p : null;
}

export function identityToolForToolId(toolId) {
    return TOOL_ID_TO_IDENTITY_TOOL[text(toolId)] || '';
}

/** Legacy-View für bestehende Briefing-Builder, aus der Identität abgeleitet. */
export function identityLegacyView(identity) {
    const roles = rolesOf(identity);
    const staff = roles.some((r) => ['it', 'direktion', 'verwaltung', 'kv', 'lehrer'].includes(r));
    return roles.includes('schueler') && !staff ? 'schueler' : 'lehrer';
}

/**
 * Darf diese Identität den Eintrag sehen? Einzige Filterstelle für
 * Startliste und Kalender-Aggregation.
 */
export function canSeeWorkEntry(identity, entry) {
    if (!identity || !entry) return false;
    const roles = rolesOf(identity);
    const tool = text(entry.tool);
    const email = emailOf(identity);
    const own =
        !!email &&
        [entry.ownerEmail, entry.subjectEmail, entry.assigneeEmail].map(norm).includes(email);

    if (tool === 'termine') {
        const source = text(entry.sourceId);
        if (source === 'me') return !!(identity.loggedIn || email);
        if (!roles.length) return false;
        if (source === 'schul') return true;
        if (source === 'lehrer') {
            return roles.some((r) => ['it', 'direktion', 'verwaltung', 'kv', 'lehrer'].includes(r));
        }
        if (source === 'schueler') {
            return roles.some((r) => ['it', 'direktion', 'verwaltung', 'schueler'].includes(r));
        }
        if (source.startsWith('group:')) return true; // Mitgliedschaft steuert Graph
        return false;
    }
    if (!roles.length) return false;
    if (tool === 'technik') return roles.includes('it') || own;
    if (tool === 'aufgaben') return !!email && norm(entry.assigneeEmail) === email;
    if (tool === 'it') return roles.includes('it');

    const perms = permsOf(identity, tool);
    if (!perms) return false;
    if (tool === 'elternsprechtag') {
        // Buchungen: nur eigene (Lehrkraft/Schüler:in) oder anonyme
        // Organisations-/Auslastungs-Zusammenfassung für Direktion/Verwaltung.
        if (!perms.sehen) return false;
        if (entry.countOnly) return roles.includes('direktion') || roles.includes('verwaltung');
        return own;
    }
    if (tool === 'projekttage') {
        // Eigene Buchung/Angebote, KV-Zusammenfassung eigene Klasse oder
        // anonyme Organisation. Direktion/Verwaltung sehen nie Einzelbuchungen.
        if (!perms.sehen) return false;
        if (entry.countOnly) return roles.includes('direktion') || roles.includes('verwaltung');
        if (own) return true;
        if (!roles.includes('kv')) return false;
        const codes = classList(entry.classCodes).map((c) => c.toUpperCase());
        const wanted = new Set(classList(identity.kvClasses).map((c) => c.toUpperCase()));
        return codes.some((c) => wanted.has(c));
    }
    // IT-Admin ist Einrichtung, keine pädagogische Detailansicht.
    if (!perms.sehen) {
        return !!(perms.admin && (entry.action === 'admin' || entry.category === 'ordnung'));
    }
    const scope = text(perms.scope) || 'keine';
    if (scope === 'alle' || scope === 'ergebnis') return true;
    if (scope === 'anzahl') return !!entry.countOnly;
    if (scope === 'einrichtung') {
        return entry.action === 'admin' || entry.category === 'ordnung';
    }
    if (own) return true;
    const codes = classList(entry.classCodes).map((c) => c.toUpperCase());
    if (!codes.length) return false;
    if (scope === 'eigene') return false;
    if (scope === 'eigene-klasse' || scope === 'eigene-klasse-ohne-lesestatus') {
        const mine = [];
        if (roles.includes('kv')) mine.push(...classList(identity.kvClasses));
        if (roles.includes('schueler') && identity.studentClass) mine.push(identity.studentClass);
        const wanted = new Set(mine.map((c) => c.toUpperCase()));
        return codes.some((c) => wanted.has(c));
    }
    if (scope === 'eigene-stimme') return roles.includes('schueler');
    return false;
}

/** Aktion auf das herunterstufen, was die Identität wirklich darf. */
export function allowedEntryAction(identity, entry) {
    const roles = rolesOf(identity);
    const wanted = text(entry && entry.action) || 'ansehen';
    if (text(entry && entry.tool) === 'technik') {
        return roles.includes('it') ? 'bearbeiten' : 'ansehen';
    }
    const perms = permsOf(identity, text(entry && entry.tool));
    if (!perms) return 'ansehen';
    // Eigenes Projekttag-Angebot darf die Lehrkraft bearbeiten, auch wenn
    // der Default nur Erstellen (kein allgemeines Bearbeiten) gewährt.
    if (text(entry && entry.tool) === 'projekttage' && wanted === 'bearbeiten' && perms.erstellen &&
        emailOf(identity) && norm(entry.ownerEmail) === emailOf(identity)) return 'bearbeiten';
    if (wanted === 'entscheiden' && perms.entscheiden) return 'entscheiden';
    if ((wanted === 'entscheiden' || wanted === 'bearbeiten') && perms.bearbeiten) {
        return 'bearbeiten';
    }
    if (wanted === 'admin' && perms.admin) return 'admin';
    return 'ansehen';
}

const ACTION_LABEL = {
    entscheiden: 'Entscheiden',
    bearbeiten: 'Bearbeiten',
    admin: 'Einrichten',
    ansehen: 'Ansehen'
};

function normalizeEntry(raw) {
    const e = raw && typeof raw === 'object' ? raw : {};
    const tool = text(e.tool);
    return {
        id: text(e.id) || tool + ':' + text(e.title) + ':' + isoDay(e.date),
        tool,
        toolId: text(e.toolId),
        title: text(e.title) || TOOL_LABEL[tool] || 'Eintrag',
        meta: text(e.meta),
        date: isoDay(e.date),
        endDate: isoDay(e.endDate) || isoDay(e.date),
        category: text(e.category) || 'fristen',
        action: text(e.action) || 'ansehen',
        classCodes: classList(e.classCodes),
        ownerEmail: norm(e.ownerEmail),
        subjectEmail: norm(e.subjectEmail),
        assigneeEmail: norm(e.assigneeEmail),
        sourceId: text(e.sourceId),
        status: norm(e.status),
        href: text(e.href) || TOOL_HREF[tool] || '#',
        countOnly: !!e.countOnly,
        priority: Number.isFinite(Number(e.priority)) ? Number(e.priority) : null
    };
}

function entryPriority(entry, today) {
    if (entry.priority !== null) return entry.priority;
    if (entry.action === 'entscheiden') return 0;
    if (entry.date && entry.date < today) return 1;
    if (entry.category === 'eingang' || entry.action === 'bearbeiten') return 2;
    if (entry.date === today) return 3;
    if (entry.date && entry.date <= addDays(today, 3)) return 4;
    return 5;
}

function presentEntry(identity, entry, today) {
    const action = allowedEntryAction(identity, entry);
    const perms = permsOf(identity, entry.tool);
    const stripMeta =
        perms && perms.scope === 'eigene-klasse-ohne-lesestatus' && /ungelesen|lesestatus/i.test(entry.meta);
    return {
        ...entry,
        action,
        actionLabel: ACTION_LABEL[action],
        toolLabel: TOOL_LABEL[entry.tool] || entry.tool,
        meta: stripMeta ? '' : entry.meta,
        rank: entryPriority({ ...entry, action }, today)
    };
}

function dedupe(entries) {
    const seen = new Map();
    for (const e of entries) {
        const key = e.tool + '|' + e.id;
        if (!seen.has(key)) seen.set(key, e);
    }
    return [...seen.values()];
}

/**
 * Arbeitsliste „Heute wichtig“: Entscheidungen, Eingang, überfällige
 * und nahe Fristen, heutige Termine – nur Sichtbares der Identität.
 * @param {object} identity
 * @param {object[]} entries normalisierte oder rohe Einträge
 * @param {{today?: string, now?: Date, max?: number}} [opts]
 */
export function buildHeuteWichtig(identity, entries, opts) {
    const o = opts || {};
    const today = isoDay(o.today) || heuteIso(o.now);
    const max = Number(o.max) > 0 ? Number(o.max) : HEUTE_WICHTIG_MAX;
    const horizon = addDays(today, 7);
    const visible = dedupe((Array.isArray(entries) ? entries : []).map(normalizeEntry)).filter(
        (e) => canSeeWorkEntry(identity, e)
    );
    const relevant = visible.filter((e) => {
        if (e.action === 'entscheiden' || e.category === 'eingang' || e.countOnly) return true;
        if ((e.endDate || e.date) && (e.endDate || e.date) < today && e.category !== 'eingang') return false;
        if (!e.date) return e.action === 'bearbeiten' || e.category === 'aufgabe';
        if (e.tool === 'termine') return e.date <= today && (e.endDate || e.date) >= today;
        return e.date <= horizon;
    });
    return relevant
        .map((e) => presentEntry(identity, e, today))
        .sort((a, b) => a.rank - b.rank || String(a.date || '9999').localeCompare(String(b.date || '9999')) || a.title.localeCompare(b.title))
        .slice(0, max);
}

/** Kalender-Kategorie für die Filter Alle/Termine/Fristen/Anmeldungen. */
export function calendarCategoryOf(entry) {
    const e = normalizeEntry(entry);
    if (e.tool === 'termine' || e.category === 'termine') return 'termine';
    if (e.category === 'fristen') return 'fristen';
    if (
        e.category === 'anmeldungen' ||
        ['schulaktivitaeten', 'projekttage', 'matura', 'elternsprechtag'].includes(e.tool)
    ) {
        return 'anmeldungen';
    }
    return 'fristen';
}

/**
 * Aggregierte Kalender-Einträge (Termine + Tool-Fristen), identitätsgefiltert.
 * @param {object} identity
 * @param {object[]} entries
 * @param {{filter?: string, from?: string, to?: string}} [opts]
 */
export function buildCalendarAggregation(identity, entries, opts) {
    const o = opts || {};
    const filter = text(o.filter) || 'alle';
    const from = isoDay(o.from);
    const to = isoDay(o.to);
    return dedupe((Array.isArray(entries) ? entries : []).map(normalizeEntry))
        .filter((e) => e.date && canSeeWorkEntry(identity, e))
        .map((e) => ({ ...presentEntry(identity, e, heuteIso()), calendarCategory: calendarCategoryOf(e) }))
        .filter((e) => filter === 'alle' || e.calendarCategory === filter)
        .filter((e) => (!from || (e.endDate || e.date) >= from) && (!to || e.date <= to))
        .sort((a, b) => a.date.localeCompare(b.date) || a.title.localeCompare(b.title));
}

/** Punkte je Tag für die Monatsansicht. */
export function calendarDayCounts(entries) {
    const counts = {};
    for (const e of Array.isArray(entries) ? entries : []) {
        const day = isoDay(e && e.date);
        if (day) counts[day] = (counts[day] || 0) + 1;
    }
    return counts;
}

/* ---------------- Adapter aus vorhandenen Tool-Daten ---------------- */

function statusOf(item) {
    return norm(item && item.status);
}

/**
 * Rohe Tool-Listen -> Einträge. Nur vorhandene Datenformen, keine
 * erfundenen Live-Daten. Gefiltert wird erst in buildHeuteWichtig /
 * buildCalendarAggregation über die Identität.
 * @param {Record<string, object[]|object>} sources
 * @param {object} [identity] nur für Zähl-Einträge (Direktion/Krankmeldung)
 */
export function workEntriesFromItems(sources, identity) {
    const s = sources && typeof sources === 'object' ? sources : {};
    const out = [];
    const list = (key) =>
        (Array.isArray(s[key]) ? s[key] : []).filter(
            (it) => it && norm(it.quelle) !== 'demo' && !text(it.seedTag)
        );

    for (const t of list('termine')) {
        out.push({
            id: text(t.id),
            tool: 'termine',
            toolId: 'termine-hub',
            title: text(t.title) || 'Termin',
            meta: text(t.ort),
            date: t.start,
            endDate: t.end || t.start,
            category: 'termine',
            sourceId: text(t.sourceId) || 'me',
            href: TOOL_HREF.termine
        });
    }
    for (const it of list('freistellungen')) {
        const st = statusOf(it);
        if (st !== 'ausstehend' && st !== 'genehmigt') continue;
        out.push({
            id: text(it.itemId || it.id),
            tool: 'freistellungen',
            toolId: 'freistellung-planer',
            title: 'Freistellung: ' + (text(it.schuelerName) || text(it.titel) || 'Antrag'),
            meta: [text(it.klasse), st === 'ausstehend' ? 'wartet auf Entscheidung' : 'genehmigt']
                .filter(Boolean)
                .join(' · '),
            date: it.beginn,
            endDate: it.ende || it.beginn,
            category: st === 'ausstehend' ? 'entscheidung' : 'fristen',
            action: st === 'ausstehend' ? 'entscheiden' : 'ansehen',
            classCodes: classList(it.klasse),
            ownerEmail: it.authorEmail || it.beantragtVon,
            status: st
        });
    }
    const krank = list('krankmeldungen').filter((m) => statusOf(m) === 'neu');
    const roles = rolesOf(identity);
    const krankPerms = permsOf(identity, 'krankmeldungen');
    if (krank.length && krankPerms && krankPerms.scope === 'anzahl' && !roles.includes('verwaltung')) {
        out.push({
            id: 'krankmeldungen-anzahl',
            tool: 'krankmeldungen',
            toolId: 'krankmeldung',
            title: krank.length === 1 ? '1 neue Krankmeldung' : krank.length + ' neue Krankmeldungen',
            meta: 'Nur Anzahl – Details sieht die Verwaltung',
            date: heuteIso(),
            category: 'eingang',
            countOnly: true
        });
    } else {
        for (const m of krank) {
            out.push({
                id: text(m.id),
                tool: 'krankmeldungen',
                toolId: 'krankmeldung',
                title: 'Krankmeldung: ' + (text(m.schuelerName) || 'Schüler:in'),
                meta: [text(m.klasseCode), 'neu'].filter(Boolean).join(' · '),
                date: m.von,
                endDate: m.bis || m.von,
                category: 'eingang',
                action: 'bearbeiten',
                classCodes: classList(m.klasseCode),
                ownerEmail: m.gemeldetVonEmail,
                status: 'neu'
            });
        }
    }
    for (const a of list('aufgaben')) {
        const st = statusOf(a);
        if (st !== 'offen' && st !== 'in_arbeit') continue;
        out.push({
            id: text(a.id),
            tool: 'aufgaben',
            toolId: 'aufgaben',
            title: text(a.title) || 'Aufgabe',
            meta: norm(a.prioritaet) === 'dringend' ? 'dringend' : '',
            date: a.frist,
            category: 'aufgabe',
            action: 'bearbeiten',
            assigneeEmail: a.zuweisungEmail,
            ownerEmail: a.erstelltVonEmail,
            status: st,
            priority: norm(a.prioritaet) === 'dringend' ? 1 : null
        });
    }
    for (const it of list('schulaktivitaeten')) {
        const st = statusOf(it);
        if (!['beantragt', 'kv_stellungnahme', 'nachforderung', 'genehmigt'].includes(st)) continue;
        const decision = st === 'beantragt' || st === 'kv_stellungnahme';
        out.push({
            id: text(it.aktivitaetId || it.itemId || it.id),
            tool: 'schulaktivitaeten',
            toolId: 'schulaktivitaeten-planer',
            title: text(it.titel) || 'Schulaktivität',
            meta: decision ? 'wartet auf Entscheidung' : st === 'nachforderung' ? 'Ergänzung nötig' : 'genehmigt',
            date: it.startdatum,
            category: decision ? 'entscheidung' : 'anmeldungen',
            action: decision ? 'entscheiden' : 'ansehen',
            classCodes: classList(it.klasseCodes || it.klasseCode),
            ownerEmail: it.beantragtVon || it.lehrerEmail,
            status: st
        });
    }
    for (const sa of list('schularbeiten')) {
        const st = statusOf(sa);
        if (st && st !== 'beantragt' && st !== 'fixiert') continue;
        out.push({
            id: text(sa.id || sa.itemId),
            tool: 'schularbeiten',
            toolId: 'schularbeiten-planer',
            title: text(sa.titel || sa.title) || 'Schularbeit',
            meta: [text(sa.klasseCode), st].filter(Boolean).join(' · '),
            date: sa.datum,
            category: 'fristen',
            classCodes: classList(sa.klasseCode || sa.klasse),
            ownerEmail: sa.lehrerEmail || sa.beantragtVon,
            status: st
        });
    }
    for (const b of list('elternbriefe')) {
        const st = statusOf(b);
        if (!['entwurf', 'bereit', 'gesendet'].includes(st)) continue;
        out.push({
            id: text(b.id),
            tool: 'elternbrief',
            toolId: 'elternbrief',
            title: text(b.betreff) || 'Elternbrief',
            meta: st,
            date: b.faelligAm || b.frist,
            category: 'fristen',
            action: st === 'gesendet' ? 'ansehen' : 'bearbeiten',
            classCodes: classList(b.klasseCodes || b.klasseCode),
            ownerEmail: b.erstellerEmail,
            status: st
        });
    }
    for (const e of list('einsammler')) {
        const st = statusOf(e);
        if (st !== 'aktiv' && st !== 'entwurf') continue;
        out.push({
            id: text(e.id),
            tool: 'einsammler',
            toolId: 'einsammler',
            title: text(e.titel) || 'Einsammler',
            meta: st === 'aktiv' ? 'Rückläufe offen' : 'Entwurf',
            date: e.faelligAm,
            category: 'fristen',
            action: 'bearbeiten',
            classCodes: classList(e.klasseCodes),
            ownerEmail: e.erstellerEmail,
            status: st
        });
    }
    for (const m of list('technik')) {
        const st = statusOf(m);
        if (st !== 'offen' && st !== 'in_arbeit') continue;
        out.push({
            id: text(m.id),
            tool: 'technik',
            toolId: 'technik-meldungen',
            title: 'Technik: ' + (text(m.title) || 'Meldung'),
            meta: [norm(m.prioritaet) === 'dringend' ? 'dringend' : '', text(m.raumName || m.raumCode)]
                .filter(Boolean)
                .join(' · '),
            date: m.gemeldetAm,
            category: 'eingang',
            action: 'bearbeiten',
            ownerEmail: m.melderEmail,
            assigneeEmail: m.bearbeitetVonEmail,
            status: st,
            priority: norm(m.prioritaet) === 'dringend' ? 1 : null
        });
    }
    /* Matura (sRDP): Quelle ist die Wizard-Konfiguration (Anmeldefrist/
       Haupttermin/Klassen) plus, wenn ein Loader sie liefert, Anmeldungen
       und Schülerliste. Ohne Anmeldungs-Quelle wird kein Stand erfunden.
       Aggregation enthält nie Namen: nur eigener Status oder Anzahlen. */
    const maturaRaw = s.matura && typeof s.matura === 'object' && !Array.isArray(s.matura) ? s.matura : {};
    const maturaItems = list('maturaAnmeldungen').length ? list('maturaAnmeldungen') : (Array.isArray(maturaRaw.items) ? maturaRaw.items.filter((it) => it && norm(it.quelle) !== 'demo' && !text(it.seedTag)) : []);
    const maturaStudents = Array.isArray(maturaRaw.students) ? maturaRaw.students : [];
    const maturaFrist = isoDay(maturaRaw.anmeldeFrist || maturaRaw.frist);
    const maturaHaupt = isoDay(maturaRaw.haupttermin);
    if (maturaFrist || maturaHaupt || maturaItems.length) {
        const email = emailOf(identity);
        const ownItem = email ? maturaItems.find((it) => [it.schuelerEmail, it.beantragtVon, it.createdBy].map(norm).includes(email)) : null;
        const registered = new Set(maturaItems.map((it) => norm(it.schuelerEmail || it.beantragtVon || it.createdBy)).filter(Boolean));
        const missingFor = (classes) => {
            if (!maturaStudents.length) return null;
            const wanted = new Set(classes.map((c) => c.toUpperCase()));
            return maturaStudents.filter((st) => {
                const cls = text(st.klasse || st.klasseCode || st.classCode).toUpperCase();
                const em = norm(st.email || st.mail || st.upn);
                return (!wanted.size || wanted.has(cls)) && em && !registered.has(em);
            }).length;
        };
        const nacharbeit = maturaItems.filter((it) => it.bestaetigung && !it.nacharbeitErledigt).length;
        let meta = 'Anmeldefrist';
        let classCodes = [];
        let action = 'ansehen';
        if (roles.includes('schueler')) {
            classCodes = identity && identity.studentClass ? [identity.studentClass] : [];
            meta = maturaItems.length || ownItem ? (ownItem ? 'eigene Anmeldung vorhanden' : 'eigene Anmeldung fehlt noch') : 'eigene Anmeldung prüfen';
            action = ownItem ? 'ansehen' : 'bearbeiten';
        } else if (roles.includes('kv')) {
            classCodes = classList(identity && identity.kvClasses);
            const mine = maturaItems.filter((it) => classCodes.map((c) => c.toUpperCase()).includes(text(it.klasse || it.klasseCode).toUpperCase()));
            const missing = missingFor(classCodes);
            meta = missing === null ? mine.length + ' Anmeldungen in eigener Klasse' : missing + ' fehlende Anmeldungen in eigener Klasse';
            action = missing ? 'bearbeiten' : 'ansehen';
        } else if (roles.includes('direktion')) {
            const missing = missingFor([]);
            meta = maturaItems.length + ' Anmeldungen gesamt' + (missing === null ? '' : ' · ' + missing + ' fehlend');
        } else if (roles.includes('verwaltung')) {
            meta = maturaItems.length + ' Anmeldungen im Eingang' + (nacharbeit ? ' · ' + nacharbeit + ' Nacharbeit offen' : '');
            action = nacharbeit ? 'bearbeiten' : 'ansehen';
        }
        if (maturaFrist) out.push({ id: 'matura-frist', tool: 'matura', toolId: 'srdp-anmeldung', title: 'Matura-Anmeldefrist', meta, date: maturaFrist, category: 'fristen', action, classCodes, ownerEmail: roles.includes('schueler') ? email : '' });
        if (maturaHaupt) out.push({ id: 'matura-haupttermin', tool: 'matura', toolId: 'srdp-anmeldung', title: 'Matura-Haupttermin', meta, date: maturaHaupt, category: 'anmeldungen', action: 'ansehen', classCodes, ownerEmail: roles.includes('schueler') ? email : '' });
    }

    /* Elternsprechtag: Quelle ist das Bookings-Setup (Sprechtag) plus,
       wenn geliefert, Buchungs-Slots (eigene aus Kalender/Spiegel).
       Fremde Namen/Buchungen kommen nie in die Aggregation. */
    const espRaw = s.elternsprechtag && typeof s.elternsprechtag === 'object' && !Array.isArray(s.elternsprechtag) ? s.elternsprechtag : {};
    const espSlotsRaw = list('elternsprechtagBuchungen').length ? list('elternsprechtagBuchungen') : (Array.isArray(espRaw.slots) ? espRaw.slots : Array.isArray(espRaw.bookings) ? espRaw.bookings : []);
    const espSlots = espSlotsRaw.filter((sl) => sl && norm(sl.quelle) !== 'demo' && !text(sl.seedTag) && sl.booking !== false);
    const espDate = isoDay(espRaw.eventDate || espRaw.datum) || isoDay(espSlots[0] && (espSlots[0].datum || espSlots[0].sortKey || espSlots[0].start));
    if (espDate) {
        const email = emailOf(identity);
        const teacherOf = (sl) => norm(sl.lehrkraftEmail || sl.lehrkraft || sl.teacherEmail || sl.assigneeEmail);
        const studentOf = (sl) => norm(sl.schuelerEmail || sl.studentEmail || sl.subjectEmail);
        const ownSlots = espSlots.filter((sl) => email && (teacherOf(sl) === email || studentOf(sl) === email));
        const total = Number(espRaw.totalSlots || espRaw.gesamtSlots) || 0;
        if (roles.includes('direktion') || roles.includes('verwaltung')) {
            out.push({
                id: 'elternsprechtag-organisation', tool: 'elternsprechtag', toolId: 'elternsprechtag',
                title: 'Elternsprechtag', date: espDate, category: 'anmeldungen', action: 'ansehen', countOnly: true,
                meta: espSlots.length ? (total ? espSlots.length + ' von ' + total + ' Terminen gebucht' : espSlots.length + ' Buchungen gesamt') : 'Organisation und Auslastung im Tool'
            });
        }
        for (const sl of ownSlots) {
            const time = text(sl.startLabel || sl.startzeit || sl.startTime);
            out.push({
                id: text(sl.id || sl.terminId) || 'esp-' + time, tool: 'elternsprechtag', toolId: 'elternsprechtag',
                title: 'Elternsprechtag' + (time ? ': Buchung ' + time : ': eigene Buchung'),
                meta: text(sl.className || sl.klasse || sl.klasseCode), date: isoDay(sl.datum || sl.sortKey || sl.start) || espDate,
                category: 'anmeldungen', action: 'ansehen',
                assigneeEmail: teacherOf(sl), subjectEmail: studentOf(sl),
                classCodes: classList(sl.className || sl.klasse || sl.klasseCode)
            });
        }
        if (!ownSlots.length && (roles.includes('lehrer') || roles.includes('kv') || roles.includes('schueler'))) {
            out.push({
                id: 'elternsprechtag-tag', tool: 'elternsprechtag', toolId: 'elternsprechtag',
                title: 'Elternsprechtag', date: espDate, category: 'anmeldungen', action: 'ansehen',
                meta: roles.includes('schueler') ? 'eigene Buchung im Tool prüfen' : 'eigene Buchungen und Zeiten im Tool',
                ownerEmail: email, classCodes: identity && identity.studentClass ? [identity.studentClass] : []
            });
        }
    }

    /* Projekttage (Projektwochen): Quelle sind PW-Aktionen/PW-Angebote
       (Start/Ende, Buchungsstart, Zielklassen, Kapazität, Lehrkraft) plus,
       wenn ein Loader sie liefert, Bookings-Teilnehmer und Schülerliste.
       Es gibt im Schema keine Anmeldefrist – erfunden wird keine; Frist ist
       der Buchungsstart, Anmeldung der Projekttage-Zeitraum. Aggregation
       enthält nie fremde Namen: eigene Buchung/Angebote oder Anzahlen. */
    const pwRaw = s.projekttage && typeof s.projekttage === 'object' && !Array.isArray(s.projekttage) ? s.projekttage : {};
    const cleanRows = (rows) => (Array.isArray(rows) ? rows : []).filter((it) => it && norm(it.quelle) !== 'demo' && !text(it.seedTag));
    const pwAktionen = cleanRows(list('projektwochenAktionen').length ? list('projektwochenAktionen') : pwRaw.aktionen)
        .filter((a) => !/demo/i.test(text(a.title) + ' ' + text(a.aktionId)));
    const pwAngebote = cleanRows(list('projektwochenAngebote').length ? list('projektwochenAngebote') : pwRaw.angebote);
    const pwAttendeesRaw = list('projektwochenTeilnehmer').length ? list('projektwochenTeilnehmer')
        : Array.isArray(pwRaw.attendees) ? cleanRows(pwRaw.attendees)
        : Array.isArray(pwRaw.teilnehmer) ? cleanRows(pwRaw.teilnehmer) : null;
    const pwStudents = Array.isArray(pwRaw.students) ? pwRaw.students : [];
    const email = emailOf(identity);
    const attendeeEmail = (r) => norm(r.email || r.schuelerEmail || r.customerEmailAddress);
    const attendeeClass = (r) => text(r.klasse || r.klasseCode || r.classCode || r.className);
    for (const aktion of pwAktionen) {
        const status = statusOf(aktion) || 'entwurf';
        if (status !== 'offen' && status !== 'entwurf') continue;
        const aktionId = text(aktion.aktionId || aktion.id);
        const offers = pwAngebote.filter((a) => !aktionId || !text(a.aktionId) || text(a.aktionId) === aktionId)
            .filter((a) => ['entwurf', 'beantragt', 'freigegeben'].includes(statusOf(a) || 'beantragt'));
        const released = offers.filter((a) => statusOf(a) === 'freigegeben');
        const offerIds = new Set(offers.map((a) => text(a.angebotId || a.itemId || a.id)).filter(Boolean));
        const attendees = pwAttendeesRaw === null ? null : pwAttendeesRaw.filter((r) => !offerIds.size || !text(r.angebotId) || offerIds.has(text(r.angebotId)));
        const ownBookings = attendees && email ? attendees.filter((r) => attendeeEmail(r) === email) : [];
        const ownOffers = email ? offers.filter((a) => [a.lehrerEmail, a.beantragtVon].map(norm).includes(email)) : [];
        const targetClasses = [...new Set(offers.flatMap((a) => classList(a.zielklassen)).filter((c) => norm(c) !== 'alle'))];
        const allTargeted = !offers.length || offers.some((a) => norm(a.zielklassen) === 'alle' || !text(a.zielklassen));
        const relevantFor = (classes) => allTargeted || classes.some((c) => targetClasses.map((x) => x.toUpperCase()).includes(c.toUpperCase()));
        const capacity = released.reduce((sum, a) => sum + (Number(a.kapazitaet) || 0), 0);
        const booked = attendees ? attendees.length : null;
        let meta = '';
        let classCodes = [];
        let countOnly = false;
        let action = 'ansehen';
        if (roles.includes('direktion') || roles.includes('verwaltung')) {
            countOnly = true;
            meta = released.length + ' freigegebene Angebote' +
                (capacity ? ' · ' + capacity + ' Plätze' : '') +
                (booked === null ? ' · Buchungsstand im Tool' : ' · ' + booked + ' Buchungen' + (capacity ? ' (' + Math.round((booked / capacity) * 100) + ' % belegt)' : ''));
            if (status === 'entwurf') meta = 'Entwurf · ' + meta;
            action = roles.includes('verwaltung') ? 'bearbeiten' : 'ansehen';
        } else if (roles.includes('kv')) {
            classCodes = classList(identity && identity.kvClasses);
            if (!relevantFor(classCodes) && !ownOffers.length) continue;
            if (attendees && pwStudents.length) {
                const bookedEmails = new Set(attendees.map(attendeeEmail).filter(Boolean));
                const missing = pwStudents.filter((st) => classCodes.map((c) => c.toUpperCase()).includes(text(st.klasse || st.klasseCode || st.classCode).toUpperCase()) && norm(st.email || st.mail || st.upn) && !bookedEmails.has(norm(st.email || st.mail || st.upn))).length;
                meta = missing + ' Schüler:innen eigener Klasse ohne Buchung';
                action = missing ? 'bearbeiten' : 'ansehen';
            } else {
                meta = 'Anmeldungen eigener Klasse im Tool prüfen';
            }
            if (ownOffers.length) meta += ' · ' + ownOffers.length + ' eigene Angebote';
        } else if (roles.includes('lehrer')) {
            if (!ownOffers.length) continue;
            meta = ownOffers.length + (ownOffers.length === 1 ? ' eigenes Angebot' : ' eigene Angebote');
            action = ownOffers.some((a) => statusOf(a) !== 'freigegeben') ? 'bearbeiten' : 'ansehen';
        } else if (roles.includes('schueler')) {
            classCodes = identity && identity.studentClass ? [identity.studentClass] : [];
            if (status !== 'offen' || (!relevantFor(classCodes) && !ownBookings.length)) continue;
            meta = attendees === null ? 'eigene Anmeldung im Tool prüfen'
                : ownBookings.length ? ownBookings.length + (ownBookings.length === 1 ? ' eigene Buchung vorhanden' : ' eigene Buchungen vorhanden')
                : 'eigene Anmeldung fehlt noch';
        } else {
            continue;
        }
        const title = text(aktion.title) || 'Projekttage';
        const bookingStarts = [aktion.buchungAbDefault, ...offers.map((a) => a.buchungAb)].map(isoDay).filter(Boolean).sort();
        const ownerEmail = roles.includes('schueler') || roles.includes('lehrer') ? email : '';
        if (bookingStarts.length) {
            out.push({ id: 'projekttage-buchungsstart-' + (aktionId || title), tool: 'projekttage', toolId: 'projektwochen', title: 'Projekttage: Buchungsstart', meta: [title, meta].filter(Boolean).join(' · '), date: bookingStarts[0], category: 'fristen', action, classCodes, ownerEmail, countOnly, status });
        }
        if (isoDay(aktion.startdatum)) {
            out.push({ id: 'projekttage-start-' + (aktionId || title), tool: 'projekttage', toolId: 'projektwochen', title: 'Projekttage: ' + title, meta, date: aktion.startdatum, endDate: aktion.enddatum || aktion.startdatum, category: 'anmeldungen', action: 'ansehen', classCodes, ownerEmail, countOnly, status });
        }
        for (const booking of ownBookings) {
            const offer = offers.find((a) => text(a.angebotId || a.itemId || a.id) === text(booking.angebotId));
            out.push({ id: 'projekttage-buchung-' + text(booking.appointmentId || booking.id || booking.angebotId), tool: 'projekttage', toolId: 'projektwochen', title: 'Projekttag: ' + (text(booking.angebotTitle) || text(offer && offer.title) || 'eigene Buchung'), meta: 'eigener Platz' + (attendeeClass(booking) ? ' · ' + attendeeClass(booking) : ''), date: booking.datum || (offer && offer.datum) || aktion.startdatum, category: 'anmeldungen', action: 'ansehen', classCodes: classList(attendeeClass(booking) || (identity && identity.studentClass)), subjectEmail: email, status: 'gebucht' });
        }
        for (const offer of ownOffers) {
            const offerBooked = attendees ? attendees.filter((r) => text(r.angebotId) === text(offer.angebotId || offer.itemId || offer.id)).length : null;
            out.push({ id: 'projekttage-angebot-' + text(offer.angebotId || offer.itemId || offer.id), tool: 'projekttage', toolId: 'projektwochen', title: 'Projekttag-Angebot: ' + (text(offer.title) || 'eigenes Angebot'), meta: [statusOf(offer) || 'beantragt', offerBooked === null ? '' : offerBooked + ' von ' + (Number(offer.kapazitaet) || 0) + ' Plätzen gebucht'].filter(Boolean).join(' · '), date: offer.datum || aktion.startdatum, category: 'anmeldungen', action: statusOf(offer) === 'freigegeben' ? 'ansehen' : 'bearbeiten', classCodes: classList(offer.zielklassen).filter((c) => norm(c) !== 'alle'), ownerEmail: email, status: statusOf(offer) });
        }
    }

    return out.map(normalizeEntry);
}

/**
 * Einträge aus bereits geladenen Briefing-Kacheln (Fallback, wenn ein
 * Loader keine Rohdaten mitliefert). Kacheln ohne Sicht-Recht fallen weg.
 */
export function workEntriesFromCards(cards, _identity) {
    const out = [];
    for (const card of Array.isArray(cards) ? cards : []) {
        if (!card || card.presentation === 'stat' || card.presentation === 'week') continue;
        if (Array.isArray(card.entries) && card.entries.length) {
            out.push(...card.entries);
            continue;
        }
        const tool = identityToolForToolId(card.toolId);
        if (!tool || tool === 'termine') continue;
        for (const line of Array.isArray(card.lines) ? card.lines : []) {
            out.push({
                id: tool + ':' + text(line.label),
                tool,
                toolId: text(card.toolId),
                title: text(line.label),
                meta: text(line.meta),
                category: card.attention ? 'eingang' : 'fristen',
                action: /entscheidung|stellungnahme/i.test(text(line.meta)) ? 'entscheiden' : 'ansehen',
                ownerEmail: '',
                href: text(card.href)
            });
        }
    }
    return out.map(normalizeEntry);
}

/** „Heute wichtig“ als Kachel für die Startseite. */
export function buildHeuteWichtigCard(identity, entries, opts) {
    const items = buildHeuteWichtig(identity, entries, opts);
    return {
        widgetId: 'heute-wichtig',
        toolId: 'heute-wichtig',
        title: 'Heute wichtig',
        href: TOOL_HREF.termine,
        presentation: 'heute',
        lines: items.map((e) => ({
            label: e.title,
            meta: [e.toolLabel, e.meta].filter(Boolean).join(' · '),
            kicker: e.actionLabel,
            href: e.href,
            date: e.date,
            tool: e.tool
        })),
        summary: items.length
            ? items.length === 1
                ? '1 Eintrag braucht Aufmerksamkeit'
                : items.length + ' Einträge brauchen Aufmerksamkeit'
            : 'Nichts offen',
        attention: items.some((e) => e.action === 'entscheiden'),
        emptyText: 'Nichts offen – keine Entscheidungen oder Fristen für deine Rolle.',
        entries: items
    };
}

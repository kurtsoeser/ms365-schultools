/**
 * Struktur-Bäume für Stammdaten-Listen (Klassen / Lehrer / Schüler).
 * Quelle: settings.classes / teachers / students – unabhängig vom Canvas-Organigramm.
 */

function normStr(v) {
    return String(v ?? '').trim();
}

function normEmail(v) {
    return normStr(v).toLowerCase();
}

function yearKey(row) {
    const y = normStr(row && (row.year || row.abschlussjahr));
    return y || 'ohne-jahr';
}

function yearLabel(key) {
    if (key === 'ohne-jahr') return 'Ohne Abschlussjahr';
    return 'Jahrgang / Abschluss ' + key;
}

function classKey(row) {
    return normStr(row && (row.code || row.name)).toUpperCase() || 'ohne-klasse';
}

function classLabel(row) {
    const code = normStr(row && row.code);
    const name = normStr(row && row.name);
    if (code && name && code.toLowerCase() !== name.toLowerCase()) return code + ' · ' + name;
    return code || name || 'Klasse';
}

function studentClassKey(student) {
    return normStr(student && student.klasse).toUpperCase() || 'ohne-klasse';
}

/**
 * @param {object} [settings]
 * @returns {{
 *   roots: object[],
 *   counts: { groups: number, classes: number, people: number },
 *   source: string,
 *   scope: 'klassen'
 * }}
 */
export function buildKlassenStructureTree(settings) {
    const s = settings && typeof settings === 'object' ? settings : {};
    const classes = Array.isArray(s.classes) ? s.classes.slice() : [];
    /** @type {Map<string, object[]>} */
    const byYear = new Map();
    classes.forEach(function (c) {
        const y = yearKey(c);
        if (!byYear.has(y)) byYear.set(y, []);
        byYear.get(y).push(c);
    });
    const years = Array.from(byYear.keys()).sort(function (a, b) {
        if (a === 'ohne-jahr') return 1;
        if (b === 'ohne-jahr') return -1;
        return b.localeCompare(a, 'de', { numeric: true });
    });
    let people = 0;
    const roots = years.map(function (y) {
        const rows = byYear.get(y) || [];
        rows.sort(function (a, b) {
            return classLabel(a).localeCompare(classLabel(b), 'de', { numeric: true });
        });
        const children = rows.map(function (c) {
            /** @type {object[]} */
            const kids = [];
            const headName = normStr(c.headName);
            const headEmail = normEmail(c.headEmail);
            if (headName || headEmail) {
                people += 1;
                kids.push({
                    kind: 'person',
                    id: 'kv:' + classKey(c) + ':' + (headEmail || headName),
                    label: headName || headEmail,
                    email: headEmail,
                    role: 'Klassenvorstand',
                    depth: 2,
                    children: []
                });
            }
            return {
                kind: 'class',
                id: 'class:' + classKey(c),
                label: classLabel(c),
                code: normStr(c.code),
                year: normStr(c.year),
                depth: 1,
                classRow: c,
                children: kids
            };
        });
        return {
            kind: 'year',
            id: 'year:' + y,
            label: yearLabel(y),
            depth: 0,
            children: children
        };
    });
    return {
        roots: roots,
        counts: {
            groups: roots.length,
            classes: classes.length,
            people: people
        },
        source: classes.length ? 'classes' : 'empty',
        scope: 'klassen'
    };
}

/**
 * @param {object} [settings]
 * @returns {{
 *   roots: object[],
 *   counts: { groups: number, people: number },
 *   source: string,
 *   scope: 'lehrer'
 * }}
 */
export function buildLehrerStructureTree(settings) {
    const s = settings && typeof settings === 'object' ? settings : {};
    const teachers = (Array.isArray(s.teachers) ? s.teachers : [])
        .slice()
        .sort(function (a, b) {
            return normStr(a && a.name).localeCompare(normStr(b && b.name), 'de');
        });
    const people = teachers.map(function (t) {
        const em = normEmail(t && t.email);
        const name = normStr(t && t.name) || em || 'Lehrkraft';
        const code = normStr(t && t.code);
        return {
            kind: 'person',
            id: 'teacher:' + (em || name),
            label: code ? name + ' (' + code + ')' : name,
            email: em,
            code: code,
            role: 'Lehrkraft',
            depth: 1,
            teacherRow: t,
            children: []
        };
    });
    const roots = people.length
        ? [
              {
                  kind: 'group',
                  id: 'sec_lehrer',
                  label: 'Lehrkräfte',
                  depth: 0,
                  children: people
              }
          ]
        : [];
    return {
        roots: roots,
        counts: { groups: roots.length, people: people.length },
        source: people.length ? 'teachers' : 'empty',
        scope: 'lehrer'
    };
}

/**
 * Schüler nach Klassen (aus Klasse-Feld); Klassen ohne Schüler bleiben sichtbar.
 * @param {object} [settings]
 */
export function buildSchuelerStructureTree(settings) {
    const s = settings && typeof settings === 'object' ? settings : {};
    const classes = Array.isArray(s.classes) ? s.classes.slice() : [];
    const students = Array.isArray(s.students) ? s.students.slice() : [];

    /** @type {Map<string, { classRow: object|null, students: object[] }>} */
    const byClass = new Map();
    classes.forEach(function (c) {
        const key = classKey(c);
        byClass.set(key, { classRow: c, students: [] });
    });
    students.forEach(function (st) {
        const key = studentClassKey(st);
        if (!byClass.has(key)) {
            byClass.set(key, {
                classRow: { code: normStr(st.klasse), name: normStr(st.klasse) },
                students: []
            });
        }
        byClass.get(key).students.push(st);
    });

    /** @type {Map<string, string[]>} */
    const yearToKeys = new Map();
    byClass.forEach(function (bucket, key) {
        const y = yearKey(bucket.classRow || {});
        if (!yearToKeys.has(y)) yearToKeys.set(y, []);
        yearToKeys.get(y).push(key);
    });

    const years = Array.from(yearToKeys.keys()).sort(function (a, b) {
        if (a === 'ohne-jahr') return 1;
        if (b === 'ohne-jahr') return -1;
        return b.localeCompare(a, 'de', { numeric: true });
    });

    let people = 0;
    const roots = years.map(function (y) {
        const keys = yearToKeys.get(y) || [];
        keys.sort(function (a, b) {
            const la = classLabel((byClass.get(a) && byClass.get(a).classRow) || { code: a });
            const lb = classLabel((byClass.get(b) && byClass.get(b).classRow) || { code: b });
            return la.localeCompare(lb, 'de', { numeric: true });
        });
        const children = keys.map(function (key) {
            const bucket = byClass.get(key);
            const classRow = bucket.classRow || { code: key };
            const kids = (bucket.students || [])
                .slice()
                .sort(function (a, b) {
                    return normStr(a && a.name).localeCompare(normStr(b && b.name), 'de');
                })
                .map(function (st) {
                    people += 1;
                    const em = normEmail(st && st.email);
                    return {
                        kind: 'person',
                        id: 'student:' + (em || normStr(st.name)),
                        label: normStr(st.name) || em || 'Schüler:in',
                        email: em,
                        role: 'Schüler:in',
                        depth: 2,
                        studentRow: st,
                        children: []
                    };
                });
            return {
                kind: 'class',
                id: 'class:' + key,
                label: classLabel(classRow),
                code: normStr(classRow.code),
                year: normStr(classRow.year),
                depth: 1,
                classRow: classRow,
                children: kids
            };
        });
        return {
            kind: 'year',
            id: 'year:' + y,
            label: yearLabel(y),
            depth: 0,
            children: children
        };
    });

    return {
        roots: roots,
        counts: {
            groups: roots.length,
            classes: byClass.size,
            people: people
        },
        source: students.length || classes.length ? 'students' : 'empty',
        scope: 'schueler'
    };
}

function normalizeSgaScope(scope) {
    const s = String(scope || '')
        .trim()
        .toLowerCase();
    if (s === 'teacher' || s === 'lehrer' || s === 'lehrkraft') return 'teacher';
    if (s === 'student' || s === 'schueler' || s === 'schüler' || s === 'sv') return 'student';
    if (s === 'external' || s === 'extern' || s === 'eltern' || s === 'parent') return 'external';
    return s || 'other';
}

function sgaRoleLabel(scope) {
    const key = normalizeSgaScope(scope);
    if (key === 'teacher') return 'Lehrervertreter:in';
    if (key === 'student') return 'Schülervertreter:in';
    if (key === 'external') return 'Elternvertreter:in';
    return 'SGA-Mitglied';
}

function sgaGroupLabel(scope) {
    const key = normalizeSgaScope(scope);
    if (key === 'teacher') return 'Lehrervertretung';
    if (key === 'student') return 'Schülervertretung';
    if (key === 'external') return 'Elternvertretung';
    return 'Weitere';
}

/**
 * SGA: Lehrer- / Schüler- / Elternvertretung.
 * @param {object} [settings]
 */
export function buildSgaStructureTree(settings) {
    const s = settings && typeof settings === 'object' ? settings : {};
    const rows = Array.isArray(s.sga) ? s.sga.slice() : [];
    /** @type {Record<string, object[]>} */
    const buckets = {
        teacher: [],
        student: [],
        external: [],
        other: []
    };
    rows.forEach(function (row) {
        const key = normalizeSgaScope(row && row.scope);
        const bucket = buckets[key] || buckets.other;
        bucket.push(row);
    });
    const order = ['teacher', 'student', 'external', 'other'];
    let people = 0;
    const roots = order
        .filter(function (key) {
            return (buckets[key] || []).length > 0;
        })
        .map(function (key) {
            const list = (buckets[key] || []).slice().sort(function (a, b) {
                return normStr(a && a.name).localeCompare(normStr(b && b.name), 'de');
            });
            const children = list.map(function (row) {
                people += 1;
                const em = normEmail(row && row.email);
                return {
                    kind: 'person',
                    id: 'sga:' + key + ':' + (em || normStr(row.name)),
                    label: normStr(row.name) || em || 'Person',
                    email: em,
                    role: sgaRoleLabel(key),
                    depth: 1,
                    sgaRow: row,
                    children: []
                };
            });
            return {
                kind: 'group',
                id: 'sga-group:' + key,
                label: sgaGroupLabel(key),
                depth: 0,
                children: children
            };
        });
    return {
        roots: roots,
        counts: { groups: roots.length, people: people },
        source: people ? 'sga' : 'empty',
        scope: 'sga'
    };
}

const SV_SEAT_LABELS = [
    'Schulsprecher:in',
    'Schulsprecher-STV 1',
    'Schulsprecher-STV 2'
];

/**
 * Schülervertretung: Plätze / Rollen, optional Klasse als Meta.
 * @param {object} [settings]
 */
export function buildSchuelervertretungStructureTree(settings) {
    const s = settings && typeof settings === 'object' ? settings : {};
    const rows = Array.isArray(s.studentCouncil) ? s.studentCouncil.slice() : [];
    const children = rows.map(function (row, idx) {
        const em = normEmail(row && row.email);
        const name = normStr(row && row.name) || em || 'Platz ' + (idx + 1);
        const klasse = normStr(row && row.klasse);
        const role = SV_SEAT_LABELS[idx] || 'Schülervertreter:in';
        return {
            kind: 'person',
            id: 'sv:' + idx + ':' + (em || name),
            label: klasse ? name + ' · ' + klasse : name,
            email: em,
            role: role,
            depth: 1,
            studentCouncilRow: row,
            children: []
        };
    });
    const roots = children.length
        ? [
              {
                  kind: 'group',
                  id: 'sga_gruppe_schueler',
                  label: 'Schülervertretung',
                  depth: 0,
                  children: children
              }
          ]
        : [];
    return {
        roots: roots,
        counts: { groups: roots.length, people: children.length },
        source: children.length ? 'studentCouncil' : 'empty',
        scope: 'schuelervertretung'
    };
}

/**
 * @param {string} scopeId
 * @param {object} [settings]
 */
/**
 * Eltern nach Klasse (aus Schüler.parentPairs).
 * @param {object} [settings]
 * @param {{ q?: string, klasse?: string }} [filter]
 */
export function buildElternStructureTree(settings, filter) {
    const s = settings && typeof settings === 'object' ? settings : {};
    const f = filter && typeof filter === 'object' ? filter : {};
    const q = normStr(f.q).toLowerCase();
    const klasseFilter = normStr(f.klasse).toUpperCase() || normStr(f.klasse);
    const students = Array.isArray(s.students) ? s.students : [];
    /** @type {Map<string, Map<string, { name: string, email: string }>>} */
    const byClass = new Map();
    let people = 0;
    students.forEach(function (st) {
        const klasse = normStr(st && st.klasse) || '—';
        const klasseKey = klasse === '—' ? '—' : klasse.toUpperCase();
        if (klasseFilter && klasseKey !== klasseFilter && klasse !== klasseFilter) return;
        const pairs = Array.isArray(st && st.parentPairs) ? st.parentPairs : [];
        const childName = normStr(st && st.name);
        const childEmail = normEmail(st && st.email);
        pairs.forEach(function (p) {
            const em = normEmail(p && p.email);
            if (!em || em.indexOf('@') === -1) return;
            const name = normStr(p && p.name);
            if (q) {
                const hay = [name, em, childName, childEmail, klasse].join(' ').toLowerCase();
                if (hay.indexOf(q) === -1) return;
            }
            if (!byClass.has(klasse)) byClass.set(klasse, new Map());
            const map = byClass.get(klasse);
            if (!map.has(em)) {
                map.set(em, { name: name, email: em });
                people += 1;
            }
        });
    });
    const keys = Array.from(byClass.keys()).sort(function (a, b) {
        if (a === '—') return 1;
        if (b === '—') return -1;
        return a.localeCompare(b, 'de', { numeric: true });
    });
    const roots = keys.map(function (klasse) {
        const map = byClass.get(klasse) || new Map();
        const children = Array.from(map.values())
            .sort(function (a, b) {
                return (a.name || a.email).localeCompare(b.name || b.email, 'de');
            })
            .map(function (g) {
                return {
                    kind: 'person',
                    id: 'eltern:' + klasse + ':' + g.email,
                    label: g.name || g.email,
                    email: g.email,
                    role: 'Eltern',
                    depth: 1,
                    children: []
                };
            });
        return {
            kind: 'class',
            id: 'eltern-class:' + klasse,
            label: klasse === '—' ? 'Ohne Klasse' : 'Klasse ' + klasse,
            depth: 0,
            children: children
        };
    });
    return {
        roots: roots,
        counts: { groups: roots.length, classes: roots.length, people: people },
        source: people ? 'eltern' : 'empty',
        scope: 'eltern'
    };
}

export function buildListStructureTree(scopeId, settings, filter) {
    const scope = String(scopeId || '').toLowerCase();
    if (scope === 'lehrer') return buildLehrerStructureTree(settings);
    if (scope === 'schueler') return buildSchuelerStructureTree(settings);
    if (scope === 'eltern') return buildElternStructureTree(settings, filter);
    if (scope === 'sga') return buildSgaStructureTree(settings);
    if (scope === 'schuelervertretung') return buildSchuelervertretungStructureTree(settings);
    return buildKlassenStructureTree(settings);
}

export default {
    buildKlassenStructureTree,
    buildLehrerStructureTree,
    buildSchuelerStructureTree,
    buildElternStructureTree,
    buildSgaStructureTree,
    buildSchuelervertretungStructureTree,
    buildListStructureTree
};

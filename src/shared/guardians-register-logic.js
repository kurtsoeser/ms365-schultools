/**
 * Eltern-Register als Sicht auf Schüler.parentPairs (kanonisch: guardians + guardianIds).
 */

function normStr(v) {
    return String(v ?? '').trim();
}

function normEmail(v) {
    return normStr(v).toLowerCase();
}

function normCode(v) {
    return normStr(v).toUpperCase();
}

/**
 * @param {object[]} students
 * @returns {{
 *   email: string,
 *   name: string,
 *   phone: string,
 *   children: { name: string, email: string, klasse: string }[],
 *   classCodes: string[]
 * }[]}
 */
export function deriveGuardianRegisterRows(students) {
    /** @type {Map<string, { email: string, name: string, phone: string, children: object[], classSet: Set<string> }>} */
    const byEmail = new Map();
    (Array.isArray(students) ? students : []).forEach(function (stu) {
        const child = {
            name: normStr(stu && stu.name),
            email: normEmail(stu && stu.email),
            klasse: normStr(stu && stu.klasse)
        };
        const pairs = Array.isArray(stu && stu.parentPairs) ? stu.parentPairs : [];
        pairs.forEach(function (p) {
            const em = normEmail(p && p.email);
            if (!em || em.indexOf('@') === -1) return;
            let row = byEmail.get(em);
            if (!row) {
                row = {
                    email: em,
                    name: normStr(p && p.name),
                    phone: normStr(p && p.phone),
                    children: [],
                    classSet: new Set()
                };
                byEmail.set(em, row);
            } else {
                if (!row.name && normStr(p && p.name)) row.name = normStr(p.name);
                if (!row.phone && normStr(p && p.phone)) row.phone = normStr(p.phone);
            }
            const already = row.children.some(function (c) {
                return (
                    (c.email && child.email && c.email === child.email) ||
                    (c.name && child.name && c.name === child.name && c.klasse === child.klasse)
                );
            });
            if (!already) row.children.push(child);
            if (child.klasse) row.classSet.add(normCode(child.klasse) || child.klasse);
        });
    });

    return Array.from(byEmail.values())
        .map(function (r) {
            const classCodes = Array.from(r.classSet).sort(function (a, b) {
                return a.localeCompare(b, 'de', { numeric: true });
            });
            const children = r.children.slice().sort(function (a, b) {
                const ka = (a.klasse || '') + '|' + (a.name || '');
                const kb = (b.klasse || '') + '|' + (b.name || '');
                return ka.localeCompare(kb, 'de', { numeric: true });
            });
            return {
                email: r.email,
                name: r.name,
                phone: r.phone,
                children: children,
                classCodes: classCodes
            };
        })
        .sort(function (a, b) {
            return (a.name || a.email).localeCompare(b.name || b.email, 'de');
        });
}

/**
 * @param {ReturnType<typeof deriveGuardianRegisterRows>} rows
 * @param {{ q?: string, klasse?: string }} [filters]
 */
export function filterGuardianRegisterRows(rows, filters) {
    const f = filters && typeof filters === 'object' ? filters : {};
    const q = normStr(f.q).toLowerCase();
    const klasse = normCode(f.klasse) || normStr(f.klasse);
    return (Array.isArray(rows) ? rows : []).filter(function (row) {
        if (klasse) {
            const hit = (row.classCodes || []).some(function (c) {
                return (normCode(c) || c) === klasse;
            });
            if (!hit) return false;
        }
        if (!q) return true;
        const hay = [
            row.name,
            row.email,
            row.phone,
            (row.classCodes || []).join(' '),
            (row.children || [])
                .map(function (c) {
                    return [c.name, c.email, c.klasse].join(' ');
                })
                .join(' ')
        ]
            .join(' ')
            .toLowerCase();
        return hay.indexOf(q) !== -1;
    });
}

/**
 * Elternzeilen → CSV (eine Zeile pro Elternteil × Kind).
 * @param {ReturnType<typeof deriveGuardianRegisterRows>} rows
 */
export function guardianRegisterToCsvLines(rows) {
    const lines = ['Name;E-Mail;Telefon;Klasse;Kind;Kind-E-Mail'];
    (Array.isArray(rows) ? rows : []).forEach(function (row) {
        const kids = row.children && row.children.length ? row.children : [{ name: '', email: '', klasse: '' }];
        kids.forEach(function (c) {
            lines.push(
                [
                    normStr(row.name),
                    normStr(row.email),
                    normStr(row.phone),
                    normStr(c.klasse),
                    normStr(c.name),
                    normStr(c.email)
                ].join(';')
            );
        });
    });
    return lines.join('\n');
}

/**
 * Elternzeilen → AOA für Excel (eine Zeile pro Elternteil × Kind).
 * @param {ReturnType<typeof deriveGuardianRegisterRows>} rows
 * @returns {any[][]}
 */
export function guardianRegisterToAoa(rows) {
    const aoa = [['Name', 'E-Mail', 'Telefon', 'Klasse', 'Kind', 'Kind-E-Mail']];
    (Array.isArray(rows) ? rows : []).forEach(function (row) {
        const kids = row.children && row.children.length ? row.children : [{ name: '', email: '', klasse: '' }];
        kids.forEach(function (c) {
            aoa.push([
                normStr(row.name),
                normStr(row.email),
                normStr(row.phone),
                normStr(c.klasse),
                normStr(c.name),
                normStr(c.email)
            ]);
        });
    });
    return aoa;
}

/**
 * CSV/Text → flache Import-Zeilen.
 * @param {string} text
 * @returns {{ name: string, email: string, phone: string, klasse: string, childName: string, childEmail: string }[]}
 */
export function parseGuardianRegisterImportText(text) {
    const out = [];
    String(text || '')
        .replace(/^\uFEFF/, '')
        .split(/\r?\n/)
        .forEach(function (line, idx) {
            const raw = normStr(line);
            if (!raw || raw.charAt(0) === '#') return;
            const parts = raw.split(/[;\t|,]/).map(function (p) {
                return normStr(p);
            });
            if (!parts.length) return;
            const head = parts.join(' ').toLowerCase();
            if (
                idx === 0 &&
                (head.indexOf('e-mail') !== -1 || head.indexOf('email') !== -1) &&
                head.indexOf('name') !== -1
            ) {
                return;
            }
            const emailIdx = parts.findIndex(function (p) {
                return p.indexOf('@') !== -1;
            });
            if (emailIdx < 0) return;
            const email = normEmail(parts[emailIdx]);
            const name = emailIdx > 0 ? parts[0] : '';
            const phone = parts[2] && parts[2].indexOf('@') === -1 && emailIdx !== 2 ? parts[2] : '';
            let klasse = '';
            let childName = '';
            let childEmail = '';
            for (let i = 0; i < parts.length; i++) {
                if (i === emailIdx) continue;
                const p = parts[i];
                if (!p) continue;
                if (p.indexOf('@') !== -1) {
                    if (normEmail(p) !== email) childEmail = normEmail(p);
                    continue;
                }
                if (!klasse && /^[0-9].*[A-Za-zÄÖÜäöüß]?$/.test(p) && p.length <= 12) {
                    klasse = p;
                    continue;
                }
                if (!name || (i > 0 && !childName && p !== name && p !== phone)) {
                    if (p !== name && p !== phone) childName = childName || p;
                }
            }
            // typisches Format Name;Email;Phone;Klasse;Kind;KindMail
            if (parts.length >= 5) {
                if (!klasse) klasse = parts[3] || '';
                if (!childName) childName = parts[4] || '';
                if (!childEmail && parts[5]) childEmail = normEmail(parts[5]);
            }
            out.push({
                name: name,
                email: email,
                phone: phone,
                klasse: klasse,
                childName: childName,
                childEmail: childEmail
            });
        });
    return out;
}

/**
 * Importierte Elternzeilen in Schüler.parentPairs mergen.
 * @param {object[]} students
 * @param {{ name: string, email: string, phone?: string, klasse?: string, childName?: string, childEmail?: string }[]} imports
 * @returns {{ students: object[], linked: number, unmatched: number }}
 */
export function mergeGuardianImportIntoStudents(students, imports) {
    const list = (Array.isArray(students) ? students : []).map(function (s) {
        return Object.assign({}, s, {
            parentPairs: Array.isArray(s.parentPairs) ? s.parentPairs.map(function (p) {
                return Object.assign({}, p);
            }) : []
        });
    });
    let linked = 0;
    let unmatched = 0;

    function findStudent(imp) {
        const childEm = normEmail(imp.childEmail);
        if (childEm) {
            const byMail = list.find(function (s) {
                return normEmail(s.email) === childEm;
            });
            if (byMail) return byMail;
        }
        const kn = normStr(imp.childName).toLowerCase();
        const kk = normCode(imp.klasse) || normStr(imp.klasse).toUpperCase();
        if (kn) {
            return list.find(function (s) {
                const sn = normStr(s.name).toLowerCase();
                if (sn !== kn) return false;
                if (!kk) return true;
                return (normCode(s.klasse) || normStr(s.klasse).toUpperCase()) === kk;
            });
        }
        return null;
    }

    (Array.isArray(imports) ? imports : []).forEach(function (imp) {
        const em = normEmail(imp && imp.email);
        if (!em || em.indexOf('@') === -1) {
            unmatched += 1;
            return;
        }
        const stu = findStudent(imp);
        if (!stu) {
            unmatched += 1;
            return;
        }
        const pairs = Array.isArray(stu.parentPairs) ? stu.parentPairs : (stu.parentPairs = []);
        const hit = pairs.find(function (p) {
            return normEmail(p.email) === em;
        });
        if (hit) {
            if (normStr(imp.name)) hit.name = normStr(imp.name);
            if (normStr(imp.phone)) hit.phone = normStr(imp.phone);
        } else {
            pairs.push({
                name: normStr(imp.name),
                email: em,
                phone: normStr(imp.phone)
            });
        }
        linked += 1;
    });

    return { students: list, linked: linked, unmatched: unmatched };
}

/**
 * Eltern-Felder in allen Schüler-parentPairs mit gleicher E-Mail aktualisieren.
 * @param {object[]} students
 * @param {string} email
 * @param {{ name?: string, email?: string, phone?: string }} patch
 */
export function patchGuardianOnStudents(students, email, patch) {
    const key = normEmail(email);
    const nextEmail = patch && patch.email != null ? normEmail(patch.email) : key;
    return (Array.isArray(students) ? students : []).map(function (s) {
        const pairs = Array.isArray(s.parentPairs) ? s.parentPairs : [];
        let changed = false;
        const nextPairs = pairs.map(function (p) {
            if (normEmail(p.email) !== key) return p;
            changed = true;
            return {
                name: patch && patch.name != null ? normStr(patch.name) : normStr(p.name),
                email: nextEmail,
                phone: patch && patch.phone != null ? normStr(patch.phone) : normStr(p.phone)
            };
        });
        if (!changed) return s;
        return Object.assign({}, s, { parentPairs: nextPairs });
    });
}

/**
 * Eltern-E-Mail von allen Schülern entfernen.
 * @param {object[]} students
 * @param {string} email
 */
export function removeGuardianFromStudents(students, email) {
    const key = normEmail(email);
    return (Array.isArray(students) ? students : []).map(function (s) {
        const pairs = Array.isArray(s.parentPairs) ? s.parentPairs : [];
        const next = pairs.filter(function (p) {
            return normEmail(p.email) !== key;
        });
        if (next.length === pairs.length) return s;
        return Object.assign({}, s, { parentPairs: next });
    });
}

export default {
    deriveGuardianRegisterRows,
    filterGuardianRegisterRows,
    guardianRegisterToCsvLines,
    guardianRegisterToAoa,
    parseGuardianRegisterImportText,
    mergeGuardianImportIntoStudents,
    patchGuardianOnStudents,
    removeGuardianFromStudents
};

/**
 * Detailansichten mit Prozesskette (Live-App).
 *
 * Eine Komponente für alle Workflows: Schritte erledigt/aktuell/offen,
 * Status in Klartext, nächste Aktion, zuständige Rolle, Datum.
 * Schritte werden aus dem echten Status der Tools abgeleitet
 * (Schema-/Modell-Statuswerte), nicht erfunden.
 *
 * Rechte zentral über Identität + Tool-Rechte (identity-resolver.js,
 * heute-wichtig.js): Fremd-Link -> „Kein Zugriff“ ohne Daten.
 * UI-Rechte ersetzen keine SharePoint-/Graph-Rechte im Tenant.
 */
import { canSeeWorkEntry } from './heute-wichtig.js';
import { buildIdentity, getCachedIdentity } from './identity-resolver.js';

function norm(v) {
    return String(v || '').trim().toLowerCase();
}
function text(v) {
    return String(v || '').trim();
}
function esc(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}
function classList(v) {
    if (Array.isArray(v)) return v.map(text).filter(Boolean);
    return String(v || '')
        .split(/[;,]/)
        .map(text)
        .filter(Boolean);
}
function fmtDate(v) {
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v || ''));
    if (!m) return '';
    return m[3] + '.' + m[2] + '.' + m[1];
}

const done = (label, role, date) => ({ label, state: 'done', role: role || '', date: fmtDate(date) });
const current = (label, role, date) => ({ label, state: 'current', role: role || '', date: fmtDate(date) });
const open = (label, role, date) => ({ label, state: 'open', role: role || '', date: fmtDate(date) });

/**
 * Ehrlicher Praxis-Hinweis je Tool – nur, was das Tool wirklich nutzt
 * (SharePoint-Liste im Tenant; Approvals nur Freistellung/Aktivität,
 * wo die UI den Fallback ohne Approvals-Flow ausdrücklich nennt).
 */
export const REAL_FLOW = {
    freistellungen:
        'Der Antrag liegt in einer SharePoint-Liste im Tenant Ihrer Schule. Wenn der Approvals-Flow eingerichtet ist, entscheidet die zuständige Person dort; sonst hier im Tool.',
    krankmeldungen:
        'Die Meldung liegt in einer SharePoint-Liste im Tenant Ihrer Schule. Nur berechtigte Personen sehen sie – die Direktion sieht nur die Anzahl.',
    elternbrief:
        'Brief und Lesestatus liegen in SharePoint-Listen im Tenant Ihrer Schule. Eltern öffnen ihren persönlichen Link; ein automatischer Versand findet nicht statt.',
    einsammler:
        'Einsammlung und Rückmeldungen liegen in SharePoint-Listen im Tenant Ihrer Schule. Eltern antworten über ihren persönlichen Link.',
    schulaktivitaeten:
        'Der Antrag liegt in einer SharePoint-Liste im Tenant Ihrer Schule. Kalender-Einladungen laufen über Microsoft 365, wenn sie hier ausgelöst werden.',
    schularbeiten:
        'Der Termin liegt im gemeinsamen Planer im Tenant Ihrer Schule. Fixierte Termine können in den Gruppenkalender des Klassen-Teams synchronisiert werden.',
    aufgaben:
        'Die Aufgabe liegt in einer SharePoint-Liste im Tenant Ihrer Schule. Benachrichtigungen laufen nur, wenn sie hier ausgelöst werden.',
    technik:
        'Die Meldung liegt in einer SharePoint-Liste im Tenant Ihrer Schule. Nur IT und die meldende Person sehen den Stand.'
};

const STATUS_LABEL = {
    freistellungen: { ausstehend: 'Wartet auf Entscheidung', genehmigt: 'Genehmigt', abgelehnt: 'Abgelehnt' },
    krankmeldungen: { neu: 'Neu eingegangen', zur_kenntnis: 'Zur Kenntnis genommen', archiviert: 'Archiviert' },
    elternbrief: {
        entwurf: 'Entwurf – noch nicht gesendet',
        bereit: 'Bereit zum Versand',
        gesendet: 'Gesendet – Lesebestätigungen laufen',
        geschlossen: 'Geschlossen',
        archiviert: 'Archiviert'
    },
    einsammler: {
        entwurf: 'Entwurf – noch nicht aktiv',
        aktiv: 'Aktiv – Rückmeldungen laufen',
        geschlossen: 'Geschlossen',
        archiviert: 'Archiviert'
    },
    schulaktivitaeten: {
        entwurf: 'Entwurf – noch nicht eingereicht',
        beantragt: 'Eingereicht – wartet auf Direktion',
        kv_stellungnahme: 'In Prüfung beim Klassenvorstand',
        nachforderung: 'Ergänzung erforderlich',
        genehmigt: 'Genehmigt',
        abgelehnt: 'Nicht genehmigt',
        abgesagt: 'Abgesagt'
    },
    schularbeiten: { beantragt: 'Beantragt – noch nicht fixiert', fixiert: 'Fixiert', abgelehnt: 'Abgelehnt' },
    aufgaben: { offen: 'Offen', in_arbeit: 'In Arbeit', erledigt: 'Erledigt', abgelehnt: 'Abgelehnt' },
    technik: { offen: 'Offen', in_arbeit: 'In Arbeit', erledigt: 'Erledigt', abgelehnt: 'Abgelehnt' }
};

function chainFor(tool, item) {
    const it = item || {};
    const st = norm(it.status);
    switch (tool) {
        case 'freistellungen': {
            const kvDone = !!(it.genehmigtVonKv || it.genehmigtAmKv);
            const dirDone = !!(it.genehmigtVonDirektion || it.genehmigtAmDirektion);
            if (st === 'genehmigt') {
                return {
                    steps: [
                        done('Antrag eingereicht', 'Antragsteller:in', it.beantragtAm || it.createdAt),
                        kvDone
                            ? done('Klassenvorstand geprüft', 'Klassenvorstand', it.genehmigtAmKv)
                            : done('Geprüft', 'Klassenvorstand / Direktion'),
                        done('Entscheidung: genehmigt', dirDone ? 'Direktion' : 'Zuständige Person', it.genehmigtAmDirektion),
                        current('Freistellung gilt', '', it.beginn)
                    ],
                    nextAction: 'Kein Schritt offen – die Freistellung ist genehmigt.',
                    responsible: ''
                };
            }
            if (st === 'abgelehnt') {
                return {
                    steps: [
                        done('Antrag eingereicht', 'Antragsteller:in', it.beantragtAm || it.createdAt),
                        done('Geprüft', 'Klassenvorstand / Direktion'),
                        current('Entscheidung: abgelehnt', text(it.abgelehntVon) || 'Zuständige Person', it.abgelehntAm)
                    ],
                    nextAction: 'Kein Schritt offen – der Antrag wurde abgelehnt.',
                    responsible: ''
                };
            }
            return {
                steps: [
                    done('Antrag eingereicht', 'Antragsteller:in', it.beantragtAm || it.createdAt),
                    kvDone
                        ? done('Klassenvorstand geprüft', 'Klassenvorstand', it.genehmigtAmKv)
                        : current('Klassenvorstand / Direktion prüft', 'Klassenvorstand / Direktion'),
                    kvDone ? current('Direktion entscheidet', 'Direktion') : open('Entscheidung', 'Direktion'),
                    open('Freistellung gilt oder Ablehnung', '', it.beginn)
                ],
                nextAction: kvDone
                    ? 'Die Direktion entscheidet über den Antrag.'
                    : 'Klassenvorstand oder Direktion prüft und entscheidet.',
                responsible: kvDone ? 'Direktion' : 'Klassenvorstand / Direktion'
            };
        }
        case 'krankmeldungen': {
            if (st === 'archiviert') {
                return {
                    steps: [
                        done('Meldung eingegangen', 'Verwaltung / Eltern', it.gemeldetAm),
                        done('Zur Kenntnis genommen', 'Verwaltung'),
                        current('Archiviert', 'Verwaltung')
                    ],
                    nextAction: 'Kein Schritt offen.',
                    responsible: ''
                };
            }
            if (st === 'zur_kenntnis') {
                return {
                    steps: [
                        done('Meldung eingegangen', 'Verwaltung / Eltern', it.gemeldetAm),
                        done('Zur Kenntnis genommen', 'Verwaltung'),
                        current('Klassenvorstand sieht die Meldung', 'Klassenvorstand')
                    ],
                    nextAction: 'Kein Schritt offen – die Meldung ist gesehen.',
                    responsible: ''
                };
            }
            return {
                steps: [
                    done('Meldung eingegangen', 'Verwaltung / Eltern', it.gemeldetAm),
                    current('Verwaltung nimmt zur Kenntnis', 'Verwaltung'),
                    open('Klassenvorstand sieht die Meldung', 'Klassenvorstand')
                ],
                nextAction: 'Die Verwaltung markiert die Meldung als zur Kenntnis genommen.',
                responsible: 'Verwaltung'
            };
        }
        case 'elternbrief': {
            const total = Number(it.empfaengerGesamt ?? it.total ?? 0);
            const read = Number(it.gelesen ?? it.read ?? 0);
            if (st === 'entwurf') {
                return {
                    steps: [
                        done('Elternbrief erstellt', 'Ersteller:in', it.erstelltAm),
                        current('Senden freigeben', 'Ersteller:in'),
                        open('Eltern lesen und bestätigen', 'Eltern', it.faelligAm)
                    ],
                    nextAction: 'Senden freigeben, dann erscheinen die Eltern-Links.',
                    responsible: 'Ersteller:in'
                };
            }
            if (st === 'geschlossen' || st === 'archiviert') {
                return {
                    steps: [
                        done('Elternbrief erstellt', 'Ersteller:in', it.erstelltAm),
                        done('Links freigegeben', 'Ersteller:in', it.gesendetAm),
                        done('Lesebestätigungen', 'Eltern', it.faelligAm),
                        current(st === 'archiviert' ? 'Archiviert' : 'Geschlossen', 'Ersteller:in')
                    ],
                    nextAction: 'Kein Schritt offen.',
                    responsible: ''
                };
            }
            const allRead = total > 0 && read >= total;
            return {
                steps: [
                    done('Elternbrief erstellt', 'Ersteller:in', it.erstelltAm),
                    done('Links freigegeben', 'Ersteller:in', it.gesendetAm),
                    allRead
                        ? done('Alle haben gelesen', 'Eltern', it.faelligAm)
                        : current('Lesebestätigungen laufen', 'Eltern', it.faelligAm),
                    allRead ? current('Abschließen', 'Ersteller:in') : open('Offene nachfassen', 'Ersteller:in')
                ],
                nextAction: allRead
                    ? 'Alle Lesebestätigungen sind da – Brief kann geschlossen werden.'
                    : 'Offene Lesebestätigungen nachfassen.',
                responsible: allRead ? 'Ersteller:in' : 'Eltern / Ersteller:in'
            };
        }
        case 'einsammler': {
            const total = Number(it.empfaengerGesamt ?? it.total ?? 0);
            const doneCount = Number(it.erledigt ?? it.done ?? 0);
            if (st === 'entwurf') {
                return {
                    steps: [
                        done('Einsammlung erstellt', 'Ersteller:in', it.erstelltAm),
                        current('Aktivieren und Links erzeugen', 'Ersteller:in'),
                        open('Rückmeldungen kommen herein', 'Eltern', it.faelligAm)
                    ],
                    nextAction: 'Aktivieren, dann erscheinen die Eltern-Links.',
                    responsible: 'Ersteller:in'
                };
            }
            if (st === 'geschlossen' || st === 'archiviert') {
                return {
                    steps: [
                        done('Einsammlung erstellt', 'Ersteller:in', it.erstelltAm),
                        done('Links aktiv', 'Ersteller:in'),
                        done('Rückmeldungen', 'Eltern', it.faelligAm),
                        current(st === 'archiviert' ? 'Archiviert' : 'Geschlossen', 'Ersteller:in')
                    ],
                    nextAction: 'Kein Schritt offen.',
                    responsible: ''
                };
            }
            const allDone = total > 0 && doneCount >= total;
            return {
                steps: [
                    done('Einsammlung erstellt', 'Ersteller:in', it.erstelltAm),
                    done('Links aktiv', 'Ersteller:in'),
                    allDone
                        ? done('Alle Rückmeldungen da', 'Eltern', it.faelligAm)
                        : current('Rückmeldungen laufen', 'Eltern', it.faelligAm),
                    allDone ? current('Liste abschließen', 'Ersteller:in') : open('Offene nachfassen', 'Ersteller:in')
                ],
                nextAction: allDone
                    ? 'Alle Rückmeldungen sind da – Liste kann geschlossen werden.'
                    : 'Offene Rückmeldungen nachfassen.',
                responsible: allDone ? 'Ersteller:in' : 'Eltern / Ersteller:in'
            };
        }
        case 'schulaktivitaeten': {
            if (st === 'entwurf') {
                return {
                    steps: [
                        done('Entwurf angelegt', 'Lehrkraft'),
                        current('Antrag einreichen', 'Lehrkraft'),
                        open('Prüfung und Entscheidung', 'Klassenvorstand / Direktion'),
                        open('Aktivität findet statt', '', it.startdatum)
                    ],
                    nextAction: 'Antrag einreichen.',
                    responsible: 'Lehrkraft'
                };
            }
            if (st === 'kv_stellungnahme') {
                return {
                    steps: [
                        done('Antrag eingereicht', 'Lehrkraft', it.beantragtAm),
                        current('Klassenvorstand gibt Stellungnahme', 'Klassenvorstand'),
                        open('Direktion entscheidet', 'Direktion'),
                        open('Aktivität findet statt', '', it.startdatum)
                    ],
                    nextAction: 'Der Klassenvorstand gibt die Stellungnahme ab.',
                    responsible: 'Klassenvorstand'
                };
            }
            if (st === 'nachforderung') {
                return {
                    steps: [
                        done('Antrag eingereicht', 'Lehrkraft', it.beantragtAm),
                        done('Geprüft', 'Klassenvorstand / Direktion'),
                        current('Ergänzung erforderlich', 'Lehrkraft'),
                        open('Erneute Entscheidung', 'Direktion')
                    ],
                    nextAction: 'Die Lehrkraft ergänzt den Antrag.',
                    responsible: 'Lehrkraft'
                };
            }
            if (st === 'genehmigt') {
                return {
                    steps: [
                        done('Antrag eingereicht', 'Lehrkraft', it.beantragtAm),
                        done('Geprüft', 'Klassenvorstand / Direktion'),
                        done('Entscheidung: genehmigt', 'Direktion'),
                        current('Aktivität findet statt', 'Lehrkraft', it.startdatum)
                    ],
                    nextAction: 'Kein Schritt offen – die Aktivität ist genehmigt.',
                    responsible: ''
                };
            }
            if (st === 'abgelehnt' || st === 'abgesagt') {
                return {
                    steps: [
                        done('Antrag eingereicht', 'Lehrkraft', it.beantragtAm),
                        done('Geprüft', 'Klassenvorstand / Direktion'),
                        current(st === 'abgesagt' ? 'Aktivität abgesagt' : 'Entscheidung: nicht genehmigt', 'Direktion')
                    ],
                    nextAction: 'Kein Schritt offen.',
                    responsible: ''
                };
            }
            return {
                steps: [
                    done('Antrag eingereicht', 'Lehrkraft', it.beantragtAm),
                    current('Direktion prüft und entscheidet', 'Direktion'),
                    open('Aktivität findet statt', '', it.startdatum)
                ],
                nextAction: 'Die Direktion entscheidet über den Antrag.',
                responsible: 'Direktion'
            };
        }
        case 'schularbeiten': {
            if (st === 'fixiert') {
                return {
                    steps: [
                        done('Termin eingetragen', 'Lehrkraft'),
                        done('Termin fixiert', 'Lehrkraft / Direktion'),
                        current('Im Kalender sichtbar', 'Klasse', it.datum)
                    ],
                    nextAction: 'Kein Schritt offen – der Termin steht.',
                    responsible: ''
                };
            }
            if (st === 'abgelehnt') {
                return {
                    steps: [
                        done('Termin eingetragen', 'Lehrkraft'),
                        current('Termin abgelehnt', 'Direktion')
                    ],
                    nextAction: 'Neuen Termin eintragen oder mit der Direktion klären.',
                    responsible: 'Lehrkraft'
                };
            }
            return {
                steps: [
                    done('Termin eingetragen', 'Lehrkraft'),
                    current('Fixierung ausständig', 'Lehrkraft / Direktion'),
                    open('Im Kalender sichtbar', 'Klasse', it.datum)
                ],
                nextAction: 'Termin fixieren, damit die Klasse ihn verbindlich sieht.',
                responsible: 'Lehrkraft / Direktion'
            };
        }
        case 'aufgaben':
        case 'technik': {
            const assignee = tool === 'technik' ? 'IT' : text(it.zuweisungName) || 'Zuständige Person';
            if (st === 'erledigt') {
                return {
                    steps: [
                        done(tool === 'technik' ? 'Meldung eingegangen' : 'Aufgabe angelegt', '', it.gemeldetAm || it.erstelltAm),
                        done('Bearbeitet', assignee),
                        current('Erledigt', assignee, it.erledigtAm)
                    ],
                    nextAction: 'Kein Schritt offen.',
                    responsible: ''
                };
            }
            if (st === 'abgelehnt') {
                return {
                    steps: [
                        done(tool === 'technik' ? 'Meldung eingegangen' : 'Aufgabe angelegt', '', it.gemeldetAm || it.erstelltAm),
                        current('Abgelehnt', assignee)
                    ],
                    nextAction: 'Bei Bedarf neu anlegen oder Rückfrage klären.',
                    responsible: ''
                };
            }
            if (st === 'in_arbeit') {
                return {
                    steps: [
                        done(tool === 'technik' ? 'Meldung eingegangen' : 'Aufgabe angelegt', '', it.gemeldetAm || it.erstelltAm),
                        current('In Arbeit', assignee, it.frist),
                        open('Erledigt', assignee)
                    ],
                    nextAction: assignee + ' bearbeitet und markiert als erledigt.',
                    responsible: assignee
                };
            }
            return {
                steps: [
                    done(tool === 'technik' ? 'Meldung eingegangen' : 'Aufgabe angelegt', '', it.gemeldetAm || it.erstelltAm),
                    current('Offen – Bearbeitung starten', assignee, it.frist),
                    open('Erledigt', assignee)
                ],
                nextAction: assignee + ' übernimmt die Bearbeitung.',
                responsible: assignee
            };
        }
        default:
            return {
                steps: [done('Eintrag angelegt'), current('Status prüfen'), open('Abschließen')],
                nextAction: 'Status prüfen.',
                responsible: ''
            };
    }
}

/** Prozesskette als Daten (testbar). */
export function buildProcessChain(tool, item) {
    const t = norm(tool);
    const st = norm(item && item.status);
    const labels = STATUS_LABEL[t] || {};
    const chain = chainFor(t, item || {});
    return {
        tool: t,
        status: st,
        statusLabel: labels[st] || text(item && item.status) || 'Status offen',
        steps: chain.steps,
        nextAction: chain.nextAction,
        responsible: chain.responsible,
        realFlow: REAL_FLOW[t] || 'Die Daten liegen im Tenant Ihrer Schule, nur berechtigte Personen sehen sie.'
    };
}

/** Item -> Eintrag für die zentrale Rechteprüfung (heute-wichtig.js). */
export function detailEntryFor(tool, item) {
    const it = item || {};
    const t = norm(tool);
    return {
        tool: t,
        id: text(it.itemId || it.id || it.aktivitaetId),
        title: text(it.titel || it.title || it.betreff || it.schuelerName),
        classCodes: classList(it.klasseCodes || it.klasseCode || it.klasse),
        ownerEmail: norm(
            it.authorEmail || it.beantragtVon || it.erstellerEmail || it.lehrerEmail || it.erstelltVonEmail || it.melderEmail
        ),
        subjectEmail: norm(it.schuelerEmail || it.gemeldetVonEmail),
        assigneeEmail: norm(it.zuweisungEmail || it.bearbeitetVonEmail),
        status: norm(it.status)
    };
}

/**
 * Darf diese Identität das Detail sehen? Zentral, fail-closed.
 * Direktion/Krankmeldung: nur Anzahl, kein Detail.
 * Verwaltung/Freistellung: kein Detail, keine Genehmigung.
 * Schüler:in: nur Eigenes (keine Vertretung, kein Entscheiden –
 * Aktionen bleiben Sache der Tool-UI über Tool-Rechte).
 */
export function canSeeDetail(identity, tool, item) {
    if (!identity || !item) return false;
    const t = norm(tool);
    const roles = Array.isArray(identity.roles) ? identity.roles.map(norm) : [];
    if (!roles.length) return false;
    const email = norm(identity.user && identity.user.email);
    const entry = detailEntryFor(t, item);
    if (t === 'aufgaben') {
        return !!email && (entry.assigneeEmail === email || entry.ownerEmail === email);
    }
    if (t === 'technik') {
        return roles.includes('it') || (!!email && entry.ownerEmail === email);
    }
    if (t === 'krankmeldungen' && roles.includes('direktion') && !roles.includes('verwaltung')) {
        return false;
    }
    if (t === 'freistellungen' && roles.includes('verwaltung') && !roles.some((r) => ['direktion', 'kv'].includes(r))) {
        return false;
    }
    return canSeeWorkEntry(identity, entry);
}

const STEP_ICON = { done: '✓', current: '●', open: '○' };
const STEP_LABEL = { done: 'erledigt', current: 'aktuell', open: 'offen' };

/** Freundliche Kein-Zugriff-Ansicht ohne Daten (Fremd-Link). */
export function renderNoAccessDetail(opts) {
    const o = opts || {};
    const back = text(o.backHref);
    return (
        '<section class="pk-card pk-noaccess" role="status">' +
        '<h3>Kein Zugriff</h3>' +
        '<p>Dieser Eintrag ist für Ihre Rolle nicht sichtbar. ' +
        'Wenn Sie ihn brauchen, wenden Sie sich an die zuständige Person an Ihrer Schule.</p>' +
        (back
            ? '<p><a class="pk-back" href="' + esc(back) + '">‹ Zurück zur Übersicht</a></p>'
            : '') +
        '</section>'
    );
}

/**
 * Prozessketten-Karte für Detailansichten.
 * @param {object} identity zentrale Identität (oder null = ohne Rechteprüfung,
 *   nur wenn die Tool-UI die Sichtbarkeit bereits geprüft hat)
 * @param {string} tool z. B. 'freistellungen'
 * @param {object} item Rohdaten des Eintrags
 * @param {{backHref?: string, showRealFlow?: boolean}} [opts]
 */
export function renderProcessChain(identity, tool, item, opts) {
    const o = opts || {};
    if (identity && !canSeeDetail(identity, tool, item)) {
        return renderNoAccessDetail(o);
    }
    const chain = buildProcessChain(tool, item);
    const steps = chain.steps
        .map(
            (s) =>
                '<li class="pk-step is-' + s.state + '">' +
                '<span class="pk-step__icon" aria-hidden="true">' + STEP_ICON[s.state] + '</span>' +
                '<span class="pk-step__body"><strong>' + esc(s.label) + '</strong>' +
                '<span class="pk-step__meta">' +
                esc(
                    [STEP_LABEL[s.state], s.role, s.date].filter(Boolean).join(' · ')
                ) +
                '</span></span></li>'
        )
        .join('');
    return (
        '<section class="pk-card" aria-label="Ablauf">' +
        '<div class="pk-head"><h4>So läuft der Prozess</h4>' +
        '<span class="pk-badge">' + esc(chain.statusLabel) + '</span></div>' +
        '<ol class="pk-steps">' + steps + '</ol>' +
        '<p class="pk-next"><strong>Nächster Schritt:</strong> ' + esc(chain.nextAction) +
        (chain.responsible ? ' <span class="pk-responsible">Zuständig: ' + esc(chain.responsible) + '</span>' : '') +
        '</p>' +
        (o.showRealFlow === false
            ? ''
            : '<p class="pk-real"><strong>In der echten Schule:</strong> ' + esc(chain.realFlow) + '</p>') +
        '</section>'
    );
}

/**
 * Identität für Detailansichten: zentrale gecachte Identität, sonst
 * aus der bereits geprüften Tool-Rolle abgeleitet (Demo-Persona).
 * @param {{roles?: string[], email?: string, kvClasses?: string[], studentClass?: string}} [hint]
 */
export function identityForDetail(hint) {
    const cached = getCachedIdentity();
    if (cached && Array.isArray(cached.roles) && cached.roles.length) return cached;
    const h = hint || {};
    const roles = (h.roles || []).map(norm).filter(Boolean);
    if (!roles.length) return null;
    const personRoles = {};
    for (const r of roles) personRoles[r] = true;
    return buildIdentity({
        user: { email: norm(h.email) },
        loggedIn: true,
        personRoles,
        stammdaten: {
            teacher: roles.some((r) => ['lehrer', 'kv'].includes(r)),
            student: roles.includes('schueler'),
            studentClass: text(h.studentClass),
            kvClasses: classList(h.kvClasses)
        }
    });
}

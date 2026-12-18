/**
 * Schulpraxis-Texte für „Was möchten Sie tun?“ (Tool-Karten & Szenario-Einstieg).
 */
import {
    catalogCardDescription,
    catalogToolActionLabel,
    truncateCatalogDescription
} from './dashboard-tool-card.js';
import { specToolDescription } from './dashboard-tool-spec-copy.js';
import { mountDashboardQuickSearch } from './dashboard-quick-search.js';

/** @type {Record<string, string>} */
const TASK_ROW_TOOL_ID_ALIASES = {
    'schueler-sammelgruppe': 'slg-schueler',
    'lehrer-sammelgruppe': 'slg-lehrer',
    'jahrgangsgruppen': 'jahrgang',
    'kursteams': 'kursteams',
    'datenhygiene': 'datenhygiene',
    'verwaltung': 'verwaltung'
};

/** @param {string} href */
export function normalizeToolHref(href) {
    return String(href || '')
        .split('?')[0]
        .split('#')[0]
        .replace(/^\.\//, '')
        .trim()
        .toLowerCase();
}

/** @type {Record<string, { title: string, desc: string }>} */
export const TOOL_PRACTICE_COPY = {
    'tools/playbook-daten-import-verknuepfen.html': {
        title: 'Erste Einrichtung (Blaupause)',
        desc: 'Geführt: Profil, SharePoint-Seite, Datenquelle, Import, Gruppenprüfung und Sicherung'
    },
    'tools/stammdaten-quelle-waehlen.html': {
        title: 'Datenquelle wählen',
        desc: 'Datei, Bildungsportal oder anderes Format festlegen'
    },
    'dashboard-werkzeug-zugriff.html': {
        title: 'Portal vorbereiten',
        desc: 'Lehrer-Portal gestalten, Apps freigeben und Go-Live'
    },
    'tools/webuntis-stammdaten-import.html': {
        title: 'Stammdaten aus WebUntis',
        desc: 'Export einlesen und in den Stammdaten prüfen'
    },
    'tools/bildungsportal-stammdaten.html': {
        title: 'Bildungsportal',
        desc: 'Demo-Import; Live nach BMB-Freigabe'
    },
    'tools/schueler-sammelgruppe.html': {
        title: 'Alle Schüler:innen in M365',
        desc: 'Sammelgruppe pflegen und mit Microsoft abgleichen'
    },
    'tools/lehrer-sammelgruppe.html': {
        title: 'Alle Lehrkräfte in M365',
        desc: 'Lehrkräfte-Sammelgruppe verwalten und synchronisieren'
    },
    'tools/schueler-lehrer-gruppen.html': {
        title: 'Schüler- und Lehrkräfte-Sammelgruppen',
        desc: 'Sammelgruppen pflegen und mit Microsoft abgleichen'
    },

    'tools/verwaltung.html': {
        title: 'Verwaltung (Personal)',
        desc: 'Sammelgruppe für Sekretariat und Verwaltungspersonal in Microsoft 365 matchen und synchronisieren'
    },
    'tools/klassenvorstaende.html': {
        title: 'Klassenvorstände',
        desc: 'Sammelgruppe aller Klassenvorstände matchen und abgleichen'
    },
    'tenant.html?m365=kv#klassen': {
        title: 'Klassenvorstände',
        desc: 'Sammelgruppe in den Stammdaten › Klassen verwalten'
    },
    'tools/klassenchats.html': {
        title: 'KlassenChats',
        desc: 'Gruppenchats oder private Kanäle im Lehrerteam'
    },
    'tools/arge-fachgruppen.html': {
        title: 'Fächer und Fachgruppen',
        desc: 'ARGE-Teams zu Fächern verknüpfen'
    },
    'tools/datenhygiene.html': {
        title: 'Datenhygiene',
        desc: 'Stammlisten mit Microsoft 365 abgleichen – Konsistent oder Abweichung'
    },
    'tools/weitere-teams-gruppen.html': {
        title: 'Weitere Teams & Gruppen',
        desc: 'Sonderfälle und zusätzliche Gruppen anlegen'
    },
    'tools/jahrgangsgruppen.html': {
        title: 'Klassengruppen',
        desc: 'Klassen mit M365-Teams verknüpfen'
    },
    'tools/kursteams.html': {
        title: 'Unterrichtsteams',
        desc: 'Teams aus dem Stundenplan anlegen'
    },
    'tenant.html#unterrichtsteams': {
        title: 'Unterrichtsteams-Katalog',
        desc: 'Belegung in den Stammdaten filtern, verknüpfen und pflegen'
    },
    'tools/unterrichtsteams-katalog.html': {
        title: 'Unterrichtsteams-Katalog',
        desc: 'Alle Teams ansehen und nachziehen'
    },
    'tools/webuntis-sync-monitor.html': {
        title: 'Stundenplan-Abgleich',
        desc: 'WebUntis-Sync prüfen und überwachen'
    },
    'tools/klassen-merge.html': {
        title: 'Klassen zusammenlegen',
        desc: 'Zwei Klassen in einer Gruppe zusammenführen'
    },
    'tools/onenote-verteilung.html': {
        title: 'OneNote-Inhalte verteilen',
        desc: 'Inhalte an Klassen-Notebooks ausrollen'
    },
    'tools/personen-verwaltung.html': {
        title: 'Personen verwalten',
        desc: 'Konten suchen, anlegen und Lizenzen prüfen'
    },
    'tools/gaeste-verwalten.html': {
        title: 'Gäste verwalten',
        desc: 'Externe Zugänge prüfen und einladen'
    },
    'tools/lizenzverwaltung.html': {
        title: 'Lizenzen zuweisen',
        desc: 'Microsoft-Lizenzen für Personen verwalten'
    },
    'tools/namenskonvention-audit.html': {
        title: 'Einheitliche Benennung',
        desc: 'Anzeigenamen und Kürzel prüfen'
    },
    'tools/schueler-lifecycle.html': {
        title: 'Schüler-Lifecycle',
        desc: 'Zu- und Abgänge zu den Schüler-Stammdaten orchestrieren'
    },
    'tools/playbook-schuljahresstart.html': {
        title: 'Playbook Schuljahresstart',
        desc: 'Checkliste für den Wechsel ins neue Jahr'
    },
    'tools/organisations-assistent.html': {
        title: 'Schuljahr-Assistent',
        desc: 'Jahreswechsel strukturiert vorbereiten'
    },
    'tools/klassen-umbenennen.html': {
        title: 'Klassen umbenennen',
        desc: 'Anzeigenamen für das neue Schuljahr anpassen'
    },
    'tools/cleanup-playbook.html': {
        title: 'Aufräumen zum Schuljahr',
        desc: 'Alte Gruppen und Teams geordnet abschließen'
    },
    'tenant.html#spo-lists': {
        title: 'Listen-Website',
        desc: 'SharePoint-Website und Listennamen für Stammdaten-Listen festlegen'
    },
    'tenant.html#spo-planer': {
        title: 'Planer & Apps',
        desc: 'Primär-Site und Postfächer für die Schul-Tools'
    },
    'tenant.html#spo-hub': {
        title: 'Hub-Website',
        desc: 'Adresse der öffentlichen Schul-Intranet-Website'
    },
    'tenant.html#spo-it': {
        title: 'Sicherungsbibliothek',
        desc: 'IT-Backup der Stammdaten in SharePoint'
    },
    'tools/sharepoint-intranet-hub.html': {
        title: 'Schul-Intranet',
        desc: 'Hub und Startseite für die Schule einrichten'
    },
    'tools/schularbeiten-planer.html': {
        title: 'Schularbeiten-Termine',
        desc: 'Prüfungstermine planen und veröffentlichen'
    },
    'tools/freistellung-planer.html': {
        title: 'Freistellungsanträge',
        desc: 'Anträge und Genehmigungen organisieren'
    },
    'tools/playbook-intranet.html': {
        title: 'Playbook Intranet',
        desc: 'Intranet Schritt für Schritt einrichten'
    },
    'tools/schulaktivitaeten-planer.html': {
        title: 'Schulaktivitäten',
        desc: 'Veranstaltungen und Termine koordinieren'
    },
    'tools/projektwochen.html': {
        title: 'Projektwochen',
        desc: 'Projektphasen und Teams planen'
    },
    'tools/sharepoint-liste-stammdaten.html': {
        title: 'Stammdaten-Listen',
        desc: 'Lehrkräfte, Schülerinnen, Fächer und Klassen als SharePoint-Listen abgleichen'
    },
    'tools/leere-gruppen-report.html': {
        title: 'Leere Gruppen prüfen',
        desc: 'Gruppen ohne Besitzer oder Mitglieder finden'
    },
    'tools/teams-archiv.html': {
        title: 'Teams archivieren',
        desc: 'Alte Teams gesammelt archivieren'
    },
    'tools/schulstruktur-sync.html': {
        title: 'Alle Gruppen',
        desc: 'Gesamtüberblick über Teams und Gruppen'
    },
    'tools/datenlandkarte.html': {
        title: 'Datenlandkarte',
        desc: 'Wo welche Daten liegen – auf einen Blick'
    },
    'tools/stammdaten-backup-abgleich.html': {
        title: 'Backup-Abgleich',
        desc: 'Stammdaten mit IT-Sicherung vergleichen'
    },
    'tenant.html': {
        title: 'Stammdaten',
        desc: 'Stammdaten, Klassen und Verknüpfungen zentral pflegen'
    }
};

/** Spezialfälle mit Query-Parametern */
const TOOL_PRACTICE_COPY_QUERY = {
    'tools/schueler-lehrer-gruppen.html?kind=schueler': {
        title: 'Alle Schüler:innen in M365',
        desc: 'Sammelgruppe pflegen und mit Microsoft abgleichen'
    },
    'tools/schueler-lehrer-gruppen.html?kind=lehrer': {
        title: 'Alle Lehrkräfte in M365',
        desc: 'Lehrkräfte-Sammelgruppe verwalten und synchronisieren'
    },
    'tools/verwaltung.html?kind=schulleitung': {
        title: 'Schulleitung',
        desc: 'Direktion-Sammelgruppe in Microsoft 365 matchen und synchronisieren'
    },
    'tools/verwaltung.html?kind=verwaltung': {
        title: 'Verwaltung (Personal)',
        desc: 'Sekretariat und Verwaltungspersonal getrennt von der Direktion abgleichen'
    },

    'tools/kursteams.html?mode=single': {
        title: 'Einzelne Teams nachziehen',
        desc: 'Ein Unterrichtsteam manuell anlegen oder reparieren'
    },
    'tools/personen-verwaltung.html?create=1': {
        title: 'Konto anlegen',
        desc: 'Neues Konto für Lehrkraft oder Schüler:in erstellen'
    },
    'tools/leere-gruppen-report.html?problem=no-owners': {
        title: 'Gruppen ohne Besitzer',
        desc: 'Verwaiste Gruppen finden und zuweisen'
    }
};

/** @param {string} href */
export function lookupToolCopy(href) {
    const raw = String(href || '').trim();
    const withQuery = raw.replace(/^\.\//, '').toLowerCase();
    if (TOOL_PRACTICE_COPY_QUERY[withQuery]) return TOOL_PRACTICE_COPY_QUERY[withQuery];
    const base = normalizeToolHref(raw);
    return TOOL_PRACTICE_COPY[base] || null;
}

/**
 * @param {HTMLElement} row
 */
export function taskRowToolId(row) {
    if (!row || !row.getAttribute) return '';
    const hygieneId = String(row.getAttribute('data-dash-hygiene-id') || '').trim();
    if (hygieneId) return hygieneId;
    const href = row.getAttribute('href') || '';
    const slug = normalizeToolHref(href).replace(/^tools\//, '').replace(/\.html$/, '');
    return TASK_ROW_TOOL_ID_ALIASES[slug] || slug;
}

/**
 * @param {string} href
 * @param {string} [toolId]
 * @param {string} [titleFallback]
 */
export function taskRowDescription(href, toolId, titleFallback) {
    const id = String(toolId || '').trim();
    const title = String(titleFallback || '').trim().toLowerCase();
    const usable = (text) => {
        const t = String(text || '').trim();
        // Beschreibung nur einmal: nie den Titel als Beschreibung wiederholen
        // (Setup-Zeilen zeigten z. B. „Maturaanmeldung Setup“ doppelt).
        return t && t.toLowerCase() !== title ? truncateCatalogDescription(t, 100) : '';
    };
    const fromSpec = usable(specToolDescription(id));
    if (fromSpec) return fromSpec;
    const copy = lookupToolCopy(href);
    const fromCopy = usable(copy && copy.desc);
    if (fromCopy) return fromCopy;
    return usable(id ? catalogCardDescription(id, '') : '');
}

/**
 * @param {HTMLElement} label
 */
function plainLabelTitle(label) {
    if (!label) return '';
    const clone = label.cloneNode(true);
    clone.querySelectorAll('.bi, .dash-task-row__open-badge, .context-tip').forEach(function (n) {
        n.remove();
    });
    return stripHygieneNoiseFromTitle(String(clone.textContent || ''));
}

/** Entfernt angehängte Hygiene-Badge-Texte (Akku bei wiederholtem Refresh). */
export function stripHygieneNoiseFromTitle(text) {
    return String(text || '')
        .replace(/(?:⚠\s*)+(?:Abweichung|Offen|Konsistent|Nicht verknüpft|Leere Liste|Abgleich offen)\s*/gi, ' ')
        .replace(/\s+/g, ' ')
        .trim();
}

/**
 * @param {HTMLElement} row
 */
export function plainTaskRowTitle(row) {
    if (!row) return '';
    const titleSpan = row.querySelector('.dash-task-row__title');
    if (titleSpan) {
        const clone = titleSpan.cloneNode(true);
        clone.querySelectorAll('.dash-task-row__open-badge, .context-tip').forEach(function (n) {
            n.remove();
        });
        return stripHygieneNoiseFromTitle(clone.textContent || '');
    }
    return plainLabelTitle(row.querySelector('.dash-task-row__label'));
}

/**
 * @param {HTMLElement} row
 */
function ensureTaskRowBody(row) {
    if (!row) return null;
    let body = row.querySelector('.dash-task-row__body');
    if (body) return body;

    const label = row.querySelector('.dash-task-row__label');
    if (!label) return null;

    body = document.createElement('div');
    body.className = 'dash-task-row__body';

    const head = document.createElement('div');
    head.className = 'dash-task-row__head';

    const icon = label.querySelector('.bi');
    if (icon) head.appendChild(icon);

    let titleSpan = label.querySelector('.dash-task-row__title');
    if (!titleSpan) {
        titleSpan = document.createElement('span');
        titleSpan.className = 'dash-task-row__title';
        titleSpan.textContent = plainLabelTitle(label);
    }
    const openBadge = label.querySelector('.dash-task-row__open-badge');
    if (openBadge) titleSpan.appendChild(openBadge);
    head.appendChild(titleSpan);
    body.appendChild(head);

    let desc = row.querySelector('.dash-task-row__desc');
    if (!desc) {
        desc = document.createElement('span');
        desc.className = 'dash-task-row__desc';
    }
    body.appendChild(desc);

    const deviation = row.querySelector('.dash-task-row__deviation-hint');
    if (deviation) body.appendChild(deviation);

    const foot = document.createElement('div');
    foot.className = 'dash-task-row__foot';

    let status = row.querySelector('.dash-task-row__status');
    if (!status) {
        status = document.createElement('span');
        status.className = 'dash-task-row__status';
    }
    foot.appendChild(status);

    let action = row.querySelector('.dash-task-row__action');
    if (!action) {
        action = document.createElement('span');
        action.className = 'dash-task-row__action';
    }
    foot.appendChild(action);
    body.appendChild(foot);

    row.querySelectorAll('.bi-chevron-right').forEach(function (c) {
        c.remove();
    });
    label.remove();
    row.insertBefore(body, row.firstChild);
    return body;
}

/**
 * @param {HTMLElement} row
 */
function syncTaskRowStatusFromAttrs(row) {
    if (!row) return;
    const hint = String(row.getAttribute('data-hygiene-hint') || '').trim();
    const tone = String(row.getAttribute('data-hygiene-tone') || '').trim();
    const statusEl = row.querySelector('.dash-task-row__status');
    if (!statusEl) return;
    if (!hint) {
        statusEl.textContent = '';
        statusEl.hidden = true;
        statusEl.removeAttribute('data-tone');
        return;
    }
    statusEl.textContent = hint;
    statusEl.hidden = false;
    if (tone) statusEl.setAttribute('data-tone', tone);
    else statusEl.removeAttribute('data-tone');
}

/** @type {Array<{ icon: string, situation: string, taskId: string, href: string, toolLabel: string }>} */
export const DASH_TASK_SCENARIOS = [
    {
        icon: 'bi-person-plus',
        situation: 'Neue Schüler:in aufnehmen',
        taskId: 'dashTaskPersonen',
        href: 'tools/personen-verwaltung.html?create=1',
        toolLabel: 'Konto anlegen'
    },
    {
        icon: 'bi-person-workspace',
        situation: 'Lehrkraft hat keinen Zugang',
        taskId: 'dashTaskPersonen',
        href: 'tools/personen-verwaltung.html?create=1',
        toolLabel: 'Konto anlegen'
    },
    {
        icon: 'bi-calendar2-range',
        situation: 'Neues Schuljahr startet',
        taskId: 'dashTaskSchuljahr',
        href: 'tools/organisations-assistent.html',
        toolLabel: 'Schuljahr-Assistent'
    },
    {
        icon: 'bi-diagram-3',
        situation: 'Teams-Gruppe für Klasse fehlt',
        taskId: 'dashTaskImportVerknuepfen',
        href: 'tenant.html#klassen',
        toolLabel: 'Klassen'
    },
    {
        icon: 'bi-people',
        situation: 'Sammelgruppe stimmt nicht',
        taskId: 'dashTaskImportVerknuepfen',
        href: 'tenant.html?m365=schueler#schueler',
        toolLabel: 'Schüler'
    },
    {
        icon: 'bi-rocket-takeoff',
        situation: 'Unterrichtsteams zum Schuljahr anlegen',
        taskId: 'dashTaskSchuljahr',
        href: 'tools/kursteams.html',
        toolLabel: 'Unterrichtsteams'
    }
];

/**
 * @param {HTMLElement} row
 */
export function applyToolPracticeCopyToRow(row) {
    if (!row || !row.getAttribute) return;
    ensureTaskRowBody(row);

    const href = row.getAttribute('href') || '';
    const copy = lookupToolCopy(href);
    const titleSpan = row.querySelector('.dash-task-row__title');
    const plain = plainTaskRowTitle(row);
    const titleText = copy && copy.title ? copy.title : plain;
    if (titleSpan && titleText) {
        titleSpan.querySelectorAll('.dash-task-row__open-badge').forEach(function (n) {
            n.remove();
        });
        titleSpan.textContent = titleText;
    }

    const toolId = taskRowToolId(row);
    const descEl = row.querySelector('.dash-task-row__desc');
    const factDesc = String(row.getAttribute('data-dash-fact-desc') || '').trim();
    const descText = factDesc || taskRowDescription(href, toolId, titleText || plain);
    if (descEl) {
        if (descText) {
            descEl.textContent = descText;
            descEl.hidden = false;
            descEl.classList.toggle('dash-task-row__desc--metric', !!factDesc);
        } else {
            descEl.textContent = '';
            descEl.hidden = true;
            descEl.classList.remove('dash-task-row__desc--metric');
        }
    }
    row.classList.toggle('dash-task-row--live-metric', !!factDesc);

    const actionEl = row.querySelector('.dash-task-row__action');
    if (actionEl) {
        actionEl.textContent = catalogToolActionLabel(toolId, titleText || plain);
    }

    syncTaskRowStatusFromAttrs(row);
}

/**
 * @param {HTMLElement} row
 */
export function syncToolDeviationHint(row) {
    if (!row) return;
    const tone = row.getAttribute('data-hygiene-tone');
    const isWarn = tone === 'warn' || tone === 'mismatch';
    let hint = row.querySelector('.dash-task-row__deviation-hint');

    row.querySelectorAll('.dash-task-row__open-badge').forEach(function (n) {
        n.remove();
    });

    if (!isWarn) {
        if (hint) hint.remove();
        row.classList.remove('dash-split-tool-card--fixes-deviation');
        return;
    }

    row.classList.add('dash-split-tool-card--fixes-deviation');

    if (!hint) {
        hint = document.createElement('span');
        hint.className = 'dash-task-row__deviation-hint';
        const foot = row.querySelector('.dash-task-row__foot');
        const body = row.querySelector('.dash-task-row__body');
        if (foot && body) {
            body.insertBefore(hint, foot);
        } else {
            const desc = row.querySelector('.dash-task-row__desc');
            if (desc && desc.parentElement) {
                desc.parentElement.insertBefore(hint, desc.nextSibling);
            } else {
                row.appendChild(hint);
            }
        }
    }
    hint.textContent = '→ Behebt aktuelle Abweichung';
}

/** @param {HTMLElement} task */
export function enrichTaskToolRows(task) {
    if (!task) return;
    task.querySelectorAll('.dash-task-row').forEach(function (row) {
        applyToolPracticeCopyToRow(row);
        syncTaskRowStatusFromAttrs(row);
        syncToolDeviationHint(row);
    });
}

export const IT_OVERVIEW_SEARCH_PLACEHOLDER = 'Tool, Bereich oder Einstellung suchen …';

/**
 * @param {HTMLElement} splitRoot
 * @param {{ select: (taskId: string, opts?: object) => void }} api
 */
export function mountTaskScenarioGuide(splitRoot, api) {
    if (!splitRoot) return;

    if (!splitRoot.querySelector('.dash-tasks-split__overview-search')) {
        const search = document.createElement('div');
        search.className = 'dash-tasks-split__overview-search';
        search.setAttribute('role', 'search');
        search.setAttribute('aria-label', 'Werkzeuge suchen');
        search.innerHTML =
            '<label class="dash-tasks-split__overview-search-label" for="dashItOverviewSearch">Werkzeug suchen</label>' +
            '<div class="dashboard-search-wrap">' +
            '<i class="bi bi-search" aria-hidden="true"></i>' +
            '<input type="search" id="dashItOverviewSearch" name="q" autocomplete="off" placeholder="' +
            IT_OVERVIEW_SEARCH_PLACEHOLDER +
            '" />' +
            '</div>';
        splitRoot.insertBefore(search, splitRoot.firstChild);

        const input = search.querySelector('#dashItOverviewSearch');
        if (input) mountDashboardQuickSearch(input);
    }

    if (splitRoot.querySelector('.dash-tasks-split__scenarios')) return;

    const details = document.createElement('details');
    details.className = 'dash-tasks-split__scenarios';
    details.innerHTML =
        '<summary class="dash-tasks-split__scenarios-summary">' +
        '<i class="bi bi-chat-left-text" aria-hidden="true"></i>' +
        '<span>Was ist Ihre Situation?</span>' +
        '<i class="bi bi-chevron-down dash-tasks-split__scenarios-chevron" aria-hidden="true"></i>' +
        '</summary>';

    const list = document.createElement('ul');
    list.className = 'dash-tasks-split__scenarios-list';

    DASH_TASK_SCENARIOS.forEach(function (item) {
        const li = document.createElement('li');
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'dash-tasks-split__scenario-btn';
        btn.innerHTML =
            '<span class="dash-tasks-split__scenario-situation">' +
            '<i class="bi ' +
            item.icon +
            '" aria-hidden="true"></i>' +
            item.situation +
            '</span>' +
            '<span class="dash-tasks-split__scenario-arrow" aria-hidden="true">→</span>' +
            '<span class="dash-tasks-split__scenario-tool">' +
            item.toolLabel +
            '</span>';
        btn.addEventListener('click', function () {
            if (api && typeof api.select === 'function') {
                api.select(item.taskId, { pulse: true });
            }
            window.setTimeout(function () {
                const panel = document.getElementById(item.taskId);
                if (!panel) return;
                const want = item.href.toLowerCase();
                const target = Array.from(panel.querySelectorAll('a.dash-task-row')).find(function (a) {
                    const h = String(a.getAttribute('href') || '').toLowerCase();
                    return h === want;
                });
                if (!target) return;
                try {
                    target.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
                } catch {
                    /* ignore */
                }
                target.classList.add('dash-task--pulse');
                window.setTimeout(function () {
                    target.classList.remove('dash-task--pulse');
                }, 1200);
            }, 80);
            details.open = false;
        });
        li.appendChild(btn);
        list.appendChild(li);
    });

    details.appendChild(list);
    splitRoot.insertBefore(details, splitRoot.firstChild);
}

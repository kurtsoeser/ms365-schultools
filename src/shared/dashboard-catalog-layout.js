/**
 * Werkzeugkatalog (index.html): Tab-Labels, Sidebar und Platzierung nach Cluster.
 */
import {
    DASHBOARD_CLUSTER_META,
    DASHBOARD_CLUSTER_ORDER,
    DASHBOARD_TOOL_CLUSTER
} from './dashboard-audience-catalog.js';
import { enhanceCatalogToolCards } from './dashboard-tool-card.js';

/** Panel-IDs in der Sidebar (entspricht dash-panel-* im DOM). */
export const DASHBOARD_CATALOG_TAB_IDS = [
    'personen',
    'schuljahr',
    'intranet',
    'schulapps',
    'kommunikation',
    'automationen'
];

/** @type {Record<string, string>} */
export const TAB_LABEL_BY_PANEL = {
    gruppen: 'Schuljahresstart',
    unterricht: 'Schuljahresstart',
    personen: 'Personen & Gäste',
    schuljahr: 'Schuljahresstart',
    intranet: 'Intranet und SharePoint',
    schulapps: 'Schul-Apps',
    kommunikation: 'Aufräumen & Audit',
    automationen: 'Automatisieren'
};

/** @type {Record<string, string>} */
export const TAB_ICON_BY_PANEL = {
    gruppen: 'bi-rocket-takeoff',
    unterricht: 'bi-rocket-takeoff',
    personen: 'bi-person-badge',
    schuljahr: 'bi-rocket-takeoff',
    intranet: 'bi-house-door',
    schulapps: 'bi-window-stack',
    kommunikation: 'bi-broom',
    automationen: 'bi-lightning-charge'
};

/** Cluster-ID → Panel-ID (Tab-Inhalt). */
function panelIdForCluster(clusterId) {
    const meta = DASHBOARD_CLUSTER_META[clusterId];
    return (meta && meta.panel) || clusterId;
}

/**
 * @param {string} tab
 */
export function normalizeDashboardCatalogTab(tab) {
    const t = String(tab || '').trim();
    if (t === 'regeln' || t === 'uebersicht') return 'kommunikation';
    if (t === 'website') return 'intranet';
    if (t === 'sonstiges') return 'schulapps';
    if (t === 'unterricht' || t === 'gruppen' || t === 'mitgliedschaften') return 'schuljahr';
    if (DASHBOARD_CATALOG_TAB_IDS.includes(t)) return t;
    return 'schuljahr';
}

/**
 * @param {HTMLElement} catalog
 */
/**
 * @param {HTMLElement} catalog
 */
export function ensureIntranetKommunikationSection(catalog) {
    const panel = catalog.querySelector('#dash-panel-intranet');
    if (!panel || panel.querySelector('[data-cluster-grid="kommunikation"]')) return;
    const cluster = panel.querySelector('.dashboard-cluster');
    if (!cluster) return;
    const h4 = document.createElement('h4');
    h4.className = 'dashboard-cluster-subhead';
    h4.innerHTML = '<i class="bi bi-envelope" aria-hidden="true"></i>Kommunikation';
    const lead = document.createElement('p');
    lead.className = 'dashboard-cluster-sublead';
    lead.textContent = 'Postfächer, Verteiler und Elternkommunikation.';
    const grid = document.createElement('div');
    grid.className = 'grid';
    grid.setAttribute('data-cluster-grid', 'kommunikation');
    grid.setAttribute('role', 'list');
    grid.setAttribute('aria-label', 'Kommunikation');
    cluster.appendChild(h4);
    cluster.appendChild(lead);
    cluster.appendChild(grid);
}

function ensureSchuljahrPlanungGrid(catalog) {
    const panel = catalog.querySelector('#dash-panel-schuljahr');
    if (!panel) return null;
    let grid = panel.querySelector('[data-cluster-grid="planung"]');
    if (grid) return grid;
    const orphan = catalog.querySelector('[data-cluster-grid="planung"]');
    const cluster = panel.querySelector('.dashboard-cluster') || panel;
    if (orphan) {
        cluster.appendChild(orphan);
        return orphan;
    }
    grid = document.createElement('div');
    grid.className = 'grid';
    grid.setAttribute('data-cluster-grid', 'planung');
    grid.setAttribute('role', 'list');
    grid.setAttribute('aria-label', 'Schuljahresstart');
    cluster.appendChild(grid);
    return grid;
}

function gridForTool(catalog, toolId, clusterId) {
    const panelId = panelIdForCluster(clusterId);
    const panel = catalog.querySelector('#dash-panel-' + panelId);
    if (!panel) return null;

    if (clusterId === 'planung' || clusterId === 'gruppen' || clusterId === 'unterricht') {
        return ensureSchuljahrPlanungGrid(catalog);
    }

    if (clusterId === 'kommunikation') {
        ensureIntranetKommunikationSection(catalog);
        return panel.querySelector('[data-cluster-grid="kommunikation"]');
    }

    if (clusterId === 'intranet') {
        const card = catalog.querySelector('.choice[data-tool-id="' + toolId + '"]');
        const existing = card ? card.closest('[data-cluster-grid^="intranet"]') : null;
        if (existing && panel.contains(existing)) return existing;
        return panel.querySelector('[data-cluster-grid="intranet"]');
    }

    if (clusterId === 'schulapps') {
        /** @type {Record<string, string>} */
        const gridByTool = {
            'schularbeiten-planer': 'schulapps-planen',
            'schulaktivitaeten-planer': 'schulapps-planen',
            projektwochen: 'schulapps-planen',
            'srdp-anmeldung': 'schulapps',
            'sharepoint-liste-srdp': 'schulapps',
            'srdp-mail-setup': 'schulapps',
            'playbook-srdp': 'schulapps',
            'freistellung-planer': 'schulapps-freistellungen',
            'lehrer-freistellung-planer': 'schulapps-freistellungen',
            einsammler: 'schulapps-eltern',
            elternbrief: 'schulapps-eltern',
            krankmeldung: 'schulapps-eltern',
            'schueler-stammdaten-portal': 'schulapps-organisation',
            'wahlfach-zuteilung': 'schulapps-organisation',
            'kollegium-umfragen': 'schulapps-organisation',
            ausgaben: 'schulapps-organisation',
            'termine-hub': 'schulapps-planen',
            aufgaben: 'schulapps-organisation',
            'technik-meldungen': 'schulapps-organisation',
            raumplan: 'schulapps-organisation'
        };
        const gridKey = gridByTool[toolId] || 'schulapps';
        const card = catalog.querySelector('.choice[data-tool-id="' + toolId + '"]');
        const existing = card ? card.closest('[data-cluster-grid^="schulapps"]') : null;
        if (existing && panel.contains(existing)) return existing;
        return panel.querySelector('[data-cluster-grid="' + gridKey + '"]');
    }

    let grid = panel.querySelector('[data-cluster-grid="' + clusterId + '"]');
    if (!grid) grid = panel.querySelector('[data-cluster-grid]');
    return grid;
}

/**
 * @param {HTMLElement} catalog
 */
export function relocateCatalogTools(catalog) {
    const cards = Array.from(catalog.querySelectorAll('.choice[data-tool-id]'));
    for (const card of cards) {
        const toolId = String(card.getAttribute('data-tool-id') || '').trim();
        if (!toolId) continue;
        const clusterId = DASHBOARD_TOOL_CLUSTER[toolId] || 'hygiene';
        const grid = gridForTool(catalog, toolId, clusterId);
        if (grid && card.parentElement !== grid) {
            grid.appendChild(card);
        }
        card.setAttribute('data-cluster', clusterId);
    }
}

/**
 * @param {HTMLElement} catalog
 */
export function applyCatalogTabLabels(catalog) {
    ['unterricht', 'gruppen'].forEach(function (legacyTab) {
        const legacyBtn = catalog.querySelector('[data-dashboard-tab="' + legacyTab + '"]');
        if (legacyBtn) {
            legacyBtn.hidden = true;
            legacyBtn.setAttribute('aria-hidden', 'true');
            legacyBtn.tabIndex = -1;
        }
        const legacyPanel = catalog.querySelector('#dash-panel-' + legacyTab);
        if (legacyPanel) {
            legacyPanel.hidden = true;
            legacyPanel.setAttribute('aria-hidden', 'true');
        }
    });
    ensureSchuljahrPlanungGrid(catalog);

    DASHBOARD_CATALOG_TAB_IDS.forEach(function (panelId) {
        const btn = catalog.querySelector('[data-dashboard-tab="' + panelId + '"]');
        if (!btn) return;
        btn.hidden = false;
        btn.removeAttribute('aria-hidden');
        let icon = TAB_ICON_BY_PANEL[panelId] || 'bi-grid';
        let label = TAB_LABEL_BY_PANEL[panelId] || panelId;
        if (panelId === 'schulapps') {
            const itMode =
                document.documentElement.hasAttribute('data-dash-it-shell') ||
                document.body.classList.contains('it-workspace-shell');
            if (itMode) {
                icon = 'bi-sliders2-vertical';
                label = 'Schul-Tools Setup';
            }
        }
        btn.innerHTML = '<i class="bi ' + icon + '" aria-hidden="true"></i>' + label;
    });

    const itMode =
        document.documentElement.hasAttribute('data-dash-it-shell') ||
        document.body.classList.contains('it-workspace-shell');
    const panel = catalog.querySelector('#dash-panel-schulapps');
    if (!panel) return;
    const cluster = panel.querySelector('#dash-cluster-schulapps');
    if (itMode && cluster) {
        cluster.innerHTML = '<i class="bi bi-sliders2-vertical" aria-hidden="true"></i>Schul-Tools Setup';
        const lead = cluster.parentElement && cluster.parentElement.querySelector(':scope > p');
        if (lead) lead.textContent = 'Listen, Automationen, Berechtigungen, App-Setup und Playbooks für die Schul-Apps.';
        panel.querySelectorAll('.dashboard-cluster-subhead').forEach(function (subhead) {
            if (/Einrichten/i.test(subhead.textContent || '')) {
                subhead.innerHTML = '<i class="bi bi-wrench" aria-hidden="true"></i>Schul-Tools Setup';
            }
        });
    }
}

/**
 * @param {HTMLElement} catalog
 */
export function removeLegacyUebersichtCatalogTab(catalog) {
    const tabBtn = catalog.querySelector('[data-dashboard-tab="uebersicht"]');
    if (tabBtn) tabBtn.remove();
    const panel = catalog.querySelector('#dash-panel-uebersicht');
    if (panel) panel.remove();
}

/**
 * @param {HTMLElement} catalog
 */
/** @type {Record<string, { title: string, description: string }>} */
const MINIMAL_CATALOG_CARD_COPY = {
    'pa-termine-sync': {
        title: 'Termine',
        description: 'Schultermine zwischen SharePoint-Listen und Outlook-Kalendern synchronisieren – in Entwicklung.'
    },
    'pa-schularbeiten-mail': {
        title: 'SA Mail',
        description: 'Automatische E-Mail-Benachrichtigung bei Schularbeitsterminen – in Entwicklung.'
    },
    'pa-projektwochen-mail': {
        title: 'PW Mail',
        description: 'Status-E-Mails für Projektwochen-Anmeldungen – in Entwicklung.'
    },
    'pa-antraege': {
        title: 'Anträge',
        description: 'Microsoft-Forms-Anträge automatisch weiterverarbeiten – in Entwicklung.'
    },
    'pa-seminar': {
        title: 'Seminar',
        description: 'Fortbildungs- und Seminar-Anmeldungen per Flow – in Entwicklung.'
    }
};

/**
 * @param {HTMLElement} catalog
 */
export function enrichMinimalCatalogCards(catalog) {
    if (!catalog) return;
    catalog.querySelectorAll('.choice[data-tool-id]').forEach(function (card) {
        if (card.querySelector('h2, .card-title')) return;
        const toolId = String(card.getAttribute('data-tool-id') || '').trim();
        const link = card.querySelector('a[href]');
        if (!link) return;
        const copy = MINIMAL_CATALOG_CARD_COPY[toolId];
        const title = (copy && copy.title) || String(link.textContent || toolId).trim();
        const description =
            (copy && copy.description) ||
            'Geplantes Werkzeug – Inhalt folgt in einer der nächsten Versionen.';
        const href = link.getAttribute('href') || '#';
        card.classList.add('tool-card--coming-soon');
        card.setAttribute('aria-label', title);
        card.innerHTML =
            '<h2><i class="bi bi-hourglass-split" aria-hidden="true"></i>' +
            title +
            '</h2>' +
            '<p>' +
            description +
            '</p>' +
            '<span class="card-coming-soon-badge">In Entwicklung</span>' +
            '<a class="btn" href="' +
            href +
            '" tabindex="-1" aria-hidden="true" hidden>Öffnen</a>';
    });
}

export function initDashboardCatalogLayout(catalog) {
    if (!catalog) return;
    ensureIntranetKommunikationSection(catalog);
    relocateCatalogTools(catalog);
    enrichMinimalCatalogCards(catalog);
    enhanceCatalogToolCards(catalog);
    applyCatalogTabLabels(catalog);
    removeLegacyUebersichtCatalogTab(catalog);
}

export { DASHBOARD_CLUSTER_ORDER };

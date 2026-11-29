// Guard zuerst: setzt window.ms365AssertModules, bevor abhängige Module prüfen.
import '../../shared/ms365-module-guard.js';
import {
    readSpreadsheetFile
} from '../../shared/tenant-settings-ui-utils-spreadsheet.js';
import '../../shared/schul-organigramm-stammdaten-sync.js';
import './kursteam-utils.js';
import './kursteam-step-nav.js';
import './kursteam-team-names.js';
import './kursteam-filter-logic.js';
import './kursteam-subject-filter-logic.js';
import './kursteam-subject-filter-ui.js';
import './kursteam-manual-view-logic.js';
import './kursteam-data-tables-ui.js';
import './kursteam-teams-sort-logic.js';
import './kursteam-teams-filter-logic.js';
import './kursteam-team-build.js';
import './kursteam-team-name-builder-ui.js';
import './kursteam-teams-table-ui.js';
import './kursteam-teams-actions.js';
import './kursteam-ui.js';
import './kursteam-storage.js';
import './kursteam-unterrichtsbelegung.js';
import './kursteam-import.js';
import './kursteam-teacher-match-logic.js';
import './kursteam-teacher-mapping.js';
import './kursteam-single.js';
import './kursteam-members.js';
import './kursteam-steps-export.js';
import './kursteam-graph.js';
import './kursteam-graph-import.js';
import './kursteam-backend.js';

const ns = (window.ms365Kursteam = window.ms365Kursteam || {});
window.ms365ReadKursteamSpreadsheetFile = readSpreadsheetFile;

const KUI = window.ms365KursteamTeamNameBuilderUI;
const KSub = window.ms365KursteamSubjectFilterUI;
const KActions = window.ms365KursteamTeamsActions;
window.ms365AssertModules(
    {
        teamNames: window.ms365KursteamTeamNames,
        KUI,
        KSub,
        KActions,
        teamsFilter: window.ms365KursteamTeamsFilterLogic
    },
    'kursteam-teams.js'
);

KUI.mount(ns);
KSub.mount(ns);
KActions.mount(ns);

if (typeof ns.updateUnterrichtsbelegungHint === 'function') {
    queueMicrotask(() => ns.updateUnterrichtsbelegungHint());
}

window.startKursteamFromWebuntis = ns.startKursteamFromWebuntis;
window.startKursteamManual = ns.startKursteamManual;
window.addManualDataRow = ns.addManualDataRow;
window.addManualDataRowInline = ns.addManualDataRowInline;
window.applyFilters = ns.applyFilters;
window.resetFilters = ns.resetFilters;
window.generateTeamNames = ns.generateTeamNames;
window.addManualKursteamTeam = ns.addManualKursteamTeam;
window.startKursteamSingleTeam = ns.startKursteamSingleTeam;
window.cancelKursteamSingleTeam = ns.cancelKursteamSingleTeam;
window.commitSingleTeamAndGoCreate = ns.commitSingleTeamAndGoCreate;
window.addSingleTeamRow = ns.addSingleTeamRow;

if (typeof ns.refreshSubjectFilterUI === 'function') ns.refreshSubjectFilterUI();
if (typeof ns.renderTeamNameBuilder === 'function') ns.renderTeamNameBuilder();

// Nach Storage/Step-Init: Deep-Link vom Dashboard (?mode=single), sonst Bulk-Name-Config
if (typeof ns.bootSingleTeamModeFromQuery === 'function') {
    queueMicrotask(() => {
        const started =
            typeof ns.bootSingleTeamModeFromQuery === 'function' && ns.bootSingleTeamModeFromQuery();
        if (!started && typeof ns.mountNameConfigForMode === 'function') {
            ns.mountNameConfigForMode('bulk');
        }
    });
} else if (typeof ns.mountNameConfigForMode === 'function') {
    ns.mountNameConfigForMode('bulk');
}
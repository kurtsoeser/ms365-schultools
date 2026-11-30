/**
 * Ready-Checks für Erste Einrichtung · Blaupause (Wave 2).
 */
import { tenantCountsFromSettings } from './playbook-schuljahresstart-gates.js';

/**
 * @param {Record<string, unknown>|null|undefined} settings
 */
export function blaupauseCountsFromSettings(settings) {
    const base = tenantCountsFromSettings(settings);
    const s = settings && typeof settings === 'object' ? settings : {};
    let setup = {};
    let yearBucket = {};
    try {
        if (
            window.ms365AppDataV2 &&
            typeof window.ms365AppDataV2.getSetup === 'function'
        ) {
            setup = window.ms365AppDataV2.getSetup() || {};
        }
        if (
            window.ms365AppDataV2 &&
            typeof window.ms365AppDataV2.getContainer === 'function'
        ) {
            const container = window.ms365AppDataV2.getContainer() || {};
            const years = container.years && typeof container.years === 'object'
                ? container.years
                : {};
            const current = String(years.current || '').trim();
            const byLabel = years.byLabel && typeof years.byLabel === 'object'
                ? years.byLabel
                : {};
            yearBucket = current && byLabel[current] && typeof byLabel[current] === 'object'
                ? byLabel[current]
                : {};
        }
    } catch {
        setup = {};
        yearBucket = {};
    }
    const planerDefaultSiteUrl = String(
        setup.planerDefaultSiteUrl ||
            s.planerDefaultSiteUrl ||
            s.tenantPlanerDefaultSiteUrl ||
            ''
    ).trim();
    const intranetSiteUrl = String(
        setup.intranetSiteUrl ||
            s.intranetSiteUrl ||
            s.tenantIntranetSiteUrl ||
            ''
    ).trim();
    const itLib =
        (setup.stammdatenItLibrary && typeof setup.stammdatenItLibrary === 'object'
            ? setup.stammdatenItLibrary
            : null) ||
        (s.stammdatenItLibrary && typeof s.stammdatenItLibrary === 'object'
            ? s.stammdatenItLibrary
            : null);
    let emailPattern = '';
    let sourceChosen = '';
    let syncMeta = {};
    let verifiedSharePoint = false;
    let verifiedImport = false;
    let verifiedLists = false;
    let explicitCheck = false;
    let profileVerified = false;
    let backupVerified = false;
    let actionLog = Array.isArray(setup.actionLog) ? setup.actionLog : [];
    try {
        emailPattern =
            String(localStorage.getItem('ms365-tenant-school-email-pattern-v1') || '').trim() ||
            String(localStorage.getItem('ms365-tenant-teachers-email-pattern-v1') || '').trim();
        sourceChosen = String(localStorage.getItem('ms365-onboarding-source-v1') || '').trim();
        verifiedSharePoint =
            String(localStorage.getItem('ms365-onboarding-sharepoint-verified-v1') || '') === '1';
        verifiedImport =
            String(localStorage.getItem('ms365-onboarding-import-verified-v1') || '') === '1';
        verifiedLists =
            String(localStorage.getItem('ms365-onboarding-lists-verified-v1') || '') === '1';
        explicitCheck =
            String(localStorage.getItem('ms365-onboarding-check-verified-v1') || '') === '1';
        profileVerified =
            String(localStorage.getItem('ms365-onboarding-profile-verified-v1') || '') === '1';
        backupVerified =
            String(localStorage.getItem('ms365-onboarding-backup-verified-v1') || '') === '1';
        try {
            syncMeta = JSON.parse(localStorage.getItem('ms365-stammdaten-spo-sync-v1') || '{}') || {};
        } catch {
            syncMeta = {};
        }
    } catch {
        emailPattern = '';
        sourceChosen = '';
        syncMeta = {};
        verifiedImport = false;
        verifiedLists = false;
        explicitCheck = false;
    }
    const matched = setup.matched && typeof setup.matched === 'object' ? setup.matched : {};
    const classGroupMap =
        setup.classGroupMatchByKey && typeof setup.classGroupMatchByKey === 'object'
            ? setup.classGroupMatchByKey
            : {};
    let core = {};
    try {
        core =
            typeof window !== 'undefined' &&
            window.ms365AppDataV2 &&
            typeof window.ms365AppDataV2.getContainer === 'function'
                ? (window.ms365AppDataV2.getContainer() || {}).core || {}
                : {};
    } catch {
        core = {};
    }
    const classTeams = Array.isArray(core.classTeams) ? core.classTeams : [];
    let classLinks = 0;
    Object.values(classGroupMap).forEach(function (entry) {
        if (entry && String(entry.groupId || '').trim()) classLinks += 1;
    });
    classTeams.forEach(function (team) {
        if (team && String(team.graphGroupId || team.groupId || '').trim()) classLinks += 1;
    });
    const guardians = Array.isArray(yearBucket.guardians) ? yearBucket.guardians : [];
    const sisImportHistory = Array.isArray(setup.sisImportHistory)
        ? setup.sisImportHistory
        : [];
    const intranetListTitles =
        setup.intranetListTitles && typeof setup.intranetListTitles === 'object'
            ? setup.intranetListTitles
            : {};
    const listEvidence =
        !!Object.values(intranetListTitles).some(function (title) {
            return !!String(title || '').trim();
        }) ||
        actionLog.some(function (entry) {
            return /sharepoint|list|liste/i.test(
                [
                    entry && entry.tool,
                    entry && entry.action,
                    entry && entry.summary
                ].join(' ')
            );
        });
    const backupExportAt =
        String(localStorage.getItem('ms365-last-backup-export-at') || '').trim() ||
        String(syncMeta.at || syncMeta.uploadedAt || syncMeta.remoteExportedAt || '').trim();
    const explicitSource = String(
        s.sourceChosen ||
            s.onboardingSource ||
            sourceChosen ||
            ''
    ).trim();
    const explicitVerifiedSharePoint = !!(
        s.verifiedSharePoint === true ||
            s.onboardingSharepointVerified === true ||
            verifiedSharePoint
    );
    const explicitListEvidence = !!(
        s.listEvidence === true ||
            s.onboardingListsVerified === true
    );
    const explicitBackupExportAt = String(
        s.backupExportAt ||
            s.onboardingBackupExportAt ||
            backupExportAt ||
            ''
    ).trim();
    if (
        actionLog.some(function (entry) {
            const text = [
                entry && entry.tool,
                entry && entry.action,
                entry && entry.summary
            ].join(' ').toLowerCase();
            return /create-site|verify.*site|planer.*site/.test(text);
        })
    ) {
        verifiedSharePoint = true;
    }
    if (
        actionLog.some(function (entry) {
            const text = [
                entry && entry.tool,
                entry && entry.action,
                entry && entry.summary
            ].join(' ').toLowerCase();
            return /webuntis|sokrates|sis-import|m365-import|apply.*import/.test(text);
        })
    ) {
        verifiedImport = true;
    }
    if (
        actionLog.some(function (entry) {
            const text = [
                entry && entry.tool,
                entry && entry.action,
                entry && entry.summary
            ].join(' ').toLowerCase();
            return /sync-.*-list|create-.*-list|create-selected-lists|tenantintranet/.test(text);
        })
    ) {
        verifiedLists = true;
    }
    const itLibrarySiteUrl = String(
        s.itLibrarySiteUrl ||
            s.tenantItLibrarySiteUrl ||
            (itLib && (itLib.siteUrl || itLib.webUrl || itLib.url)) ||
            ''
    ).trim();
    return {
        ...base,
        planerDefaultSiteUrl,
        intranetSiteUrl,
        itLibrarySiteUrl,
        emailPattern,
        sourceChosen: explicitSource,
        sisImportHistory: sisImportHistory.length,
        guardians: guardians.length,
        matchedSchueler: String(matched.schuelerGroupId || '').trim(),
        matchedLehrer: String(matched.lehrerGroupId || '').trim(),
        classLinks,
        listEvidence: listEvidence || explicitListEvidence,
        backupExportAt: explicitBackupExportAt,
        verifiedSharePoint: explicitVerifiedSharePoint,
        verifiedImport,
        verifiedLists,
        explicitCheck,
        profileVerified,
        backupVerified
    };
}

function hasHttpUrl(url) {
    return /^https?:\/\//i.test(String(url || '').trim());
}

/**
 * @param {ReturnType<typeof blaupauseCountsFromSettings>} counts
 * @returns {Record<string, { status: string, message: string }>}
 */
export function evaluateBlaupauseReadyChecks(counts) {
    const c = counts || {};
    const hasSchool = !!(
        String(c.schoolName || '').trim() &&
        String(c.domain || '').trim()
    );
    const hasDomain = !!String(c.domain || '').trim();
    const hasYear = !!String(c.year || '').trim();
    const toolSite =
        hasHttpUrl(c.planerDefaultSiteUrl) || hasHttpUrl(c.intranetSiteUrl);
    const classes = Number(c.classes) || 0;
    const students = Number(c.students) || 0;
    const teachers = Number(c.teachers) || 0;
    const subjects = Number(c.subjects) || 0;
    const hasPeople = students >= 1 || teachers >= 1;
    const hasSourceEvidence =
        /webuntis|sokrates|excel|m365|ms365|other/i.test(String(c.sourceChosen || '').trim());
    const hasImportEvidence =
        c.verifiedImport === true ||
        c.verifiedImport === '1';
    const groupEvidence =
        !!c.matchedSchueler ||
        !!c.matchedLehrer ||
        Number(c.classLinks) > 0;
    const backupEvidence =
        c.backupVerified === true ||
        c.backupVerified === '1' ||
        (hasHttpUrl(c.itLibrarySiteUrl) && !!String(c.backupExportAt || '').trim());

    function syncMetaPresent() {
        try {
            const meta = JSON.parse(localStorage.getItem('ms365-stammdaten-spo-sync-v1') || '{}') || {};
            return !!(
                meta &&
                (
                    meta.at ||
                    meta.uploadedAt ||
                    meta.remoteExportedAt ||
                    meta.dirty === false
                )
            );
        } catch {
            return false;
        }
    }

    /** @type {Record<string, { status: string, message: string }>} */
    const map = {
        profile: c.profileVerified === true && hasSchool && hasDomain && hasYear
            ? { status: 'ok', message: 'Profil, Domain und Schuljahr gesetzt' }
            : {
                  status: 'missing',
                  message: !hasDomain
                      ? 'Schuldomain und Schuljahr im Profil setzen'
                      : !hasYear
                        ? 'Aktives Schuljahr setzen'
                        : 'Schulname oder Domain im Profil setzen'
              },
        sharepoint: toolSite && c.verifiedSharePoint
            ? {
                  status: 'ok',
                  message: hasHttpUrl(c.planerDefaultSiteUrl)
                      ? 'SharePoint-Primär-Site gesetzt und geprüft'
                      : 'SharePoint-Site gesetzt und geprüft'
              }
            : toolSite
              ? {
                    status: 'warn',
                    message: 'Adresse vorhanden – SharePoint-Site mit „Prüfen“ bestätigen'
                }
              : {
                    status: 'missing',
                    message: 'Neue oder bestehende SharePoint-Seite unter Planer & Apps festlegen'
                },
        source: hasSourceEvidence
            ? { status: 'ok', message: 'Datenquelle gewählt und bestätigt' }
            : { status: 'missing', message: 'Empfohlene Datenquelle auswählen' },
        import: hasImportEvidence
            ? { status: 'ok', message: 'Import geprüft und übernommen' }
            : hasPeople || classes >= 1
              ? { status: 'warn', message: 'Stammdaten vorhanden – Importübernahme mit „Status prüfen“ bestätigen' }
              : {
                    status: 'missing',
                    message: 'Noch keine Schüler:innen/Lehrkräfte – Datenquelle und Import auswählen'
                },
        check: c.explicitCheck === true &&
            classes >= 1 &&
            hasPeople &&
            (groupEvidence || subjects >= 1)
            ? { status: 'ok', message: 'Klassen, Personen, Fächer und Gruppenverknüpfungen geprüft' }
            : c.explicitCheck === true
              ? { status: 'warn', message: 'Prüfung gespeichert – Klassen oder Gruppenverknüpfungen fehlen noch' }
              : classes >= 1 && hasPeople
                ? { status: 'warn', message: 'Klassen und Personen vorhanden – Prüfung bestätigen' }
                : {
                      status: 'missing',
                      message: 'Klassen, Personen und Eltern vor Gruppenverknüpfung prüfen'
                  },
        finish: toolSite &&
            c.verifiedLists &&
            (c.backupVerified === true || c.backupVerified === '1')
            ? { status: 'ok', message: 'Primär-Site, Listen und Sicherung bestätigt' }
            : toolSite && backupEvidence
              ? { status: 'warn', message: 'Sicherung vorhanden – Listenprüfung bestätigen' }
            : toolSite && c.verifiedLists
              ? { status: 'warn', message: 'Listen vorhanden – Sicherung oder Browser-Backup bestätigen' }
              : toolSite
                ? { status: 'warn', message: 'Listen prüfen und IT-Sicherung oder Browser-Backup anlegen' }
                : {
                      status: 'missing',
                      message: 'Primär-Site, Listen und Sicherung noch offen'
                  }
    };

    if (toolSite && !hasHttpUrl(c.planerDefaultSiteUrl) && hasHttpUrl(c.intranetSiteUrl)) {
        map.sharepoint = {
            status: 'warn',
            message: 'Nur Intranet-URL – Planer-Primär-Site explizit setzen'
        };
    }

    return map;
}

if (typeof window !== 'undefined') {
    window.ms365BlaupausePlaybook = {
        blaupauseCountsFromSettings,
        evaluateBlaupauseReadyChecks
    };
}

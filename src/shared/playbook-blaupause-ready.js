/**
 * Ready-Checks für Erste Einrichtung · Blaupause (Wave 2).
 */
import { tenantCountsFromSettings } from './playbook-schuljahresstart-gates.js';

function readCanonicalSnapshot(storage) {
    const store = storage || (typeof localStorage !== 'undefined' ? localStorage : null);
    if (!store || typeof store.getItem !== 'function') return { settings: {}, container: {} };
    try {
        const raw = JSON.parse(store.getItem('ms365-schooltool-data-v2') || '{}') || {};
        const core = raw.core && typeof raw.core === 'object' ? raw.core : {};
        const years = raw.years && typeof raw.years === 'object' ? raw.years : {};
        const current = String(years.current || '').trim();
        const byLabel = years.byLabel && typeof years.byLabel === 'object' ? years.byLabel : {};
        const bucket = current && byLabel[current] && typeof byLabel[current] === 'object'
            ? byLabel[current]
            : {};
        return {
            container: raw,
            settings: {
                ...core,
                schoolYear: current,
                classes: Array.isArray(bucket.classes) ? bucket.classes : [],
                students: Array.isArray(bucket.students) ? bucket.students : [],
                teachers: Array.isArray(bucket.teachers)
                    ? bucket.teachers
                    : Array.isArray(core.teachers)
                      ? core.teachers
                      : [],
                subjects: Array.isArray(bucket.subjects)
                    ? bucket.subjects
                    : Array.isArray(core.subjects)
                      ? core.subjects
                      : []
            }
        };
    } catch {
        return { settings: {}, container: {} };
    }
}

/**
 * @param {Record<string, unknown>|null|undefined} settings
 */
export function blaupauseCountsFromSettings(settings) {
    const stored = readCanonicalSnapshot();
    const passed = settings && typeof settings === 'object' ? settings : {};
    const s = {
        ...stored.settings,
        ...passed
    };
    const base = tenantCountsFromSettings(s);
    let setup = {};
    const years = stored.container.years && typeof stored.container.years === 'object'
        ? stored.container.years
        : {};
    const current = String(years.current || '').trim();
    const byLabel = years.byLabel && typeof years.byLabel === 'object' ? years.byLabel : {};
    let yearBucket = current && byLabel[current] && typeof byLabel[current] === 'object'
        ? byLabel[current]
        : {};
    if (stored.container.setup && typeof stored.container.setup === 'object') {
        setup = stored.container.setup;
    }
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
        /* Kanonischer localStorage-Fallback bleibt erhalten. */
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
    let orgConsentVerified = false;
    let orgConsentPortal = false;
    let orgConsentIt = false;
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
        orgConsentPortal = String(localStorage.getItem('ms365-org-consent-portal-v1') || '') === '1';
        orgConsentIt = String(localStorage.getItem('ms365-org-consent-it-v1') || '') === '1';
        orgConsentVerified =
            String(localStorage.getItem('ms365-onboarding-org-consent-verified-v1') || '') === '1' ||
            (orgConsentPortal && orgConsentIt);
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
        orgConsentVerified = false;
        orgConsentPortal = false;
        orgConsentIt = false;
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
            return /webuntis|sokrates|sis-import|m365-import|apply.*import|lehrer aus m365|teachers? from m365|graph.*import/.test(
                text
            );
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
        backupVerified,
        orgConsentVerified,
        orgConsentPortal,
        orgConsentIt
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

    const orgConsentOk =
        c.orgConsentVerified === true ||
        c.orgConsentVerified === '1';
    const orgConsentPortal =
        c.orgConsentPortal === true ||
        c.orgConsentPortal === '1' ||
        orgConsentOk;
    const orgConsentIt =
        c.orgConsentIt === true ||
        c.orgConsentIt === '1' ||
        orgConsentOk;

    /** @type {Record<string, { status: string, message: string }>} */
    const map = {
        profile: hasSchool && hasDomain && hasYear
            ? { status: 'ok', message: 'Profil, Domain und Schuljahr gesetzt' }
            : {
                  status: 'missing',
                  message: !hasDomain
                      ? 'Schuldomain und Schuljahr im Profil setzen'
                      : !hasYear
                        ? 'Aktives Schuljahr setzen'
                        : 'Schulname oder Domain im Profil setzen'
              },
        consent: orgConsentOk
            ? {
                  status: 'ok',
                  message: 'Portal- und IT-App für die Organisation freigegeben'
              }
            : orgConsentPortal && !orgConsentIt
              ? {
                    status: 'warn',
                    message:
                        'Portal freigegeben (Lehrkräfte ok) – IT-App-Freigabe fehlt noch (Button „IT-App nachholen“)'
                }
              : orgConsentIt && !orgConsentPortal
                ? {
                      status: 'warn',
                      message: 'IT-App freigegeben – Portal-Freigabe fehlt noch'
                  }
                : {
                      status: 'missing',
                      message:
                          'Als Global Admin einmal „App für die ganze Schule freigeben“ – sonst sehen Lehrkräfte Administratorgenehmigung'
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
        check: c.explicitCheck === true && classes >= 1 && hasPeople
            ? {
                  status: 'ok',
                  message:
                      groupEvidence || subjects >= 1
                          ? 'Klassen, Personen, Fächer und Gruppenverknüpfungen geprüft'
                          : 'Klassen und Personen geprüft – Gruppenverknüpfung kann nachgezogen werden'
              }
            : c.explicitCheck === true
              ? { status: 'warn', message: 'Prüfung gespeichert – Klassen oder Personen fehlen noch' }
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

/**
 * Persistiert nur aus vorhandenen Stammdaten ableitbare Bestätigungen.
 * @param {ReturnType<typeof blaupauseCountsFromSettings>} counts
 * @param {Storage|null|undefined} [storage]
 * @returns {Record<string, { status: string, message: string }>}
 */
export function verifyBlaupauseFromCounts(counts, storage) {
    const store = storage || (typeof localStorage !== 'undefined' ? localStorage : null);
    const c = counts || {};
    const hasSchool =
        !!String(c.schoolName || '').trim() &&
        !!String(c.domain || '').trim() &&
        !!String(c.year || '').trim();
    const hasPeople = Number(c.students) >= 1 || Number(c.teachers) >= 1;
    const hasClasses = Number(c.classes) >= 1;
    const toolSite = hasHttpUrl(c.planerDefaultSiteUrl) || hasHttpUrl(c.intranetSiteUrl);
    const sourceEvidence =
        !!String(c.sourceChosen || '').trim() || Number(c.sisImportHistory) >= 1 || hasPeople || hasClasses;

    function set(key, value) {
        try {
            if (value) store?.setItem(key, String(value));
            else store?.removeItem(key);
        } catch {
            /* ignore */
        }
    }

    set('ms365-onboarding-profile-verified-v1', hasSchool ? '1' : '');
    set('ms365-onboarding-sharepoint-verified-v1', toolSite ? '1' : '');
    if (sourceEvidence && !String(c.sourceChosen || '').trim()) {
        set('ms365-onboarding-source-v1', 'other');
    }
    set('ms365-onboarding-import-verified-v1', hasPeople || hasClasses ? '1' : '');
    set(
        'ms365-onboarding-check-verified-v1',
        hasClasses && hasPeople ? '1' : ''
    );
    set(
        'ms365-onboarding-lists-verified-v1',
        toolSite && (c.listEvidence === true || !!String(c.itLibrarySiteUrl || '').trim()) ? '1' : ''
    );
    set(
        'ms365-onboarding-backup-verified-v1',
        String(c.itLibrarySiteUrl || '').trim() ? '1' : ''
    );

    return evaluateBlaupauseReadyChecks(blaupauseCountsFromSettings(null));
}

if (typeof window !== 'undefined') {
    window.ms365BlaupausePlaybook = {
        blaupauseCountsFromSettings,
        evaluateBlaupauseReadyChecks,
        verifyBlaupauseFromCounts
    };
}

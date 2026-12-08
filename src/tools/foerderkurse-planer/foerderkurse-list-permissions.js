/**
 * SharePoint-Berechtigungen Förderkurse-Liste (nach Vererbungsbruch).
 * Vollzugriff · Gesamtliste (Gestaltung) · Antrag stellen (Mitwirken + nur eigene Zeilen).
 */
import {
    SPO_ROLE,
    entraGroupLogonNameCandidates,
    isBroadSiteAudience
} from '../../shared/stammdaten-sharepoint-sync-logic.js';
import { acquireSpoContext, roleDefIdForLevel } from '../schularbeiten-planer/schularbeiten-planer-permissions.js';
import { normalizePlannerUsers } from '../freistellung-planer/freistellung-planer-direktion-users.js';
import { normalizeEntraGroupEntries } from '../../shared/entra-group-normalize.js';
import {
    normalizeFkPermissionsConfig,
    loadFkPermissionsConfig,
    saveFkPermissionsConfig,
    fkAudienceHasGrant,
    withKoordinatorAsAdmin
} from './foerderkurse-permissions-ui.js';
import { LIST_TITLE_DEFAULT } from './foerderkurse-planer-schema.js';
import {
    resolveStammdatenSpoListTitlesFromWindow,
    defaultStammdatenSpoListTitles
} from '../../shared/school-stammdaten-spo-lists.js';

export { withKoordinatorAsAdmin };

function G() {
    const api = typeof window !== 'undefined' ? window.ms365SpoGraph : null;
    if (!api) throw new Error('SharePoint-Graph-Hilfen nicht geladen (spo-graph-shared).');
    return api;
}

/**
 * @param {string} siteWebUrl
 * @param {string} listTitle
 * @param {object} opts
 * @param {(msg: string) => void} [logFn]
 */
export async function applyFoerderkurseListPermissions(siteWebUrl, listTitle, opts, logFn) {
    const write = typeof logFn === 'function' ? logFn : () => {};
    const title = String(listTitle || LIST_TITLE_DEFAULT).trim() || LIST_TITLE_DEFAULT;
    let cfg = normalizeFkPermissionsConfig(opts || loadFkPermissionsConfig());
    cfg = withKoordinatorAsAdmin(cfg, opts && opts.emailKoordinator);

    if (cfg.skipPerms) {
        write('Berechtigungen übersprungen (Häkchen „Rechte überspringen“).');
        return { skipped: true };
    }

    if (!fkAudienceHasGrant(cfg, 'admin')) {
        throw new Error('Vollzugriff: bitte Gruppe oder Person setzen (oder Rechte überspringen).');
    }
    if (!fkAudienceHasGrant(cfg, 'leser')) {
        throw new Error(
            'Gesamtliste lesen: bitte Gruppe oder Person setzen (oder Rechte überspringen).'
        );
    }
    if (!fkAudienceHasGrant(cfg, 'einreicher')) {
        throw new Error(
            'Antrag stellen: bitte Gruppe oder Person setzen (oder Rechte überspringen).'
        );
    }

    saveFkPermissionsConfig(cfg);

    write('Berechtigungen für „' + title + '“ …');
    const ctx = await acquireSpoContext(siteWebUrl);
    await G().spoBreakListInheritance(ctx.url, ctx.spoToken, ctx.digest, title, true);
    write('  Vererbung gebrochen.');

    const assignments = await G().spoListRoleAssignments(
        ctx.url,
        ctx.spoToken,
        ctx.digest,
        title
    );
    let removed = 0;
    for (let i = 0; i < assignments.length; i++) {
        const a = assignments[i];
        const member = a.Member || a.member || {};
        if (!isBroadSiteAudience(member)) continue;
        const pid = member.Id != null ? member.Id : a.PrincipalId;
        try {
            await G().spoRemoveRoleAssignment(ctx.url, ctx.spoToken, ctx.digest, title, pid);
            removed++;
        } catch {
            /* ignore */
        }
    }
    if (removed) write('  Breite Site-Rollen entfernt (' + removed + ').');

    async function grantGroup(gid, glabel, roleId, label) {
        const id = String(gid || '').trim();
        const name = String(glabel || '').trim();
        const logons = entraGroupLogonNameCandidates(id, name);
        if (!logons.length) return;
        let principal = null;
        let lastEnsureErr = '';
        for (let li = 0; li < logons.length; li++) {
            try {
                principal = await G().spoEnsureUser(ctx.url, ctx.spoToken, ctx.digest, logons[li]);
                break;
            } catch (ensureErr) {
                lastEnsureErr =
                    ensureErr && ensureErr.message ? String(ensureErr.message) : String(ensureErr);
            }
        }
        if (!principal || !principal.id) {
            write(
                '  ! ' +
                    label +
                    ' → Gruppe ' +
                    (name || id || '?') +
                    ' in SharePoint nicht auflösbar. ' +
                    (lastEnsureErr || '')
            );
            return;
        }
        await G().spoAddRoleAssignment(
            ctx.url,
            ctx.spoToken,
            ctx.digest,
            title,
            principal.id,
            roleId
        );
        write(
            '  + ' +
                label +
                ' → Gruppe ' +
                (name || id) +
                ' (' +
                (principal.title || logons[0]) +
                ')'
        );
    }

    async function grantUser(mail, roleId, label) {
        const m = String(mail || '')
            .trim()
            .toLowerCase();
        if (!m.includes('@')) return;
        const principal = await G().spoEnsureUser(ctx.url, ctx.spoToken, ctx.digest, m);
        await G().spoAddRoleAssignment(
            ctx.url,
            ctx.spoToken,
            ctx.digest,
            title,
            principal.id,
            roleId
        );
        write('  + ' + label + ' → ' + (principal.title || m));
    }

    async function grantAudience(groups, users, roleId, label) {
        const glist = normalizeEntraGroupEntries(groups);
        const seen = new Set();
        for (let i = 0; i < glist.length; i++) {
            const g = glist[i] || {};
            const key = String(g.groupId || g.groupLabel || '')
                .trim()
                .toLowerCase();
            if (!key || seen.has(key)) continue;
            seen.add(key);
            try {
                await grantGroup(g.groupId, g.groupLabel, roleId, label);
            } catch (e) {
                write(
                    '  ! Gruppe ' +
                        (g.groupLabel || g.groupId || '?') +
                        ' (' +
                        label +
                        '): ' +
                        (e && e.message ? e.message : e)
                );
            }
        }
        const ulist = normalizePlannerUsers(users);
        for (let i = 0; i < ulist.length; i++) {
            const u = ulist[i] || {};
            const mail = String(u.mail || u.userPrincipalName || '').trim();
            try {
                await grantUser(mail, roleId, label);
            } catch (e) {
                write(
                    '  ! Person ' +
                        (mail || u.displayName || '?') +
                        ' (' +
                        label +
                        '): ' +
                        (e && e.message ? e.message : e)
                );
            }
        }
    }

    await grantAudience(cfg.adminGroups, cfg.adminUsers, SPO_ROLE.fullControl, 'Vollzugriff');
    // Gestaltung: Gesamtliste trotz „nur eigene Elemente“ für Antragsteller sichtbar
    await grantAudience(cfg.leserGroups, cfg.leserUsers, SPO_ROLE.design, 'Gesamtliste');
    await grantAudience(
        cfg.einreicherGroups,
        cfg.einreicherUsers,
        SPO_ROLE.contribute,
        'Antrag stellen'
    );

    const flowMail = String((opts && opts.flowAccount) || '')
        .trim()
        .toLowerCase();
    if (flowMail.includes('@')) {
        try {
            await grantUser(flowMail, SPO_ROLE.fullControl, 'Flow-Technik');
        } catch (e) {
            write(
                '  ! Flow-Technik ' +
                    flowMail +
                    ': ' +
                    (e && e.message ? e.message : e)
            );
        }
    }

    try {
        await G().spoSetListItemLevelPermissions(
            ctx.url,
            ctx.spoToken,
            ctx.digest,
            title,
            2,
            2
        );
        write(
            '  Elementberechtigungen: Antragsteller:innen nur eigene Zeilen; Vollzugriff/Gesamtliste sehen alle.'
        );
    } catch (e) {
        write('  Hinweis Elementrechte: ' + (e && e.message ? e.message : e));
    }

    write('Berechtigungen fertig.');
    return { skipped: false, title };
}

/**
 * Leserechte auf Stammdaten-Listen (Lehrerinnen/Klassen/Fächer) für Antragsteller:innen + Gesamtliste.
 * Ohne Vererbungsbruch – additiv, damit Schüler:innen Fach/Klasse im Antrag sehen können.
 *
 * @param {string} siteWebUrl
 * @param {object} opts
 * @param {(msg: string) => void} [logFn]
 */
export async function grantFoerderkurseStammdatenCatalogRead(siteWebUrl, opts, logFn) {
    const write = typeof logFn === 'function' ? logFn : () => {};
    let cfg = normalizeFkPermissionsConfig(opts || loadFkPermissionsConfig());
    cfg = withKoordinatorAsAdmin(cfg, opts && opts.emailKoordinator);

    if (cfg.skipPerms) {
        write('Stammdaten-Leserechte übersprungen (Rechte überspringen).');
        return { skipped: true };
    }

    const titles = resolveStammdatenSpoListTitlesFromWindow() || defaultStammdatenSpoListTitles();
    const catalogTitles = [titles.lehrer, titles.klassen, titles.faecher].filter(Boolean);
    if (!catalogTitles.length) return { skipped: true, reason: 'no-titles' };

    write('Stammdaten-Leserechte (Fach/Klasse/Lehrer für Antragsteller:innen) …');
    const ctx = await acquireSpoContext(siteWebUrl);

    async function grantGroup(gid, glabel, roleId, listTitle, label) {
        const id = String(gid || '').trim();
        const name = String(glabel || '').trim();
        const logons = entraGroupLogonNameCandidates(id, name);
        if (!logons.length) return;
        let principal = null;
        let lastEnsureErr = '';
        for (let li = 0; li < logons.length; li++) {
            try {
                principal = await G().spoEnsureUser(ctx.url, ctx.spoToken, ctx.digest, logons[li]);
                break;
            } catch (ensureErr) {
                lastEnsureErr =
                    ensureErr && ensureErr.message ? String(ensureErr.message) : String(ensureErr);
            }
        }
        if (!principal || !principal.id) {
            write(
                '  ! Lesen „' +
                    listTitle +
                    '“ → ' +
                    label +
                    ' ' +
                    (name || id || '?') +
                    ' nicht auflösbar. ' +
                    (lastEnsureErr || '')
            );
            return;
        }
        await G().spoAddRoleAssignment(
            ctx.url,
            ctx.spoToken,
            ctx.digest,
            listTitle,
            principal.id,
            roleId
        );
        write(
            '  + Lesen „' +
                listTitle +
                '“ → ' +
                label +
                ' ' +
                (name || id)
        );
    }

    async function grantUser(mail, roleId, listTitle, label) {
        const m = String(mail || '')
            .trim()
            .toLowerCase();
        if (!m.includes('@')) return;
        const principal = await G().spoEnsureUser(ctx.url, ctx.spoToken, ctx.digest, m);
        await G().spoAddRoleAssignment(
            ctx.url,
            ctx.spoToken,
            ctx.digest,
            listTitle,
            principal.id,
            roleId
        );
        write('  + Lesen „' + listTitle + '“ → ' + label + ' ' + (principal.title || m));
    }

    async function grantAudience(groups, users, roleId, listTitle, label) {
        const glist = normalizeEntraGroupEntries(groups);
        const seen = new Set();
        for (let i = 0; i < glist.length; i++) {
            const g = glist[i] || {};
            const key = String(g.groupId || g.groupLabel || '')
                .trim()
                .toLowerCase();
            if (!key || seen.has(key)) continue;
            seen.add(key);
            try {
                await grantGroup(g.groupId, g.groupLabel, roleId, listTitle, label);
            } catch (e) {
                write(
                    '  ! „' +
                        listTitle +
                        '“ Gruppe ' +
                        (g.groupLabel || g.groupId || '?') +
                        ': ' +
                        (e && e.message ? e.message : e)
                );
            }
        }
        const ulist = normalizePlannerUsers(users);
        for (let i = 0; i < ulist.length; i++) {
            const u = ulist[i] || {};
            const mail = String(u.mail || u.userPrincipalName || '').trim();
            try {
                await grantUser(mail, roleId, listTitle, label);
            } catch (e) {
                write(
                    '  ! „' +
                        listTitle +
                        '“ Person ' +
                        (mail || u.displayName || '?') +
                        ': ' +
                        (e && e.message ? e.message : e)
                );
            }
        }
    }

    for (let t = 0; t < catalogTitles.length; t++) {
        const listTitle = String(catalogTitles[t] || '').trim();
        if (!listTitle) continue;
        // Antragsteller:innen + Gesamtliste brauchen Lesen (Selects im Antrag)
        await grantAudience(
            cfg.einreicherGroups,
            cfg.einreicherUsers,
            SPO_ROLE.read,
            listTitle,
            'Antrag'
        );
        await grantAudience(cfg.leserGroups, cfg.leserUsers, SPO_ROLE.read, listTitle, 'Gesamtliste');
        await grantAudience(
            cfg.adminGroups,
            cfg.adminUsers,
            SPO_ROLE.contribute,
            listTitle,
            'Admin'
        );
    }

    write('Stammdaten-Leserechte gesetzt.');
    return { skipped: false, titles: catalogTitles };
}

/**
 * Rechte auf bestehender Liste nachziehen (Foerderkurse + Stammdaten-Lesen).
 * @param {string} siteWebUrl
 * @param {string} listTitle
 * @param {object} [opts]
 * @param {(msg: string) => void} [logFn]
 */
export async function reapplyFoerderkurseListPermissions(siteWebUrl, listTitle, opts, logFn) {
    const main = await applyFoerderkurseListPermissions(siteWebUrl, listTitle, opts, logFn);
    try {
        await grantFoerderkurseStammdatenCatalogRead(siteWebUrl, opts, logFn);
    } catch (e) {
        const write = typeof logFn === 'function' ? logFn : () => {};
        write(
            'Hinweis Stammdaten-Lesen: ' + (e && e.message ? e.message : e)
        );
    }
    return main;
}

/** @deprecated alias */
export { roleDefIdForLevel };

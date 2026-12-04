/**
 * Entra-Gruppen + Einzelpersonen für Förderkurse-Listenrechte
 * (Vollzugriff / Gesamtliste lesen / Antrag stellen).
 * UI-Pattern wie sRDP (sharepoint-liste-srdp-permissions-ui).
 */
import { pickEntraGroup } from '../../shared/entra-group-picker.js';
import { createPlannerExtraUsersController } from '../../shared/planner-extra-users-ui.js';
import { normalizePlannerUsers } from '../freistellung-planer/freistellung-planer-direktion-users.js';
import { loadSchoolAudienceGroups } from '../../shared/school-audience-groups.js';
import {
    normalizeEntraGroupEntries,
    mergeLegacyEntraGroup,
    formatEntraGroupsSummary
} from '../../shared/entra-group-normalize.js';
import { loadKoordinatorEmails } from './foerderkurse-planer-state.js';

export const FK_PERMS_STORAGE_KEY = 'ms365-fk-list-perms-v1';

/** @typedef {{ groupId: string, groupLabel: string }} FkEntraGroup */

const GROUP_SPECS = [
    {
        configKey: 'adminGroups',
        listId: 'fkAdminGroups',
        addBtnId: 'fkAdminGroupAdd',
        pickTitle: 'Gruppe für Vollzugriff',
        pickHint: 'Microsoft-365-Gruppe mit Vollzugriff auf die Förderkurse-Liste (Koordination, IT, Direktion).',
        emptyHint: 'Noch keine Gruppe – Gruppe hinzufügen oder Person wählen.',
        ariaLabel: 'Vollzugriff-Gruppen'
    },
    {
        configKey: 'leserGroups',
        listId: 'fkLeserGroups',
        addBtnId: 'fkLeserGroupAdd',
        pickTitle: 'Gruppe für Gesamtliste',
        pickHint: 'Gruppe, die alle Förderkurse sehen darf (z. B. Lehrkräfte, Sekretariat).',
        emptyHint: 'Noch keine Gruppe.',
        ariaLabel: 'Gesamtliste-Gruppen'
    },
    {
        configKey: 'einreicherGroups',
        listId: 'fkEinreicherGroups',
        addBtnId: 'fkEinreicherGroupAdd',
        pickTitle: 'Gruppe für Antragsteller:innen',
        pickHint: 'Wer Anträge stellen darf (z. B. Schüler:innen-, Klassen- oder Lehrergruppen).',
        emptyHint: 'Noch keine Gruppe.',
        ariaLabel: 'Antragsteller-Gruppen'
    }
];

const EXTRA_USER_SPECS = [
    {
        configKey: 'adminUsers',
        listId: 'fkAdminUsers',
        addBtnId: 'fkAdminUserAdd',
        stammdatenBtnId: 'fkAdminStammdaten',
        pickTitle: 'Person mit Vollzugriff',
        pickHint: 'Vollzugriff auf die Förderkurse-Liste (zusätzlich zu den Gruppen).',
        emptyHint: 'Noch keine Einzelpersonen – Gruppe wählen oder Person hinzufügen.'
    },
    {
        configKey: 'leserUsers',
        listId: 'fkLeserUsers',
        addBtnId: 'fkLeserUserAdd',
        pickTitle: 'Person mit Gesamtliste-Zugriff',
        pickHint: 'Sieht alle Kurse (z. B. Sekretariat, einzelne Lehrkräfte).',
        emptyHint: 'Noch keine Einzelpersonen.'
    },
    {
        configKey: 'einreicherUsers',
        listId: 'fkEinreicherUsers',
        addBtnId: 'fkEinreicherUserAdd',
        pickTitle: 'Antragsteller:in einzeln',
        pickHint: 'Darf Anträge stellen (zusätzlich zu den Gruppen).',
        emptyHint: 'Noch keine Einzelpersonen.'
    }
];

const extraCtrl = createPlannerExtraUsersController(EXTRA_USER_SPECS);

/** @type {Record<'adminGroups'|'leserGroups'|'einreicherGroups', FkEntraGroup[]>} */
const groupsDraft = {
    adminGroups: [],
    leserGroups: [],
    einreicherGroups: []
};

function escapeHtml(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

/**
 * @param {unknown} raw
 */
export function normalizeFkPermissionsConfig(raw) {
    const r = raw && typeof raw === 'object' ? raw : {};
    const adminGroups = mergeLegacyEntraGroup(r.adminGroups, r.groupAdminId, r.groupAdmin);
    const leserGroups = mergeLegacyEntraGroup(
        r.leserGroups || r.lehrerGroups,
        r.groupLeserId || r.groupLehrerId,
        r.groupLeser || r.groupLehrer
    );
    const einreicherGroups = mergeLegacyEntraGroup(
        r.einreicherGroups || r.kandidatenGroups,
        r.groupEinreicherId || r.groupKandidatenId,
        r.groupEinreicher || r.groupKandidaten
    );
    return {
        adminGroups,
        leserGroups,
        einreicherGroups,
        groupAdmin: adminGroups[0] ? adminGroups[0].groupLabel : '',
        groupAdminId: adminGroups[0] ? adminGroups[0].groupId : '',
        groupLeser: leserGroups[0] ? leserGroups[0].groupLabel : '',
        groupLeserId: leserGroups[0] ? leserGroups[0].groupId : '',
        groupEinreicher: einreicherGroups[0] ? einreicherGroups[0].groupLabel : '',
        groupEinreicherId: einreicherGroups[0] ? einreicherGroups[0].groupId : '',
        adminUsers: normalizePlannerUsers(r.adminUsers),
        leserUsers: normalizePlannerUsers(r.leserUsers || r.lehrerUsers),
        einreicherUsers: normalizePlannerUsers(r.einreicherUsers || r.kandidatenUsers),
        skipPerms: !!r.skipPerms
    };
}

export function loadFkPermissionsConfig() {
    try {
        const raw = JSON.parse(localStorage.getItem(FK_PERMS_STORAGE_KEY) || '{}');
        return normalizeFkPermissionsConfig(raw);
    } catch {
        return normalizeFkPermissionsConfig({});
    }
}

/**
 * Setup-Koordinator immer als Vollzugriff-Person mitführen (wie bei SPO-Rechte setzen).
 * @param {ReturnType<typeof normalizeFkPermissionsConfig>} cfg
 * @param {string} [koordinatorEmail]
 */
export function withKoordinatorAsAdmin(cfg, koordinatorEmail) {
    const next = normalizeFkPermissionsConfig(cfg);
    const mail = String(koordinatorEmail || '')
        .trim()
        .toLowerCase();
    if (!mail.includes('@')) return next;
    const users = normalizePlannerUsers(next.adminUsers);
    if (users.some((u) => String(u.mail || '').toLowerCase() === mail)) return next;
    next.adminUsers = [
        ...users,
        { mail, displayName: mail, userPrincipalName: mail }
    ];
    return next;
}

export function loadEffectiveFkPermissionsConfig() {
    const saved = loadFkPermissionsConfig();
    const aud = loadSchoolAudienceGroups();
    let next = { ...saved };
    if (!next.leserGroups.length && aud.groupLehrerId) {
        next.leserGroups = mergeLegacyEntraGroup(
            [],
            aud.groupLehrerId,
            aud.groupLehrerName || aud.groupLehrerId
        );
        next.groupLeserId = next.leserGroups[0] ? next.leserGroups[0].groupId : '';
        next.groupLeser = next.leserGroups[0] ? next.leserGroups[0].groupLabel : '';
    }
    try {
        const koords = loadKoordinatorEmails();
        for (let i = 0; i < koords.length; i++) {
            next = withKoordinatorAsAdmin(next, koords[i]);
        }
    } catch {
        /* ignore */
    }
    return normalizeFkPermissionsConfig(next);
}

/**
 * @param {Partial<ReturnType<typeof normalizeFkPermissionsConfig>>} patch
 */
export function saveFkPermissionsConfig(patch) {
    const next = normalizeFkPermissionsConfig({
        ...loadFkPermissionsConfig(),
        ...(patch || {})
    });
    try {
        localStorage.setItem(FK_PERMS_STORAGE_KEY, JSON.stringify(next));
    } catch {
        /* ignore */
    }
    return next;
}

/**
 * @param {'admin'|'leser'|'einreicher'} which
 */
function htmlPermCard(which) {
    const gSpec =
        which === 'admin' ? GROUP_SPECS[0] : which === 'leser' ? GROUP_SPECS[1] : GROUP_SPECS[2];
    const uSpec =
        which === 'admin'
            ? EXTRA_USER_SPECS[0]
            : which === 'leser'
              ? EXTRA_USER_SPECS[1]
              : EXTRA_USER_SPECS[2];

    if (which === 'admin') {
        return `<article class="fr-setup-perm-card">
          <div class="fr-setup-perm-card__head">
            <span class="fr-setup-perm-card__icon" aria-hidden="true"><i class="bi bi-building"></i></span>
            <div>
              <h4>Vollzugriff</h4>
              <p>Volle Rechte auf die Gesamtliste – z. B. Koordination, IT, Direktion.</p>
            </div>
          </div>
          <p class="fr-setup-perm-sub">Microsoft 365-Gruppen (mehrere möglich)</p>
          <ul id="${gSpec.listId}" class="fr-setup-user-list" aria-label="${escapeHtml(gSpec.ariaLabel)}"></ul>
          <div class="fr-setup-egp fr-setup-egp--tight">
            <button type="button" class="btn btn-sm" id="${gSpec.addBtnId}"><i class="bi bi-people"></i>Gruppe</button>
          </div>
          <p class="fr-setup-perm-sub">Einzelpersonen (optional)</p>
          <ul id="${uSpec.listId}" class="fr-setup-user-list" aria-label="Vollzugriff Einzelpersonen"></ul>
          <div class="fr-setup-egp fr-setup-egp--tight">
            <button type="button" class="btn btn-sm" id="${uSpec.addBtnId}"><i class="bi bi-person-plus"></i>Person</button>
            <button type="button" class="btn btn-sm alt" id="${uSpec.stammdatenBtnId}" title="Verwaltung aus Stammdaten"><i class="bi bi-journal-text"></i>Aus Stammdaten</button>
          </div>
        </article>`;
    }
    if (which === 'leser') {
        return `<article class="fr-setup-perm-card">
          <div class="fr-setup-perm-card__head">
            <span class="fr-setup-perm-card__icon" aria-hidden="true"><i class="bi bi-eye"></i></span>
            <div>
              <h4>Gesamtliste lesen</h4>
              <p>Alle Kurse sehen – z. B. Lehrkräfte, Sekretariat. Antragsteller:innen sehen nur eigene Zeilen.</p>
            </div>
          </div>
          <p class="fr-setup-perm-sub">Microsoft 365-Gruppen (mehrere möglich)</p>
          <ul id="${gSpec.listId}" class="fr-setup-user-list" aria-label="${escapeHtml(gSpec.ariaLabel)}"></ul>
          <div class="fr-setup-egp fr-setup-egp--tight">
            <button type="button" class="btn btn-sm" id="${gSpec.addBtnId}"><i class="bi bi-people"></i>Gruppe</button>
          </div>
          <p class="fr-setup-perm-sub">Einzelpersonen (optional)</p>
          <ul id="${uSpec.listId}" class="fr-setup-user-list" aria-label="Gesamtliste Einzelpersonen"></ul>
          <div class="fr-setup-egp fr-setup-egp--tight">
            <button type="button" class="btn btn-sm" id="${uSpec.addBtnId}"><i class="bi bi-person-plus"></i>Person</button>
          </div>
        </article>`;
    }
    return `<article class="fr-setup-perm-card">
      <div class="fr-setup-perm-card__head">
        <span class="fr-setup-perm-card__icon" aria-hidden="true"><i class="bi bi-pencil-square"></i></span>
        <div>
          <h4>Antrag stellen</h4>
          <p>Mitwirken – Anträge ausfüllen; nur eigene Einträge sehen und pflegen.</p>
        </div>
      </div>
      <p class="fr-setup-perm-sub">Microsoft 365-Gruppen (mehrere möglich)</p>
      <ul id="${gSpec.listId}" class="fr-setup-user-list" aria-label="${escapeHtml(gSpec.ariaLabel)}"></ul>
      <div class="fr-setup-egp fr-setup-egp--tight">
        <button type="button" class="btn btn-sm" id="${gSpec.addBtnId}"><i class="bi bi-people"></i>Gruppe</button>
      </div>
      <p class="fr-setup-perm-sub">Einzelpersonen (optional)</p>
      <ul id="${uSpec.listId}" class="fr-setup-user-list" aria-label="Antragsteller Einzelpersonen"></ul>
      <div class="fr-setup-egp fr-setup-egp--tight">
        <button type="button" class="btn btn-sm" id="${uSpec.addBtnId}"><i class="bi bi-person-plus"></i>Person</button>
      </div>
    </article>`;
}

export function htmlFkSetupEntraPermGrid() {
    return `<div class="fr-setup-perm-grid" role="group" aria-label="Gruppen und Rechte">
      ${htmlPermCard('admin')}
      ${htmlPermCard('leser')}
      ${htmlPermCard('einreicher')}
    </div>`;
}

function renderGroupsList(spec) {
    const ul = document.getElementById(spec.listId);
    if (!ul) return;
    const key = /** @type {'adminGroups'|'leserGroups'|'einreicherGroups'} */ (spec.configKey);
    groupsDraft[key] = normalizeEntraGroupEntries(groupsDraft[key]);
    const list = groupsDraft[key];
    if (!list.length) {
        ul.innerHTML =
            '<li class="fr-setup-user-row fr-setup-user-row--empty muted">' +
            escapeHtml(spec.emptyHint) +
            '</li>';
        return;
    }
    ul.innerHTML = list
        .map(
            (g, idx) =>
                `<li class="fr-setup-user-row">` +
                `<span class="fr-setup-user-row__label">${escapeHtml(g.groupLabel || g.groupId)}</span>` +
                `<button type="button" class="fr-setup-user-row__rm btn btn-sm alt" data-fk-eg-rm="${key}:${idx}" title="Entfernen" aria-label="Entfernen"><i class="bi bi-x"></i></button>` +
                `</li>`
        )
        .join('');
    ul.querySelectorAll('[data-fk-eg-rm]').forEach((btn) => {
        btn.addEventListener('click', () => {
            const raw = String(btn.getAttribute('data-fk-eg-rm') || '');
            const sep = raw.indexOf(':');
            const cfgKey = /** @type {'adminGroups'|'leserGroups'|'einreicherGroups'|''} */ (
                raw.slice(0, sep)
            );
            const i = Number(raw.slice(sep + 1));
            if (!cfgKey || !groupsDraft[cfgKey]) return;
            const next = normalizeEntraGroupEntries(groupsDraft[cfgKey]);
            next.splice(i, 1);
            groupsDraft[cfgKey] = next;
            renderGroupsList(spec);
            persistFkPickersToStorage();
        });
    });
}

export function readFkPermissionsFromPickers() {
    const skipEl = document.getElementById('fkSkipPerms');
    const out = {
        skipPerms: !!(skipEl && skipEl.checked),
        adminGroups: normalizeEntraGroupEntries(groupsDraft.adminGroups),
        leserGroups: normalizeEntraGroupEntries(groupsDraft.leserGroups),
        einreicherGroups: normalizeEntraGroupEntries(groupsDraft.einreicherGroups)
    };
    Object.assign(out, extraCtrl.readPatch());
    return normalizeFkPermissionsConfig(out);
}

export function fillFkPermissionsPickers(cfg) {
    const c = normalizeFkPermissionsConfig(cfg || loadEffectiveFkPermissionsConfig());
    groupsDraft.adminGroups = c.adminGroups.slice();
    groupsDraft.leserGroups = c.leserGroups.slice();
    groupsDraft.einreicherGroups = c.einreicherGroups.slice();
    GROUP_SPECS.forEach((spec) => renderGroupsList(spec));
    let explicit = {};
    try {
        const raw = JSON.parse(localStorage.getItem(FK_PERMS_STORAGE_KEY) || '{}');
        explicit = {
            adminUsers: Array.isArray(raw.adminUsers),
            leserUsers: Array.isArray(raw.leserUsers) || Array.isArray(raw.lehrerUsers),
            einreicherUsers:
                Array.isArray(raw.einreicherUsers) || Array.isArray(raw.kandidatenUsers)
        };
    } catch {
        explicit = {};
    }
    extraCtrl.loadFromConfig(
        {
            adminUsers: c.adminUsers,
            leserUsers: c.leserUsers,
            einreicherUsers: c.einreicherUsers
        },
        explicit
    );
}

/**
 * @param {() => void} [onChange]
 */
export function wireFkPermissionPickers(onChange) {
    GROUP_SPECS.forEach((spec) => {
        renderGroupsList(spec);
        const addBtn = document.getElementById(spec.addBtnId);
        if (addBtn && !addBtn.dataset.fkEgWired) {
            addBtn.dataset.fkEgWired = '1';
            addBtn.addEventListener('click', () => {
                pickEntraGroup({
                    title: spec.pickTitle,
                    hint: spec.pickHint
                })
                    .then((sel) => {
                        if (!sel || !sel.id) return;
                        const key = /** @type {'adminGroups'|'leserGroups'|'einreicherGroups'} */ (
                            spec.configKey
                        );
                        groupsDraft[key] = normalizeEntraGroupEntries([
                            ...groupsDraft[key],
                            {
                                groupId: sel.id,
                                groupLabel: sel.label || sel.displayName || sel.id
                            }
                        ]);
                        renderGroupsList(spec);
                        if (typeof onChange === 'function') onChange();
                    })
                    .catch((e) => {
                        const msg = e && e.message ? e.message : String(e);
                        if (typeof window.ms365ToastOrAlert === 'function') {
                            window.ms365ToastOrAlert(msg);
                        }
                    });
            });
        }
    });
    extraCtrl.wire(() => {
        if (typeof onChange === 'function') onChange();
    });
}

export function persistFkPickersToStorage(skipPerms) {
    const patch = readFkPermissionsFromPickers();
    if (skipPerms != null) patch.skipPerms = !!skipPerms;
    return saveFkPermissionsConfig(patch);
}

/**
 * @param {HTMLElement|null} host
 * @param {() => void} [onChange]
 */
export function mountFkEntraPermHost(host, onChange) {
    if (!host) return;
    if (host.dataset.fkPermMounted !== '1') {
        host.innerHTML = htmlFkSetupEntraPermGrid();
        host.dataset.fkPermMounted = '1';
        wireFkPermissionPickers(onChange);
    }
    fillFkPermissionsPickers(loadEffectiveFkPermissionsConfig());
    const skipEl = document.getElementById('fkSkipPerms');
    if (skipEl) {
        const cfg = loadFkPermissionsConfig();
        skipEl.checked = !!cfg.skipPerms;
        if (!skipEl.dataset.fkSkipWired) {
            skipEl.dataset.fkSkipWired = '1';
            skipEl.addEventListener('change', () => {
                persistFkPickersToStorage(!!skipEl.checked);
                if (typeof onChange === 'function') onChange();
            });
        }
    }
}

/**
 * @param {{ label?: string, id?: string, groups?: unknown[], users?: unknown[] }} slot
 */
export function formatFkAudienceSummary(slot) {
    const groups = normalizeEntraGroupEntries(
        (slot && slot.groups) ||
            (slot && slot.id ? [{ groupId: slot.id, groupLabel: slot.label || '' }] : [])
    );
    const groupLabel = formatEntraGroupsSummary(groups) || String((slot && slot.label) || '').trim();
    const users = normalizePlannerUsers(slot && slot.users);
    if (groupLabel && users.length) return groupLabel + ' + ' + users.length + ' Person(en)';
    if (groupLabel) return groupLabel;
    if (users.length) return users.length + ' Person(en)';
    return '— nicht gesetzt —';
}

/**
 * @param {ReturnType<typeof normalizeFkPermissionsConfig>} cfg
 */
export function fkAudienceHasGrant(cfg, which) {
    const c = normalizeFkPermissionsConfig(cfg);
    if (which === 'admin') {
        return !!(c.adminGroups.length || c.adminUsers.length || c.groupAdminId || c.groupAdmin);
    }
    if (which === 'leser') {
        return !!(c.leserGroups.length || c.leserUsers.length || c.groupLeserId || c.groupLeser);
    }
    return !!(
        c.einreicherGroups.length ||
        c.einreicherUsers.length ||
        c.groupEinreicherId ||
        c.groupEinreicher
    );
}

/**
 * Embedbares Personen-Detail (Profil / Lizenzen / Gruppen / Schulstruktur)
 * für den Stammdaten-Drawer – lädt genau einen User per Graph-ID.
 */
import { pv } from '../tools/personen-verwaltung/personen-verwaltung-state.js';
import { getGraphToken, graphJson } from '../tools/personen-verwaltung/personen-verwaltung-graph.js';
import { applyAdFlagsToUsers, graphErrorFriendly } from '../tools/personen-verwaltung/personen-verwaltung-logic.js';
import {
    init as initProfileUi,
    renderProfileTab,
    refreshUserFromGraph,
    mergeUserIntoList,
    saveProfilePatch,
    resetProfileFromGraph
} from '../tools/personen-verwaltung/personen-verwaltung-profile-ui.js';
import {
    init as initLicensePanel,
    renderLicenseTab,
    loadSubscribedSkus,
    assignSelectedLicense,
    removeLicense,
    saveUsageLocation
} from '../tools/personen-verwaltung/personen-verwaltung-license-panel.js';
import {
    init as initGroupsUi,
    loadGroupsForSelected,
    searchGroupsForAdd,
    addSelectedUserToGroup,
    removeUserFromGroup
} from '../tools/personen-verwaltung/personen-verwaltung-groups-ui.js';
import {
    init as initSchulstrukturUi,
    renderSchulstrukturTab,
    reloadSchulstrukturTab
} from '../tools/personen-verwaltung/personen-verwaltung-schulstruktur-ui.js';
import { buildAssignableSkuOptions } from './graph-licenses.js';

const ATTR_WIRED = 'data-sd-person-wired';

function noop() {}

function toast(msg) {
    if (typeof window.ms365ToastOrAlert === 'function') {
        window.ms365ToastOrAlert(msg);
        return;
    }
    if (typeof window.ms365AppDialogAlert === 'function') {
        void window.ms365AppDialogAlert(String(msg || ''), { title: 'Hinweis' });
        return;
    }
    console.info('[person-drawer]', msg);
}

function getSelectedUser() {
    if (!pv.selectedUserId) return null;
    return (
        pv.loadedUsers.find(function (x) {
            return x.id === pv.selectedUserId;
        }) || null
    );
}

function updateDetailActionButtons() {
    const save = document.getElementById('pvBtnSave');
    const saveBottom = document.getElementById('pvBtnSaveBottom');
    const cancel = document.getElementById('pvBtnCancelEdit');
    const del = document.getElementById('pvBtnDelete');
    const hasSel = !!pv.selectedUserId;
    if (save) {
        save.style.display = hasSel ? '' : 'none';
        save.disabled = !hasSel;
    }
    if (saveBottom) saveBottom.disabled = !hasSel;
    if (cancel) {
        cancel.style.display = hasSel ? '' : 'none';
        cancel.disabled = !hasSel;
    }
    if (del) del.style.display = 'none';
}

function fillUserAdPanels(u) {
    const adPanel = document.getElementById('pvAdSyncPanel');
    const cloudPanel = document.getElementById('pvCloudFlagPanel');
    if (!u) {
        if (adPanel) adPanel.style.display = 'none';
        if (cloudPanel) cloudPanel.style.display = 'none';
        return;
    }
    const isAd = u.onPremisesSyncEnabled === true;
    if (adPanel) adPanel.style.display = isAd ? '' : 'none';
    if (cloudPanel) cloudPanel.style.display = isAd ? 'none' : '';
    if (isAd) {
        const sam = document.getElementById('pvAdSam');
        const dom = document.getElementById('pvAdDomain');
        const last = document.getElementById('pvAdLastSync');
        if (sam) sam.value = String(u.onPremisesSamAccountName || '–');
        if (dom) dom.value = String(u.onPremisesDomainName || '–');
        if (last) last.value = String(u.onPremisesLastSyncDateTime || '–');
    }
}

function setTab(tab) {
    const t = String(tab || 'profil').toLowerCase();
    pv.activeTab = t === 'lizenzen' || t === 'gruppen' || t === 'schulstruktur' ? t : 'profil';
    ['profil', 'lizenzen', 'gruppen', 'schulstruktur'].forEach(function (name) {
        const on = pv.activeTab === name;
        const p = document.getElementById(
            name === 'profil'
                ? 'pvPanelProfil'
                : name === 'lizenzen'
                  ? 'pvPanelLizenzen'
                  : name === 'gruppen'
                    ? 'pvPanelGruppen'
                    : 'pvPanelSchulstruktur'
        );
        const b = document.getElementById(
            name === 'profil'
                ? 'pvTabProfil'
                : name === 'lizenzen'
                  ? 'pvTabLizenzen'
                  : name === 'gruppen'
                    ? 'pvTabGruppen'
                    : 'pvTabSchulstruktur'
        );
        if (p) {
            p.classList.toggle('active', on);
            p.setAttribute('aria-hidden', on ? 'false' : 'true');
        }
        if (b) b.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    if (pv.activeTab === 'gruppen' && pv.selectedUserId) {
        if (pv.cachedGroupsForSelection === null) void loadGroupsForSelected();
    }
    if (pv.activeTab === 'lizenzen' && pv.selectedUserId) renderLicenseTab();
    if (pv.activeTab === 'schulstruktur' && pv.selectedUserId) {
        renderSchulstrukturTab(getSelectedUser());
    }
}

function selectUser(userId) {
    pv.selectedUserId = userId || null;
    pv.cachedGroupsForSelection = null;
    pv.profileEditMode = !!pv.selectedUserId;
    const detail = document.getElementById('pvDetail');
    const title = document.getElementById('pvManageTitle');
    const sub = document.getElementById('pvManageSub');
    if (!pv.selectedUserId) {
        if (detail) detail.style.display = 'none';
        fillUserAdPanels(null);
        updateDetailActionButtons();
        return;
    }
    const u = getSelectedUser();
    if (detail) detail.style.display = '';
    if (title) title.textContent = u && u.displayName ? String(u.displayName) : '(ohne Anzeigename)';
    if (sub) {
        const bits = [];
        if (u && u.userPrincipalName) bits.push(String(u.userPrincipalName));
        else if (u && u.mail) bits.push(String(u.mail));
        if (u && u.department) bits.push(String(u.department).trim());
        sub.textContent = bits.join(' · ');
    }
    fillUserAdPanels(u || null);
    renderProfileTab(u || null, true);
    updateDetailActionButtons();
    setTab(pv.pendingTabAfterSelect || 'profil');
    pv.pendingTabAfterSelect = '';
}

function buildDetailMarkup() {
    return [
        '<div id="pvDetail" class="sd-person-detail">',
        '  <div class="gd-object-header">',
        '    <div class="gd-object-header__titles">',
        '      <h2 id="pvManageTitle"></h2>',
        '      <p class="gd-object-header__kind" id="pvManageSub"></p>',
        '    </div>',
        '    <div class="gd-object-header__actions detail-actions" id="pvDetailActions">',
        '      <button type="button" class="btn btn-success" id="pvBtnSave"><i class="bi bi-save"></i>Speichern</button>',
        '      <button type="button" class="btn" id="pvBtnCancelEdit">Zurücksetzen</button>',
        '      <button type="button" class="btn btn-danger" id="pvBtnDelete" style="display:none"></button>',
        '      <a class="btn btn-ghost" id="pvBtnOpenFull" href="tools/personen-verwaltung.html" target="_blank" rel="noopener">Vollständige Personenverwaltung</a>',
        '    </div>',
        '  </div>',
        '  <div id="pvAdSyncPanel" class="pv-ad-sync-panel" style="display:none;">',
        '    <p class="hint" style="margin:0 0 8px"><strong>AD-Sync</strong> – manche Felder sind schreibgeschützt.</p>',
        '    <div class="form-grid">',
        '      <div class="field"><label for="pvAdSam">SAM</label><input type="text" id="pvAdSam" readonly></div>',
        '      <div class="field"><label for="pvAdDomain">Domain</label><input type="text" id="pvAdDomain" readonly></div>',
        '      <div class="field field-full"><label for="pvAdLastSync">Letzter Sync</label><input type="text" id="pvAdLastSync" readonly></div>',
        '    </div>',
        '  </div>',
        '  <div id="pvCloudFlagPanel" class="pv-cloud-flag-panel" style="display:none;">',
        '    <p class="hint" style="margin:0 0 8px"><strong>Cloud-Konto</strong> (kein AD-Sync)</p>',
        '  </div>',
        '  <div class="detail-tabs" role="tablist">',
        '    <button type="button" class="detail-tab-btn" role="tab" aria-selected="true" id="pvTabProfil" data-pv-tab="profil">Profil</button>',
        '    <button type="button" class="detail-tab-btn" role="tab" aria-selected="false" id="pvTabLizenzen" data-pv-tab="lizenzen">Lizenzen</button>',
        '    <button type="button" class="detail-tab-btn" role="tab" aria-selected="false" id="pvTabGruppen" data-pv-tab="gruppen">Gruppen</button>',
        '    <button type="button" class="detail-tab-btn" role="tab" aria-selected="false" id="pvTabSchulstruktur" data-pv-tab="schulstruktur">Schulstruktur</button>',
        '  </div>',
        '  <div id="pvPanelProfil" class="tab-panel active" role="tabpanel">',
        '    <p class="hint" id="pvProfileHint" style="margin:0 0 12px;">Felder mit hervorgehobenem Rahmen sind editierbar – Speichern schreibt nach Microsoft Graph. Soll-Kontext kommt aus den Stammdaten.</p>',
        '    <div class="form-grid" id="pvProfileFields"></div>',
        '    <div class="detail-actions" style="margin-top:16px;">',
        '      <button type="button" class="btn btn-success" id="pvBtnSaveBottom"><i class="bi bi-save"></i>Speichern</button>',
        '    </div>',
        '  </div>',
        '  <div id="pvPanelLizenzen" class="tab-panel" role="tabpanel" aria-hidden="true">',
        '    <p id="pvLicHint" class="muted" style="margin:0 0 12px;font-size:0.9em;"></p>',
        '    <div class="form-grid"><div class="field"><label for="pvLicUsageLocation">Nutzungsort</label>',
        '      <div class="pv-lic-usage-row"><input type="text" id="pvLicUsageLocation" maxlength="2" placeholder="AT"><button type="button" class="btn" id="pvLicUsageSave">Speichern</button></div>',
        '    </div></div>',
        '    <p class="pv-lic-section-title">Zugewiesene Lizenzen</p>',
        '    <div class="pv-groups-wrap"><table><thead><tr><th>Lizenz</th><th>SKU</th><th></th></tr></thead><tbody id="pvLicAssignedBody"></tbody></table></div>',
        '    <p class="pv-lic-section-title">Lizenz zuweisen</p>',
        '    <div class="pv-lic-assign-row"><select id="pvLicAssignSelect"><option value="">(Lizenz wählen)</option></select>',
        '      <button type="button" class="btn btn-success" id="pvLicAssignBtn">Zuweisen</button></div>',
        '    <p id="pvLicStatus" class="muted" style="margin:0;font-size:0.88em;"></p>',
        '  </div>',
        '  <div id="pvPanelGruppen" class="tab-panel" role="tabpanel" aria-hidden="true">',
        '    <p class="hint" id="pvGroupsHint" style="margin:0 0 12px;">Gruppe suchen und Person als Mitglied hinzufügen.</p>',
        '    <div class="pv-lic-assign-row"><input type="search" id="pvGroupSearch" placeholder="Gruppenname, Mail, Alias …">',
        '      <button type="button" class="btn" id="pvGroupSearchBtn"><i class="bi bi-search"></i>Suchen</button></div>',
        '    <div id="pvGroupSearchResults" class="pv-group-checklist"><span class="pv-group-checklist-hint">(zuerst suchen)</span></div>',
        '    <div class="pv-lic-assign-row" style="margin-top:8px;">',
        '      <button type="button" class="btn btn-success" id="pvGroupAddBtn">Zu gewählten Gruppen hinzufügen</button>',
        '      <button type="button" class="btn" id="pvGroupsReloadBtn">Neu laden</button></div>',
        '    <p id="pvGroupsProgress" class="muted" style="margin:0 0 10px;font-size:0.9em;"></p>',
        '    <div class="pv-groups-wrap"><table><thead><tr><th>Anzeigename</th><th>E-Mail</th><th>Typ</th><th></th></tr></thead><tbody id="pvGroupsTbody"></tbody></table></div>',
        '  </div>',
        '  <div id="pvPanelSchulstruktur" class="tab-panel" role="tabpanel" aria-hidden="true">',
        '    <p class="hint" id="pvSchulstrukturHint" style="margin:0 0 12px;">Zuordnungen aus den Tenant-Stammdaten und dem Schul-Organigramm.</p>',
        '    <div class="pv-lic-assign-row" style="margin-top:0;margin-bottom:10px;">',
        '      <p id="pvSchulstrukturMeta" class="muted" style="margin:0;font-size:0.9em;flex:1;"></p>',
        '      <button type="button" class="btn" id="pvSchulstrukturReloadBtn">Neu laden</button></div>',
        '    <div id="pvSchulstrukturRoot"></div>',
        '  </div>',
        '</div>'
    ].join('\n');
}

function wireHostOnce(root) {
    if (!root || root.getAttribute(ATTR_WIRED) === '1') return;
    root.setAttribute(ATTR_WIRED, '1');

    const hostApi = {
        toast,
        appendLog: noop,
        clearLog: noop,
        getSelectedUser,
        selectUser,
        mergeUserIntoList,
        updateDetailActionButtons,
        updateStatsPanel: noop,
        updateProgressLine: noop,
        renderUserTree: noop,
        refreshDepartmentFilter: noop,
        refreshLicenseFilter: noop,
        setTab,
        renderProfileTab,
        loadGroupsForSelected,
        renderLicenseTab,
        saveUsersToSession: noop,
        getVisibleRows: function () {
            return pv.loadedUsers.slice();
        },
        refreshUserFromGraph,
        fillUserAdPanels,
        buildAssignableSkuOptions
    };

    initProfileUi(hostApi);
    initLicensePanel(hostApi);
    initGroupsUi(hostApi);
    initSchulstrukturUi(hostApi);

    root.querySelectorAll('[data-pv-tab]').forEach(function (b) {
        b.addEventListener('click', function () {
            setTab(b.getAttribute('data-pv-tab'));
        });
    });

    document.getElementById('pvBtnSave')?.addEventListener('click', function () {
        void saveProfilePatch();
    });
    document.getElementById('pvBtnSaveBottom')?.addEventListener('click', function () {
        void saveProfilePatch();
    });
    document.getElementById('pvBtnCancelEdit')?.addEventListener('click', function () {
        void resetProfileFromGraph();
    });

    const licPanel = document.getElementById('pvPanelLizenzen');
    if (licPanel) {
        licPanel.addEventListener('click', function (ev) {
            const t = ev.target && ev.target.closest ? ev.target.closest('[data-pv-lic-remove]') : null;
            if (!t) return;
            void removeLicense(t.getAttribute('data-pv-lic-remove'));
        });
    }
    document.getElementById('pvLicAssignBtn')?.addEventListener('click', function () {
        void assignSelectedLicense();
    });
    document.getElementById('pvLicUsageSave')?.addEventListener('click', function () {
        void saveUsageLocation();
    });

    document.getElementById('pvGroupSearchBtn')?.addEventListener('click', function () {
        void searchGroupsForAdd();
    });
    document.getElementById('pvGroupSearch')?.addEventListener('keydown', function (ev) {
        if (ev.key === 'Enter') {
            ev.preventDefault();
            void searchGroupsForAdd();
        }
    });
    document.getElementById('pvGroupAddBtn')?.addEventListener('click', function () {
        void addSelectedUserToGroup();
    });
    document.getElementById('pvGroupsReloadBtn')?.addEventListener('click', function () {
        pv.cachedGroupsForSelection = null;
        void loadGroupsForSelected();
    });
    const grpPanel = document.getElementById('pvPanelGruppen');
    if (grpPanel) {
        grpPanel.addEventListener('click', function (ev) {
            const t = ev.target && ev.target.closest ? ev.target.closest('[data-pv-group-remove]') : null;
            if (!t) return;
            void removeUserFromGroup(t.getAttribute('data-pv-group-remove'));
        });
    }
    document.getElementById('pvSchulstrukturReloadBtn')?.addEventListener('click', function () {
        void reloadSchulstrukturTab();
    });
}

/**
 * @param {HTMLElement} hostEl
 * @param {{ userId: string, initialTab?: string, sourceLabel?: string }} opts
 */
export async function mountPersonenDetail(hostEl, opts) {
    if (!hostEl) throw new Error('personen-detail: Host fehlt');
    const userId = String((opts && opts.userId) || '').trim();
    if (!userId) throw new Error('personen-detail: userId fehlt');

    hostEl.innerHTML = buildDetailMarkup();
    wireHostOnce(hostEl);

    pv.loadedUsers = [];
    pv.selectedUserId = null;
    pv.cachedGroupsForSelection = null;
    pv.pendingTabAfterSelect = String((opts && opts.initialTab) || 'profil');
    pv.profileEditMode = true;

    const status = document.createElement('p');
    status.className = 'sd-person-drawer__status';
    status.textContent = 'Lade Person aus Microsoft 365 …';
    hostEl.insertBefore(status, hostEl.firstChild);

    try {
        const token = await getGraphToken();
        const fresh = await refreshUserFromGraph(token, userId);
        if (!fresh || !fresh.id) throw new Error('Benutzer nicht gefunden.');
        const flagged = applyAdFlagsToUsers([fresh]);
        pv.loadedUsers = flagged;
        mergeUserIntoList(flagged[0] || fresh);
        status.remove();
        selectUser(fresh.id);
        void loadSubscribedSkus(token).catch(noop);
        return { userId: fresh.id, user: flagged[0] || fresh };
    } catch (e) {
        status.classList.add('is-err');
        status.textContent = graphErrorFriendly(e) || 'Person konnte nicht geladen werden.';
        throw e;
    }
}

export async function resolveGraphUserIdByEmail(emailRaw) {
    const em = String(emailRaw || '')
        .trim()
        .toLowerCase();
    if (!em || em.indexOf('@') === -1) return '';
    const G = window.ms365GraphUnifiedGroups;
    if (G && typeof G.resolveUserByEmail === 'function') {
        const token = await G.getGraphToken();
        const u = await G.resolveUserByEmail(token, em);
        return u && u.id ? String(u.id) : '';
    }
    const token = await getGraphToken();
    const filter = encodeURIComponent("mail eq '" + em.replace(/'/g, "''") + "' or userPrincipalName eq '" + em.replace(/'/g, "''") + "'");
    const data = await graphJson('GET', '/users?$filter=' + filter + '&$select=id,mail,userPrincipalName&$top=5', token);
    const list = (data && data.value) || [];
    const hit = list.find(function (u) {
        return (
            String(u.mail || '')
                .toLowerCase() === em ||
            String(u.userPrincipalName || '')
                .toLowerCase() === em
        );
    });
    return hit && hit.id ? String(hit.id) : '';
}

export function unmountPersonenDetail(hostEl) {
    if (hostEl) {
        hostEl.removeAttribute(ATTR_WIRED);
        hostEl.replaceChildren();
    }
    pv.selectedUserId = null;
    pv.loadedUsers = [];
    pv.cachedGroupsForSelection = null;
}

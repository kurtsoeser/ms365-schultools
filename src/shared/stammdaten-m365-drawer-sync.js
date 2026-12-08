/**
 * Sync-/Import-Aktionen für den Stammdaten-M365-Drawer.
 * Nutzt Adapter.getExpectedMemberEmails und Graph Unified Groups.
 */
import { reconcileSammelgruppe } from './student-class-lifecycle.js';
import { createMembershipReview } from './membership-review-ui.js';
import { openMembershipImportDialog } from './membership-import-ui.js';

function normEmail(v) {
    return String(v ?? '')
        .trim()
        .toLowerCase();
}

function memberEmailFromGraph(m) {
    const mail = normEmail(m && m.mail);
    if (mail.indexOf('@') !== -1) return mail;
    const upn = normEmail(m && m.userPrincipalName);
    return upn.indexOf('@') !== -1 ? upn : '';
}

function gd() {
    return typeof window !== 'undefined' ? window.ms365GroupDetail : null;
}

function gug() {
    return typeof window !== 'undefined' ? window.ms365GraphUnifiedGroups : null;
}

function liveApi() {
    return typeof window !== 'undefined' ? window.ms365SlgLiveDetails : null;
}

function reviewPanelMarkup() {
    return (
        '<div id="slgDeviationPanel" class="slg-deviation-panel" hidden aria-live="polite">' +
        '<div class="slg-deviation-panel__head">' +
        '<h3 id="slgDeviationTitle" class="slg-deviation-panel__title">Abgleich</h3>' +
        '<div class="slg-deviation-panel__head-actions">' +
        '<button type="button" class="btn btn-sm" id="slgMrReload"><i class="bi bi-arrow-clockwise"></i>Aktualisieren</button>' +
        '<button type="button" class="btn btn-sm" id="slgDeviationClose" title="Panel schließen"><i class="bi bi-x-lg"></i>Schließen</button>' +
        '</div></div>' +
        '<p id="slgDeviationSummary" class="muted slg-deviation-panel__summary"></p>' +
        '<div id="slgDeviationActions" class="slg-deviation-panel__actions" hidden aria-hidden="true">' +
        '<button type="button" class="btn btn-sm btn-success" id="slgMrAddToGroup" data-mr-action="add-to-group">In Gruppe aufnehmen</button>' +
        '<button type="button" class="btn btn-sm" id="slgMrImportLocal" data-mr-action="import-local" hidden>In Stammdaten übernehmen</button>' +
        '<button type="button" class="btn btn-sm btn-ghost gd-btn-danger" id="slgMrRemoveFromGroup" data-mr-action="remove-from-group">Aus Gruppe entfernen</button>' +
        '</div>' +
        '<div id="slgDeviationBody" class="slg-deviation-panel__body"></div>' +
        '</div>'
    );
}

/**
 * @param {{
 *   adapter: object,
 *   getGroupId: () => string,
 *   toast: (msg: string) => void,
 *   dlgConfirm: (msg: string, opts?: object) => Promise<boolean>,
 *   host: HTMLElement
 * }} ctx
 */
export function createDrawerSyncController(ctx) {
    const adapter = ctx.adapter || {};
    const toast = typeof ctx.toast === 'function' ? ctx.toast : function () {};
    const dlgConfirm =
        typeof ctx.dlgConfirm === 'function'
            ? ctx.dlgConfirm
            : function (msg) {
                  return Promise.resolve(window.confirm(String(msg || '')));
              };
    const getGroupId =
        typeof ctx.getGroupId === 'function'
            ? ctx.getGroupId
            : function () {
                  return '';
              };

    /** @type {{ gid: string, label: string, joinEmails: string[], leaveEmails: string[], stayCount: number }|null} */
    let syncPreviewState = null;
    /** @type {ReturnType<typeof createMembershipReview>|null} */
    let membershipReview = null;

    function appendSyncLog(msg, kind) {
        const el = document.getElementById('slgSyncLog');
        if (!el) return;
        const line = document.createElement('div');
        if (kind === 'ok') line.style.color = 'var(--ok2, #0f7b4c)';
        if (kind === 'err') line.style.color = 'var(--danger1, #c0392b)';
        if (kind === 'warn') line.style.color = '#b45309';
        line.textContent = String(msg || '');
        el.appendChild(line);
        el.scrollTop = el.scrollHeight;
    }

    function clearSyncLog() {
        const el = document.getElementById('slgSyncLog');
        if (el) el.replaceChildren();
    }

    function hideSyncPreview() {
        syncPreviewState = null;
        const G = gd();
        if (G && typeof G.setSyncPreviewVisible === 'function') G.setSyncPreviewVisible(false);
        else {
            const el = document.getElementById('slgSyncPreview');
            if (el) el.hidden = true;
        }
    }

    function showSyncPreview(state) {
        syncPreviewState = state;
        const G = gd();
        if (G && typeof G.fillSyncPreviewLines === 'function') {
            G.fillSyncPreviewLines(state.joinEmails.length, state.leaveEmails.length, state.stayCount);
        }
        if (G && typeof G.setSyncPreviewVisible === 'function') G.setSyncPreviewVisible(true);
        else {
            const el = document.getElementById('slgSyncPreview');
            if (el) el.hidden = false;
        }
        if (G && typeof G.setSyncLogVisible === 'function') G.setSyncLogVisible(true);
    }

    async function expectedEmails() {
        if (typeof adapter.getExpectedMemberEmails !== 'function') return [];
        const list = await adapter.getExpectedMemberEmails();
        const out = [];
        const seen = new Set();
        (Array.isArray(list) ? list : []).forEach(function (em) {
            const n = normEmail(em);
            if (!n || n.indexOf('@') === -1 || seen.has(n)) return;
            seen.add(n);
            out.push(n);
        });
        return out;
    }

    function syncLabel() {
        return String(adapter.title || adapter.syncLabel || 'Mitglieder').trim() || 'Mitglieder';
    }

    function importKind() {
        const raw = String(adapter.importKind || '').toLowerCase();
        if (raw === 'schueler' || raw === 'students') return 'schueler';
        if (raw === 'verwaltung' || raw === 'admin') return 'verwaltung';
        if (raw === 'lehrer' || raw === 'teachers' || raw === 'kv') return 'lehrer';
        return '';
    }

    async function computeSyncDiff(token, gid, emails) {
        const G = gug();
        let joinEmails = emails.slice();
        let leaveEmails = [];
        if (!G || typeof G.fetchGroupMembers !== 'function') {
            return { joinEmails: joinEmails, leaveEmails: leaveEmails, stayCount: 0, aborted: false };
        }
        const mem = await G.fetchGroupMembers(token, gid);
        const current = (mem.items || [])
            .map(memberEmailFromGraph)
            .filter(function (em) {
                return em.indexOf('@') !== -1;
            });
        const rec = reconcileSammelgruppe(emails, current);
        joinEmails = rec.join;
        leaveEmails = rec.leave;
        return {
            joinEmails: joinEmails,
            leaveEmails: leaveEmails,
            stayCount: Math.max(0, emails.length - joinEmails.length),
            aborted: false
        };
    }

    async function runSyncPreview() {
        const gid = String(getGroupId() || '').trim();
        if (!gid) {
            toast('Zuerst eine Gruppe mit Microsoft 365 verknüpfen oder anlegen.');
            return;
        }
        const G = gug();
        if (!G || typeof G.getGraphToken !== 'function') {
            toast('Microsoft Graph ist nicht verfügbar.');
            return;
        }
        const emails = await expectedEmails();
        if (!emails.length) {
            toast('Keine E-Mails in den Stammdaten für diese Gruppe.');
            return;
        }
        clearSyncLog();
        appendSyncLog('Prüfen: ' + syncLabel() + ' (' + emails.length + ' Adressen) …', '');
        try {
            const token = await G.getGraphToken();
            const diff = await computeSyncDiff(token, gid, emails);
            if (diff.aborted) return;
            const allowLeaveEl = document.getElementById('slgSyncAllowLeave');
            const allowLeave = !!(allowLeaveEl && allowLeaveEl.checked);
            let leaveEmails = diff.leaveEmails;
            if (leaveEmails.length && !allowLeave) {
                appendSyncLog(
                    'Entfernen in der Vorschau ausgeblendet (' +
                        leaveEmails.length +
                        '): unter Synchronisationseinstellungen aktivieren.',
                    ''
                );
                leaveEmails = [];
            }
            appendSyncLog(
                'Vorschau: +' + diff.joinEmails.length + ' / −' + leaveEmails.length + ' (noch keine Graph-Änderungen).',
                'ok'
            );
            showSyncPreview({
                gid: gid,
                label: syncLabel(),
                joinEmails: diff.joinEmails,
                leaveEmails: leaveEmails,
                stayCount: diff.stayCount
            });
            if (!diff.joinEmails.length && !leaveEmails.length) {
                toast('Keine Änderungen gegenüber den Stammdaten.');
            }
        } catch (e) {
            appendSyncLog('Abbruch: ' + ((e && e.message) || e), 'err');
            toast('Fehler: ' + ((e && e.message) || e));
            hideSyncPreview();
        }
    }

    async function runSyncApply() {
        if (!syncPreviewState) {
            toast('Zuerst „Änderungen prüfen“.');
            return;
        }
        const state = syncPreviewState;
        const gid = state.gid;
        let joinEmails = state.joinEmails.slice();
        let leaveEmails = state.leaveEmails.slice();
        const label = state.label;
        hideSyncPreview();
        appendSyncLog('Übernehmen: +' + joinEmails.length + ' / −' + leaveEmails.length + ' …', '');
        const G = gug();
        if (!G) {
            toast('Microsoft Graph ist nicht verfügbar.');
            return;
        }
        try {
            const token = await G.getGraphToken();
            const allowLeaveEl = document.getElementById('slgSyncAllowLeave');
            const allowLeave = !!(allowLeaveEl && allowLeaveEl.checked);
            if (leaveEmails.length && !allowLeave) {
                appendSyncLog(
                    'Leave übersprungen (' + leaveEmails.length + '): Entfernen in den Synchronisationseinstellungen nicht aktiv.',
                    ''
                );
                leaveEmails = [];
            }
            if (joinEmails.length && typeof G.syncEmailsToGroup === 'function') {
                const r = await G.syncEmailsToGroup(token, gid, joinEmails, label, appendSyncLog);
                appendSyncLog(
                    'Aufnehmen: neu ' + r.ok + ', übersprungen ' + r.skip + ', Fehler ' + r.fail + '.',
                    'ok'
                );
            }
            if (leaveEmails.length && typeof G.removeEmailsFromGroup === 'function') {
                const r = await G.removeEmailsFromGroup(token, gid, leaveEmails, label, appendSyncLog);
                appendSyncLog(
                    'Entfernen: ' + r.ok + ' OK, übersprungen ' + r.skip + ', Fehler ' + r.fail + '.',
                    'ok'
                );
            }
            if (!joinEmails.length && !leaveEmails.length) {
                appendSyncLog('Keine Änderungen gegenüber den Stammdaten.', 'ok');
            }
            if (typeof adapter.ensureDirektionOwners === 'function') {
                try {
                    await adapter.ensureDirektionOwners(token, gid);
                } catch {
                    /* optional */
                }
            }
            const live = liveApi();
            if (live && typeof live.invalidateMembership === 'function') live.invalidateMembership();
            if (live && typeof live.loadMembers === 'function') await live.loadMembers();
            if (typeof adapter.onChanged === 'function') adapter.onChanged();
            toast('Änderungen übernommen.');
        } catch (e) {
            appendSyncLog('Abbruch: ' + ((e && e.message) || e), 'err');
            toast('Fehler: ' + ((e && e.message) || e));
        }
    }

    async function runImportMembers() {
        const gid = String(getGroupId() || '').trim();
        if (!gid) {
            toast('Zuerst eine Gruppe mit Microsoft 365 verknüpfen oder anlegen.');
            return;
        }
        const kind = importKind();
        if (!kind) {
            toast('Mitglieder einlesen ist für diese Gruppe nicht eingerichtet.');
            return;
        }
        const G = gug();
        if (!G || typeof G.getGraphToken !== 'function' || typeof G.fetchGroupMembers !== 'function') {
            toast('Microsoft Graph ist nicht verfügbar.');
            return;
        }
        try {
            const token = await G.getGraphToken();
            const mem = await G.fetchGroupMembers(token, gid);
            const emails = [];
            const seen = new Set();
            (mem.items || []).forEach(function (m) {
                const em = memberEmailFromGraph(m);
                if (!em || seen.has(em)) return;
                seen.add(em);
                emails.push(em);
            });
            if (!emails.length) {
                toast('Keine Mitglieder mit E-Mail in der verknüpften Gruppe gefunden.');
                return;
            }
            await openMembershipImportDialog({
                kind: kind,
                emails: emails,
                getGraphToken: function () {
                    return G.getGraphToken();
                },
                loadSettings: function () {
                    return typeof window.ms365TenantSettingsLoad === 'function'
                        ? window.ms365TenantSettingsLoad()
                        : null;
                },
                saveSettings: function (settings) {
                    if (typeof window.ms365TenantSettingsSave === 'function') {
                        window.ms365TenantSettingsSave(settings);
                    }
                },
                toast: toast,
                dlgConfirm: dlgConfirm,
                onApplied: function () {
                    if (typeof adapter.onChanged === 'function') adapter.onChanged();
                }
            });
        } catch (e) {
            toast('Fehler: ' + ((e && e.message) || e));
        }
    }

    function ensureReviewPanel(host) {
        if (document.getElementById('slgDeviationPanel')) return;
        if (!host) return;
        const syncCard = host.querySelector('#slgSyncTrustHost');
        const wrap = document.createElement('div');
        wrap.innerHTML = reviewPanelMarkup();
        const panel = wrap.firstElementChild;
        if (!panel) return;
        if (syncCard && syncCard.parentNode) {
            syncCard.parentNode.insertBefore(panel, syncCard.nextSibling);
        } else {
            host.appendChild(panel);
        }
    }

    function ensureMembershipReview() {
        if (membershipReview) return membershipReview;
        ensureReviewPanel(ctx.host);
        if (!document.getElementById('slgDeviationPanel')) return null;
        const G = gug();
        membershipReview = createMembershipReview({
            // Review-Button wird über group-detail → onMembershipReview ausgelöst (kein Doppel-Bind).
            ids: { reviewBtn: 'sdM365DrawerReviewBtnUnused' },
            toast: toast,
            dlgConfirm: dlgConfirm,
            getGraphToken: function () {
                if (!G || typeof G.getGraphToken !== 'function') {
                    return Promise.reject(new Error('Graph nicht verfügbar'));
                }
                return G.getGraphToken();
            },
            getGroupId: function () {
                return String(getGroupId() || '').trim();
            },
            getLocalEmails: function () {
                return expectedEmails();
            },
            getActiveReviewKey: function () {
                return 'drawer';
            },
            getReviewTitle: function () {
                return syncLabel() + ' – Abgleich';
            },
            syncLabel: syncLabel,
            live: liveApi(),
            openImport: importKind()
                ? async function (emails) {
                      return openMembershipImportDialog({
                          kind: importKind(),
                          emails: emails,
                          getGraphToken: function () {
                              return gug().getGraphToken();
                          },
                          loadSettings: function () {
                              return typeof window.ms365TenantSettingsLoad === 'function'
                                  ? window.ms365TenantSettingsLoad()
                                  : null;
                          },
                          saveSettings: function (settings) {
                              if (typeof window.ms365TenantSettingsSave === 'function') {
                                  window.ms365TenantSettingsSave(settings);
                              }
                          },
                          toast: toast,
                          dlgConfirm: dlgConfirm,
                          onApplied: function () {
                              if (typeof adapter.onChanged === 'function') adapter.onChanged();
                          }
                      });
                  }
                : undefined,
            onAfterChange: function () {
                if (typeof adapter.onChanged === 'function') adapter.onChanged();
            }
        });
        membershipReview.wire();
        return membershipReview;
    }

    async function runMembershipReview() {
        const mr = ensureMembershipReview();
        if (!mr) {
            toast('Abgleich-Ansicht konnte nicht geöffnet werden.');
            return;
        }
        await mr.loadReview('drawer');
    }

    return {
        onSyncPreview: runSyncPreview,
        onSyncApply: runSyncApply,
        onSyncCancel: hideSyncPreview,
        onImportMembers: runImportMembers,
        onMembershipReview: runMembershipReview,
        dispose: function () {
            syncPreviewState = null;
            membershipReview = null;
        }
    };
}

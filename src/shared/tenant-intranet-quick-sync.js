/**
 * Stammdaten: zentrale Intranet-Site-URL (Stammdaten) + Schnell-Buttons in Listen-Tabs.
 */
import {
    isIntranetExportAllowed,
    isSpoManualBackupAllowed,
    localFirstStatusMessage,
    applyLocalFirstIntranetUi
} from './stammdaten-local-first.js';
import {
    DEFAULT_INTRANET_LIST_TITLES,
    INTRANET_LIST_KIND_OPTIONS,
    resolveIntranetListTitle
} from './intranet-list-title-logic.js';
import {
    readIntranetSiteUrl,
    readIntranetListTitlesForUi,
    restoreIntranetListTitlesToTenantFields,
    runQuickIntranetSync,
    syncIntranetListTitlesToMounts,
    writeIntranetListTitles,
    writeIntranetSiteUrl
} from './stammdaten-intranet-listen-ui.js';
import { buildIntranetListCreationPlan, createEmptyIntranetLists } from './stammdaten-intranet-list-provision.js';
import { mountTenantItLibraryEmbeddedUi } from './tenant-it-library-embedded-ui.js';
import {
    refreshIntranetListOpenLinks,
    saveIntranetListLink,
    showIntranetSyncToast,
    wrapIntranetSyncButtons
} from './tenant-intranet-list-links.js';
import { refreshStammdatenSetupNavAvailability } from './tenant-stammdaten-setup-nav.js';

function toast(m) {
    if (typeof window.ms365ToastOrAlert === 'function') window.ms365ToastOrAlert(m);
    else window.alert(m);
}

function loadSiteUrlIntoField() {
    const input = document.getElementById('tenantIntranetSiteUrl');
    if (!input || String(input.value || '').trim()) return;
    const saved = readIntranetSiteUrl();
    if (saved) input.value = saved;
}

function bindSiteUrlField() {
    const input = document.getElementById('tenantIntranetSiteUrl');
    if (!input || input.dataset.intranetSiteBound === '1') return;
    input.dataset.intranetSiteBound = '1';
    let timer = null;
    input.addEventListener('input', function () {
        if (timer) clearTimeout(timer);
        timer = setTimeout(function () {
            writeIntranetSiteUrl(String(input.value || '').trim());
        }, 400);
    });
    input.addEventListener('change', function () {
        writeIntranetSiteUrl(String(input.value || '').trim());
    });
}

const KIND_TO_INPUT_ID = {
    schueler: 'tenantIntranetListSchueler',
    faecher: 'tenantIntranetListFaecher',
    fachgruppen: 'tenantIntranetListFachgruppen',
    arges: 'tenantIntranetListArges',
    klassen: 'tenantIntranetListKlassen',
    lehrer: 'tenantIntranetListLehrer',
    lehrerJeKlasse: 'tenantIntranetListLehrerJeKlasse'
};

function inputForKind(kind) {
    const id = KIND_TO_INPUT_ID[kind];
    return id ? document.getElementById(id) : null;
}

function flushListTitleInput(kind) {
    if (!kind) return;
    const input = inputForKind(kind);
    if (!input) return;
    const v = String(input.value || '').trim();
    writeIntranetListTitles({ [kind]: v });
    syncIntranetListTitlesToMounts();
}

function bindIntranetListTitleRows() {
    INTRANET_LIST_KIND_OPTIONS.forEach(function (opt) {
        const kind = opt.kind;
        const input = inputForKind(kind);
        if (!input || input.dataset.intranetListTitleBound === '1') return;
        input.dataset.intranetListTitleBound = '1';
        const def = DEFAULT_INTRANET_LIST_TITLES[kind] || '';
        if (!input.placeholder && def) input.placeholder = def;
        let timer = null;
        input.addEventListener('input', function () {
            const stored = String(input.value || '').trim();
            const effective = resolveIntranetListTitle(kind, stored);
            input.title = stored ? 'Sync: „' + effective + '“' : 'Standard, wenn leer: „' + def + '“';
            if (timer) clearTimeout(timer);
            timer = setTimeout(function () {
                flushListTitleInput(kind);
            }, 400);
        });
        input.addEventListener('change', function () {
            flushListTitleInput(kind);
        });
    });
}

function bindQuickSyncButtons() {
    document.querySelectorAll('[data-tenant-intranet-sync]').forEach(function (btn) {
        if (btn.dataset.intranetSyncBound === '1') return;
        btn.dataset.intranetSyncBound = '1';
        btn.addEventListener('click', function () {
            if (!isIntranetExportAllowed()) {
                toast(localFirstStatusMessage());
                return;
            }
            const kind = String(btn.getAttribute('data-tenant-intranet-sync') || '').trim();
            const prevLabel = btn.innerHTML;
            btn.disabled = true;
            runQuickIntranetSync(kind)
                .then(function (result) {
                    if (!result) return;
                    if (result.webUrl) {
                        saveIntranetListLink(result.kind, {
                            url: result.webUrl,
                            title: result.listTitle,
                            count: result.count
                        });
                        refreshIntranetListOpenLinks();
                    }
                    showIntranetSyncToast(result.listTitle, result.count, !!result.webUrl);
                })
                .catch(function (e) {
                    toast(e && e.message ? e.message : String(e));
                })
                .finally(function () {
                    btn.disabled = false;
                    btn.innerHTML = prevLabel;
                });
        });
    });
}

function setIntranetSiteStatus(text, tone) {
    const status = document.getElementById('tenantIntranetSiteStatus');
    if (!status) return;
    status.textContent = text || '';
    status.dataset.tone = tone || '';
}

function confirmListCreation(message) {
    if (typeof window.ms365AppDialogConfirm === 'function') {
        return window.ms365AppDialogConfirm(message, {
            title: 'SharePoint-Listen anlegen',
            confirmLabel: 'Listen anlegen',
            cancelLabel: 'Abbrechen'
        });
    }
    return Promise.resolve(window.confirm(message));
}

function bindCreateIntranetListsButton() {
    const button = document.getElementById('tenantIntranetListsCreate');
    if (!button || button.dataset.bound === '1') return;
    button.dataset.bound = '1';
    button.addEventListener('click', async function () {
        if (!isIntranetExportAllowed()) {
            toast(localFirstStatusMessage());
            return;
        }
        const webUrl = readIntranetSiteUrl();
        if (!webUrl) {
            setIntranetSiteStatus('Bitte zuerst die SharePoint-Website eintragen.', 'warn');
            return;
        }

        const titles = readIntranetListTitlesForUi();
        let plan;
        try {
            plan = buildIntranetListCreationPlan(titles);
        } catch (error) {
            setIntranetSiteStatus(error && error.message ? error.message : String(error), 'warn');
            return;
        }
        const names = plan.map(function (list) {
            return '• ' + list.title;
        });
        const previousLabel = button.innerHTML;
        button.disabled = true;
        try {
            const confirmed = await confirmListCreation(
                'Fehlende SharePoint-Listen auf dieser Website anlegen?\n\n' +
                    webUrl +
                    '\n\n' +
                    names.join('\n') +
                    '\n\nVorhandene Listen bleiben unverändert. Die neuen Listen sind leer; es werden keine Stammdaten übertragen.'
            );
            if (!confirmed) return;

            writeIntranetSiteUrl(webUrl);
            writeIntranetListTitles(titles);
            syncIntranetListTitlesToMounts();
            button.innerHTML = '<i class="bi bi-arrow-repeat" aria-hidden="true"></i> Anlegen …';
            setIntranetSiteStatus('Prüfe Website und lege fehlende Listen an …', 'pending');
            const outcome = await createEmptyIntranetLists(webUrl, titles);
            let createdCount = 0;
            outcome.results.forEach(function (result) {
                if (result.created) createdCount += 1;
                if (result.webUrl) {
                    saveIntranetListLink(result.kind, {
                        url: result.webUrl,
                        title: result.title,
                        count: result.created ? 0 : undefined
                    });
                }
            });
            refreshIntranetListOpenLinks();
            writeIntranetSiteUrl(webUrl);
            try {
                localStorage.setItem('ms365-onboarding-sharepoint-verified-v1', '1');
                localStorage.setItem('ms365-onboarding-lists-verified-v1', '1');
            } catch {
                /* ignore */
            }
            const existingCount = outcome.results.length - createdCount;
            setIntranetSiteStatus(
                createdCount
                    ? createdCount + ' Liste' + (createdCount === 1 ? '' : 'n') + ' angelegt; ' +
                          existingCount + ' bereits vorhanden.'
                    : 'Alle ' + existingCount + ' Listen sind bereits vorhanden; nichts geändert.',
                'ok'
            );
        } catch (error) {
            setIntranetSiteStatus(
                'Anlegen fehlgeschlagen: ' + (error && error.message ? error.message : String(error)),
                'error'
            );
        } finally {
            button.disabled = false;
            button.innerHTML = previousLabel;
        }
    });
}

export function mountTenantIntranetQuickSync() {
    loadSiteUrlIntoField();
    bindSiteUrlField();
    restoreIntranetListTitlesToTenantFields();
    bindIntranetListTitleRows();
    syncIntranetListTitlesToMounts();
    wrapIntranetSyncButtons();
    bindQuickSyncButtons();
    bindCreateIntranetListsButton();
    applyLocalFirstIntranetUi(document);

    const itManual = isSpoManualBackupAllowed();
    const intranetOk = isIntranetExportAllowed();
    const itHost = document.getElementById('tenantItLibraryPanel');
    const setup = document.getElementById('tenantStammdatenSetup');
    const activePane = setup ? String(setup.getAttribute('data-active-pane') || '') : '';

    if (itManual) {
        mountTenantItLibraryEmbeddedUi();
        document.querySelectorAll('[data-local-first-hide="spo"]').forEach(function (el) {
            el.hidden = false;
            el.removeAttribute('aria-hidden');
        });
        // Pane-Switcher steuert Sichtbarkeit – IT-Panel nur zeigen, wenn aktiv.
        if (itHost && activePane !== 'spo-it') {
            itHost.hidden = true;
            itHost.setAttribute('aria-hidden', 'true');
        }
    } else {
        document.querySelectorAll('[data-local-first-hide="spo"]').forEach(function (el) {
            el.hidden = true;
            el.setAttribute('aria-hidden', 'true');
        });
        if (itHost) {
            itHost.hidden = true;
            itHost.setAttribute('aria-hidden', 'true');
        }
    }
    refreshStammdatenSetupNavAvailability();

    if (!intranetOk) {
        const spoStatus = document.getElementById('stammdatenSpoSyncStatus');
        if (spoStatus && !itManual) spoStatus.textContent = localFirstStatusMessage();
        const banner = document.getElementById('tenantLocalFirstBanner');
        if (banner) {
            banner.hidden = true;
            banner.textContent = '';
        }
    }
}

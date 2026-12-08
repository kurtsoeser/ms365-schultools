/**
 * SharePoint: Krankmeldungen-Liste anlegen.
 */
import {
    LIST_TITLES,
    MELDUNGEN_COLUMNS,
    REQUIRED_COLUMNS,
    toGraphColumnBody
} from '../krankmeldung/krankmeldung-schema.js';
import {
    resolveSchoolToolSiteUrl,
    patchSchoolToolSitesSetup,
    suggestPrimarySiteUrl
} from '../../shared/school-tool-sites.js';

const SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Sites.ReadWrite.All'
];

const SETTINGS_KEY = 'ms365-krankmeldung-sp-settings-v1';

function G() {
    const api = window.ms365SpoGraph;
    if (!api) throw new Error('SharePoint-Graph-Hilfen nicht geladen (spo-graph-shared).');
    return api;
}

function $(id) {
    return document.getElementById(id);
}

function log(msg) {
    const el = $('spkmLog');
    if (!el) return;
    el.textContent += (el.textContent ? '\n' : '') + msg;
    el.scrollTop = el.scrollHeight;
}

function toast(m) {
    if (typeof window.ms365ToastOrAlert === 'function') window.ms365ToastOrAlert(m);
    else window.alert(m);
}

function loadSettings() {
    try {
        const raw = localStorage.getItem(SETTINGS_KEY);
        return raw ? JSON.parse(raw) : {};
    } catch {
        return {};
    }
}

function saveSettings(partial) {
    const next = { ...loadSettings(), ...partial };
    if (Object.prototype.hasOwnProperty.call(partial || {}, 'siteUrl')) {
        try {
            patchSchoolToolSitesSetup({
                planerSiteUrls: { krankmeldung: String(partial.siteUrl || '').trim() }
            });
        } catch {
            /* ignore */
        }
    }
    localStorage.setItem(SETTINGS_KEY, JSON.stringify(next));
    return next;
}

async function ensureToken() {
    return await G().getGraphToken(SCOPES);
}

async function findListByTitle(token, siteId, listTitle) {
    const title = String(listTitle || '').trim();
    const path =
        G().graphPathSite(siteId) +
        '/lists?$filter=' +
        encodeURIComponent("displayName eq '" + title.replace(/'/g, "''") + "'") +
        '&$select=id,displayName,webUrl';
    const data = await G().graphJson('GET', path, token, undefined, 'v1.0');
    return ((data && data.value) || [])[0] || null;
}

function sameChoiceSet(a, b) {
    const left = (Array.isArray(a) ? a : []).map((x) => String(x)).sort();
    const right = (Array.isArray(b) ? b : []).map((x) => String(x)).sort();
    if (left.length !== right.length) return false;
    return left.every((v, i) => v === right[i]);
}

async function addMissingColumns(siteId, listId, token, defs, write, siteWebUrl, listTitle) {
    const g = G();
    if (typeof g.addMissingColumnsPreferSpo === 'function') {
        return g.addMissingColumnsPreferSpo({
            siteId,
            listId,
            graphToken: token,
            defs,
            siteWebUrl: siteWebUrl || '',
            listTitle: listTitle || '',
            write,
            toBody: toGraphColumnBody,
            updateChoices: true,
            skipTitleIfExists: true
        });
    }
    const colsPath = g.graphPathSite(siteId) + '/lists/' + encodeURIComponent(listId) + '/columns?$top=200';
    const colsData = await g.graphJson('GET', colsPath, token, undefined, 'v1.0');
    const existingCols = (colsData && colsData.value) || [];
    const byName = new Map(
        existingCols
            .map((c) => [String((c && c.name) || '').trim(), c])
            .filter((pair) => pair[0])
    );
    const base = g.graphPathSite(siteId) + '/lists/' + encodeURIComponent(listId) + '/columns';
    let added = 0;
    let updated = 0;
    for (let i = 0; i < defs.length; i++) {
        const def = defs[i];
        const existing = byName.get(def.name);
        if (!existing) {
            await g.graphJson('POST', base, token, toGraphColumnBody(def), 'v1.0');
            added++;
            write('  + Spalte ' + def.name);
            await g.sleep(120);
            continue;
        }
        if (def.choice && existing.id) {
            const current = (existing.choice && existing.choice.choices) || [];
            const wanted = def.choice.choices || [];
            if (!sameChoiceSet(current, wanted)) {
                await g.graphJson(
                    'PATCH',
                    base + '/' + encodeURIComponent(existing.id),
                    token,
                    { choice: { allowTextEntry: false, choices: [...wanted] } },
                    'v1.0'
                );
                updated++;
                write('  ~ Choice-Spalte ' + def.name + ' aktualisiert');
                await g.sleep(120);
            }
        }
    }
    return { added, updated };
}

async function ensureList(token, siteId, title, columnDefs, write, siteWebUrl) {
    let list = await findListByTitle(token, siteId, title);
    if (!list || !list.id) {
        write('Erstelle Liste „' + title + '" …');
        const g = G();
        let listId = '';
        let webUrl = '';
        if (typeof g.createGenericListPreferGraph === 'function') {
            const created = await g.createGenericListPreferGraph(
                siteId,
                siteWebUrl || '',
                token,
                title,
                '',
                write
            );
            listId = created && created.id ? String(created.id) : '';
            webUrl = created && created.webUrl ? String(created.webUrl) : '';
        } else {
            const created = await g.graphJson(
                'POST',
                g.graphPathSite(siteId) + '/lists',
                token,
                { displayName: title, list: { template: 'genericList' } },
                'v1.0'
            );
            listId = created && created.id ? String(created.id) : '';
            webUrl = created && created.webUrl ? String(created.webUrl) : '';
        }
        if (!listId) throw new Error('Listen-ID fehlt für „' + title + '“.');
        list = { id: listId, displayName: title, webUrl: webUrl };
        write('Liste angelegt: ' + (list.webUrl || listId));
    } else {
        write('Liste „' + title + '" bereits vorhanden.');
    }
    write('Prüfe Spalten für „' + title + '" …');
    const result = await addMissingColumns(
        siteId,
        list.id,
        token,
        columnDefs,
        write,
        siteWebUrl || '',
        title
    );
    const parts = [];
    if (result.added) parts.push(result.added + ' Spalte(n) ergänzt');
    if (result.updated) parts.push(result.updated + ' Choice-Spalte(n) aktualisiert');
    write(parts.length ? parts.join(', ') + '.' : 'Spalten vollständig.');
    return list;
}

export async function createKrankmeldungList(webUrl, logFn) {
    const write = typeof logFn === 'function' ? logFn : log;
    const url = String(webUrl || '').trim();
    if (!url) throw new Error('Bitte die Adresse der SharePoint-Website eintragen.');
    const token = await ensureToken();
    write('Löse Website auf …');
    const site = await G().resolveSiteFromWebUrl(token, url);
    const siteId = site && site.id ? String(site.id) : '';
    if (!siteId) throw new Error('Site-ID fehlt.');
    write('Site: ' + (site.displayName || siteId));
    const settings = loadSettings();
    const title = settings.listMeldungen || LIST_TITLES.meldungen;
    const list = await ensureList(token, siteId, title, MELDUNGEN_COLUMNS, write, url);
    saveSettings({ siteUrl: url });
    return { siteId, list: { id: list.id, webUrl: list.webUrl || '' } };
}

document.addEventListener('DOMContentLoaded', () => {
    const urlEl = $('spkmSiteUrl');
    const listEl = $('spkmListName');
    const settings = loadSettings();
    if (urlEl && !String(urlEl.value || '').trim()) {
        urlEl.value =
            settings.siteUrl ||
            resolveSchoolToolSiteUrl('krankmeldung') ||
            suggestPrimarySiteUrl() ||
            '';
    }
    if (listEl && !String(listEl.value || '').trim()) {
        listEl.value = settings.listMeldungen || LIST_TITLES.meldungen;
    }

    $('spkmBtnSaveSettings')?.addEventListener('click', () => {
        saveSettings({
            siteUrl: String((urlEl && urlEl.value) || '').trim(),
            listMeldungen: String((listEl && listEl.value) || '').trim()
        });
        toast('Einstellungen gespeichert.');
    });

    const run = $('spkmBtnRun');
    if (run) {
        run.addEventListener('click', () => {
            saveSettings({
                siteUrl: String((urlEl && urlEl.value) || '').trim(),
                listMeldungen: String((listEl && listEl.value) || '').trim()
            });
            if ($('spkmLog')) $('spkmLog').textContent = '';
            run.disabled = true;
            createKrankmeldungList(String((urlEl && urlEl.value) || '').trim(), log)
                .then(() => toast('Krankmeldungen-Liste angelegt bzw. geprüft.'))
                .catch((e) => {
                    log('FEHLER: ' + (e && e.message ? e.message : String(e)));
                    toast('Fehler: ' + (e && e.message ? e.message : e));
                })
                .finally(() => {
                    run.disabled = false;
                });
        });
    }

    $('spkmBtnProbe')?.addEventListener('click', () => {
        ensureToken()
            .then((token) => G().resolveSiteFromWebUrl(token, String((urlEl && urlEl.value) || '').trim()))
            .then((site) => toast('Site OK: ' + (site.displayName || site.id)))
            .catch((e) => toast('Fehler: ' + (e && e.message ? e.message : e)));
    });

    void REQUIRED_COLUMNS;
});

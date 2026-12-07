/**
 * Suche/Filter/Tabelle/Stats (Analyse 02 Phase B).
 */
import { pv } from './personen-verwaltung-state.js';
import {
    norm,
    compareStrings,
    readSortFromSelect,
    userTypeLabel,
    userLicenseSummary,
    Lic
} from './personen-verwaltung-logic.js';


/** @type {any} */
let host = null;

export function init(a) {
    host = a;
}

export function getVisibleRows() {
    const filterInp = document.getElementById('pvFilterText');
    const q = filterInp && filterInp.value ? norm(filterInp.value) : '';

    const typeSel = document.getElementById('pvFilterUserType');
    const typeVal = typeSel && typeSel.value ? String(typeSel.value) : '';

    const accSel = document.getElementById('pvFilterAccount');
    const accVal = accSel && accSel.value !== '' ? String(accSel.value) : '';

    const depSel = document.getElementById('pvFilterDepartment');
    const depVal = depSel && depSel.value ? String(depSel.value) : '';

    const licSel = document.getElementById('pvFilterLicense');
    const licVal = licSel && licSel.value ? String(licSel.value) : '';

    const adSel = document.getElementById('pvFilterAdSync');
    const adVal = adSel && adSel.value ? String(adSel.value) : '';

    let rows = pv.loadedUsers.slice();

    if (typeVal) {
        rows = rows.filter(function (u) {
            return String(u.userType || '') === typeVal;
        });
    }

    if (accVal === '1') {
        rows = rows.filter(function (u) {
            return u.accountEnabled === true;
        });
    } else if (accVal === '0') {
        rows = rows.filter(function (u) {
            return u.accountEnabled === false;
        });
    }

    if (depVal) {
        rows = rows.filter(function (u) {
            return String(u.department || '').trim() === depVal;
        });
    }

    if (licVal) {
        const api = Lic();
        if (api && typeof api.userMatchesLicenseFilter === 'function') {
            rows = rows.filter(function (u) {
                return api.userMatchesLicenseFilter(u, licVal);
            });
        }
    }

    if (adVal === 'adSync') {
        rows = rows.filter(function (u) {
            return u.onPremisesSyncEnabled === true;
        });
    } else if (adVal === 'cloud') {
        rows = rows.filter(function (u) {
            return u.onPremisesSyncEnabled !== true;
        });
    } else if (adVal === 'flagged') {
        rows = rows.filter(function (u) {
            return !!u.adFlagged;
        });
    }

    if (q) {
        rows = rows.filter(function (u) {
            const blob = [
                u.displayName,
                u.givenName,
                u.surname,
                u.mail,
                u.userPrincipalName,
                u.department,
                u.jobTitle,
                u.id,
                u.officeLocation,
                u.companyName,
                u.onPremisesSamAccountName,
                u.onPremisesDomainName,
                u.adFlagNote
            ]
                .map(function (x) {
                    return norm(x);
                })
                .join(' ');
            const sum = userLicenseSummary(u);
            const lic = sum && sum.primaryLabel ? norm(sum.primaryLabel) : '';
            return blob.indexOf(q) !== -1 || (lic && lic.indexOf(q) !== -1);
        });
    }

    const sortState = readSortFromSelect();
    const key = sortState.key || 'displayName';
    const dir = sortState.dir === 'desc' ? -1 : 1;

    rows.sort(function (ua, ub) {
        return compareStrings(ua[key] || '', ub[key] || '') * dir;
    });

    return rows;
}

export function refreshDepartmentFilter() {
    const sel = document.getElementById('pvFilterDepartment');
    if (!sel) return;
    const current = sel.value;
    const set = new Set();
    for (let i = 0; i < pv.loadedUsers.length; i++) {
        const d = pv.loadedUsers[i].department;
        if (d && String(d).trim()) set.add(String(d).trim());
    }
    const list = Array.from(set).sort(function (a, b) {
        return compareStrings(a, b);
    });
    sel.replaceChildren();
    const o0 = document.createElement('option');
    o0.value = '';
    o0.textContent = '(alle)';
    sel.appendChild(o0);
    for (let j = 0; j < list.length; j++) {
        const o = document.createElement('option');
        o.value = list[j];
        o.textContent = list[j];
        sel.appendChild(o);
    }
    if (current && set.has(current)) sel.value = current;
}

export function refreshLicenseFilter() {
    const sel = document.getElementById('pvFilterLicense');
    if (!sel) return;
    const api = Lic();
    const current = sel.value;
    sel.replaceChildren();
    const opts =
        api && typeof api.buildLicenseFilterOptions === 'function'
            ? api.buildLicenseFilterOptions(pv.loadedUsers)
            : [{ value: '', label: '(alle Lizenzen)' }];
    for (let i = 0; i < opts.length; i++) {
        const o = document.createElement('option');
        o.value = opts[i].value;
        o.textContent = opts[i].label;
        sel.appendChild(o);
    }
    const values = {};
    for (let j = 0; j < opts.length; j++) values[opts[j].value] = true;
    if (current && values[current]) sel.value = current;
}

function countUserStats() {
    const total = pv.loadedUsers.length;
    let members = 0;
    let guests = 0;
    let active = 0;
    let adSync = 0;
    let flagged = 0;
    for (let i = 0; i < pv.loadedUsers.length; i++) {
        const u = pv.loadedUsers[i];
        if (String(u.userType || '').toLowerCase() === 'guest') guests++;
        else members++;
        if (u.accountEnabled === true) active++;
        if (u.onPremisesSyncEnabled === true) adSync++;
        if (u.adFlagged) flagged++;
    }
    return { total, members, guests, active, adSync, flagged };
}

/** Eine kompakte Meta-Zeile statt Kacheln + AD-Banner + Fortschrittszeile. */
export function refreshListMeta() {
    const summary = document.getElementById('pvListSummary');
    const progress = document.getElementById('pvProgress');
    const stats = countUserStats();
    const el = function (id, val) {
        const n = document.getElementById(id);
        if (n) n.textContent = val;
    };
    el('pvStatTotal', stats.total ? String(stats.total) : '–');
    el('pvStatMember', stats.total ? String(stats.members) : '–');
    el('pvStatGuest', stats.total ? String(stats.guests) : '–');
    el('pvStatActive', stats.total ? String(stats.active) : '–');

    if (!stats.total) {
        if (summary) summary.textContent = 'Noch nicht eingelesen';
        if (progress) progress.textContent = '';
        return;
    }

    const visible =
        host && typeof host.getVisibleRows === 'function' ? host.getVisibleRows() : getVisibleRows();
    const countLabel =
        visible.length !== stats.total
            ? visible.length + ' von ' + stats.total
            : String(stats.total);

    if (summary) {
        summary.innerHTML =
            '<strong>' +
            countLabel +
            '</strong>' +
            ' · ' +
            stats.members +
            ' Mitglieder · ' +
            stats.guests +
            ' Gäste · ' +
            stats.active +
            ' aktiv' +
            ' · <button type="button" class="pv-ad-filter-link" data-pv-ad="adSync" title="Filter: mit lokalem AD synchronisiert"><strong>' +
            stats.adSync +
            '</strong> AD‑Sync</button>' +
            ' · <button type="button" class="pv-ad-filter-link" data-pv-ad="flagged" title="Filter: markierte Konten"><strong>' +
            stats.flagged +
            '</strong> markiert</button>';
    }
    if (progress) {
        progress.textContent =
            visible.length !== stats.total
                ? 'Angezeigt: ' + visible.length + ' von ' + stats.total
                : 'Geladen: ' + stats.total;
    }
}

export function updateStatsPanel() {
    refreshListMeta();
}

export function updateProgressLine() {
    refreshListMeta();
}

function pillHtml(className, text, title) {
    const cls = className ? 'pill ' + className : 'pill';
    const t = title ? ' title="' + String(title).replace(/"/g, '&quot;') + '"' : '';
    return '<span class="' + cls + '"' + t + '>' + String(text || '') + '</span>';
}

/** Tabellenansicht (wie Stammdaten Schüler) – ersetzt die frühere Baumliste. */
export function renderUserTree() {
    const tbody = document.getElementById('pvTree');
    if (!tbody) return;
    tbody.replaceChildren();
    const rows =
        host && typeof host.getVisibleRows === 'function' ? host.getVisibleRows() : getVisibleRows();

    if (!rows.length) {
        const tr = document.createElement('tr');
        const td = document.createElement('td');
        td.colSpan = 7;
        td.className = 'muted';
        td.textContent = pv.loadedUsers.length
            ? 'Keine Treffer für die Filter.'
            : 'Noch keine Daten – „Einlesen“ wählen.';
        tr.appendChild(td);
        tbody.appendChild(tr);
        updateProgressLine();
        return;
    }

    const frag = document.createDocumentFragment();
    for (let i = 0; i < rows.length; i++) {
        const u = rows[i];
        const tr = document.createElement('tr');
        tr.className = 'pv-user-row';
        tr.dataset.pvSelectUser = u.id || '';
        tr.setAttribute('role', 'link');
        tr.tabIndex = 0;
        tr.title = 'Detail öffnen';
        if (pv.selectedUserId && u.id === pv.selectedUserId) {
            tr.classList.add('is-selected');
            tr.setAttribute('aria-current', 'true');
        }

        const isGuest = String(u.userType || '').toLowerCase() === 'guest';
        const name = u.displayName || u.userPrincipalName || u.mail || '(ohne Namen)';
        const upn = u.userPrincipalName || u.mail || '';
        const licSum = userLicenseSummary(u);
        const licLabel = licSum && licSum.hasAny ? licSum.primaryLabel : '–';

        const statusBits = [];
        if (u.accountEnabled === false) statusBits.push(pillHtml('err', 'Inaktiv'));
        else statusBits.push(pillHtml('ok', 'Aktiv'));
        if (u.onPremisesSyncEnabled === true) {
            statusBits.push(
                pillHtml(
                    'warn',
                    'AD‑Sync',
                    'Aus lokalem Active Directory synchronisiert' +
                        (u.onPremisesSamAccountName ? ' · SAM: ' + u.onPremisesSamAccountName : '')
                )
            );
        }
        if (u.adFlagged) {
            statusBits.push(
                pillHtml('', 'Markiert', u.adFlagNote ? String(u.adFlagNote) : 'Für lokalen Admin markiert')
            );
        }

        tr.innerHTML =
            '<td><strong>' +
            String(name).replace(/</g, '&lt;') +
            '</strong></td>' +
            '<td class="pv-td-mono">' +
            String(upn).replace(/</g, '&lt;') +
            '</td>' +
            '<td>' +
            pillHtml(isGuest ? '' : 'ok', userTypeLabel(u.userType)) +
            '</td>' +
            '<td>' +
            String(u.department || '–').replace(/</g, '&lt;') +
            '</td>' +
            '<td>' +
            String(licLabel).replace(/</g, '&lt;') +
            '</td>' +
            '<td class="pv-td-status">' +
            statusBits.join(' ') +
            '</td>' +
            '<td class="action-cell"><button type="button" class="mini-btn fb-btn fb-btn--ghost" data-pv-select-user="' +
            String(u.id || '').replace(/"/g, '') +
            '">Öffnen</button></td>';

        frag.appendChild(tr);
    }
    tbody.appendChild(frag);
    updateProgressLine();
}

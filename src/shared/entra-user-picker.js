/**
 * Entra-Benutzer suchen und per Dialog auswählen.
 */
import { getGraphPickerApi } from './graph-picker-backend.js';
import { searchEntraGroups } from './entra-group-picker.js';

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const USER_SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/User.Read.All'
];

const GROUP_READ_SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/User.Read.All',
    'https://graph.microsoft.com/Group.Read.All'
];

const USER_SELECT = 'id,displayName,mail,userPrincipalName,givenName,surname';

function graphApi() {
    return getGraphPickerApi();
}

function odataEscape(s) {
    return String(s || '').replace(/'/g, "''");
}

function escapeSearchPhrase(raw) {
    return (
        '"' +
        String(raw || '')
            .replace(/"/g, '')
            .replace(/\r?\n/g, ' ')
            .trim() +
        '"'
    );
}

/**
 * GET mit optionalen Extra-Headern (z. B. ConsistencyLevel für $search/$count).
 * spo-graph-shared akzeptiert keine Header als 5. Argument – daher ug zuerst, sonst fetch.
 * @param {string} token
 * @param {string} pathOrUrl
 * @param {Record<string, string>} [extraHeaders]
 */
async function graphGet(token, pathOrUrl, extraHeaders) {
    const ug =
        typeof window !== 'undefined' && window.ms365GraphUnifiedGroups
            ? window.ms365GraphUnifiedGroups
            : null;
    if (ug && typeof ug.graphJson === 'function') {
        return await ug.graphJson('GET', pathOrUrl, token, undefined, extraHeaders || undefined);
    }
    if (!extraHeaders || typeof extraHeaders !== 'object' || !Object.keys(extraHeaders).length) {
        const G = graphApi();
        return await G.graphJson('GET', pathOrUrl, token, undefined, 'v1.0');
    }
    let url = pathOrUrl;
    if (url.indexOf('http') !== 0) {
        url = 'https://graph.microsoft.com/v1.0' + (url.indexOf('/') === 0 ? url : '/' + url);
    }
    const headers = { Authorization: 'Bearer ' + token };
    Object.keys(extraHeaders).forEach(function (k) {
        headers[k] = extraHeaders[k];
    });
    const res = await fetch(url, { method: 'GET', headers: headers });
    const text = await res.text();
    let data = null;
    if (text) {
        try {
            data = JSON.parse(text);
        } catch {
            data = text;
        }
    }
    if (!res.ok) {
        const msg =
            typeof data === 'object' && data && data.error
                ? data.error.message || JSON.stringify(data.error)
                : text || String(res.status);
        throw new Error(msg);
    }
    return data || {};
}

function dedupeUsers(list) {
    const seen = new Map();
    (list || []).forEach(function (u) {
        if (u && u.id && !seen.has(u.id)) seen.set(u.id, u);
    });
    return Array.from(seen.values());
}

/**
 * @param {object} u
 */
export function formatUserOptionLabel(u) {
    const name = String((u && u.displayName) || '').trim() || '(ohne Name)';
    const mail = String((u && u.mail) || (u && u.userPrincipalName) || '').trim();
    return mail ? name + ' (' + mail + ')' : name;
}

/**
 * Personen in Entra/M365 suchen.
 * Nutzt $search (Nachname/Teiltreffer), dann contains, dann startswith – analog zur Gruppensuche.
 *
 * @param {string} queryRaw
 * @param {string} [token]
 */
export async function searchEntraUsers(queryRaw, token) {
    const q = String(queryRaw || '').trim();
    if (!q) return [];
    const tok = token || (await graphApi().getGraphToken(USER_SCOPES));
    const G = graphApi();
    const select = USER_SELECT;
    const eventual = { ConsistencyLevel: 'eventual' };

    if (GUID_RE.test(q)) {
        try {
            const u = await G.graphJson(
                'GET',
                '/users/' + encodeURIComponent(q) + '?$select=' + encodeURIComponent(select),
                tok,
                undefined,
                'v1.0'
            );
            return u && u.id ? [u] : [];
        } catch {
            return [];
        }
    }

    if (q.indexOf('@') !== -1) {
        const esc = odataEscape(q);
        const filter = "mail eq '" + esc + "' or userPrincipalName eq '" + esc + "'";
        try {
            const data = await graphGet(
                tok,
                '/users?$filter=' +
                    encodeURIComponent(filter) +
                    '&$select=' +
                    encodeURIComponent(select) +
                    '&$top=25'
            );
            const list = Array.isArray(data.value) ? data.value : [];
            if (list.length) return list;
        } catch {
            /* weiter mit Volltext */
        }
    }

    try {
        const phrase = escapeSearchPhrase(q);
        const aqs =
            '(displayName:' +
            phrase +
            ' OR givenName:' +
            phrase +
            ' OR surname:' +
            phrase +
            ' OR mail:' +
            phrase +
            ' OR userPrincipalName:' +
            phrase +
            ')';
        const path =
            '/users?$search=' +
            encodeURIComponent('"' + aqs + '"') +
            '&$select=' +
            encodeURIComponent(select) +
            '&$count=true&$top=25';
        const data = await graphGet(tok, path, eventual);
        const list = Array.isArray(data.value) ? data.value : [];
        if (list.length) return list;
    } catch {
        /* $search nicht verfügbar – Fallback */
    }

    const queryVariants = [q];
    const upper = q.toUpperCase();
    const title = q.length >= 1 ? q.charAt(0).toUpperCase() + q.slice(1).toLowerCase() : q;
    if (upper !== q) queryVariants.push(upper);
    if (title !== q && title !== upper) queryVariants.push(title);

    /** @type {object[]} */
    let merged = [];
    for (let vi = 0; vi < queryVariants.length; vi++) {
        const variant = queryVariants[vi];
        const esc = odataEscape(variant);
        try {
            const containsFilter =
                "contains(displayName,'" +
                esc +
                "') or contains(givenName,'" +
                esc +
                "') or contains(surname,'" +
                esc +
                "') or contains(mail,'" +
                esc +
                "') or contains(userPrincipalName,'" +
                esc +
                "')";
            const pathContains =
                '/users?$count=true&$filter=' +
                encodeURIComponent(containsFilter) +
                '&$select=' +
                encodeURIComponent(select) +
                '&$top=25';
            const dataContains = await graphGet(tok, pathContains, eventual);
            merged = merged.concat((dataContains && dataContains.value) || []);
        } catch {
            /* contains braucht Advanced Query */
        }
        try {
            const prefixFilter =
                "startswith(displayName,'" +
                esc +
                "') or startswith(givenName,'" +
                esc +
                "') or startswith(surname,'" +
                esc +
                "') or startswith(mail,'" +
                esc +
                "') or startswith(userPrincipalName,'" +
                esc +
                "')";
            const pathPrefix =
                '/users?$filter=' +
                encodeURIComponent(prefixFilter) +
                '&$select=' +
                encodeURIComponent(select) +
                '&$top=25';
            const dataPrefix = await graphGet(tok, pathPrefix);
            merged = merged.concat((dataPrefix && dataPrefix.value) || []);
        } catch {
            /* ignore */
        }
        if (merged.length) break;
    }
    return dedupeUsers(merged);
}

/**
 * @param {{ title?: string, hint?: string, initialQuery?: string }} [opts]
 * @returns {Promise<{ id: string, displayName: string, mail: string, label: string }|null>}
 */
export function pickEntraUser(opts) {
    const title = (opts && opts.title) || 'Person aus Microsoft Entra wählen';
    const hint =
        (opts && opts.hint) || 'Name oder E-Mail-Adresse (mindestens 2 Zeichen).';
    const initialQuery = String((opts && opts.initialQuery) || '').trim();

    return new Promise((resolve) => {
        const overlay = document.createElement('div');
        overlay.className = 'modal-overlay ms365-entra-user-picker';
        overlay.setAttribute('role', 'dialog');
        overlay.setAttribute('aria-modal', 'true');
        overlay.innerHTML =
            '<div class="modal-box ms365-egp-modal">' +
            '<div class="ms365-egp-modal__head">' +
            '<span class="ms365-egp-modal__icon" aria-hidden="true"><i class="bi bi-person-bounding-box"></i></span>' +
            '<div class="ms365-egp-modal__titles">' +
            '<h3 class="modal-box__title ms365-egp-modal__title">' +
            escapeHtml(title) +
            '</h3>' +
            '<p class="muted ms365-egp-modal__hint">' +
            escapeHtml(hint) +
            '</p></div></div>' +
            '<div class="field ms365-egp-search-wrap">' +
            '<label for="ms365-eup-search-input">Suche in Microsoft Entra</label>' +
            '<div class="ms365-egp-search-row">' +
            '<i class="bi bi-search ms365-egp-search-icon" aria-hidden="true"></i>' +
            '<input type="search" id="ms365-eup-search-input" class="ms365-eup-search ms365-egp-search" autocomplete="off" placeholder="Name oder E-Mail …">' +
            '</div></div>' +
            '<p class="ms365-eup-status ms365-egp-status muted" role="status" aria-live="polite"></p>' +
            '<ul class="ms365-eup-results ms365-egp-results" aria-label="Suchergebnisse"></ul>' +
            '<div class="modal-box__actions ms365-egp-modal__actions">' +
            '<button type="button" class="btn alt ms365-eup-cancel">Abbrechen</button>' +
            '</div></div>';

        document.body.appendChild(overlay);
        overlay.classList.add('open');

        const searchEl = overlay.querySelector('.ms365-eup-search');
        const statusEl = overlay.querySelector('.ms365-eup-status');
        const listEl = overlay.querySelector('.ms365-eup-results');

        let debounce = 0;
        let closed = false;

        function close(result) {
            if (closed) return;
            closed = true;
            overlay.classList.remove('open');
            overlay.remove();
            resolve(result || null);
        }

        function renderResults(users) {
            listEl.replaceChildren();
            if (!users.length) {
                const li = document.createElement('li');
                li.className = 'ms365-egp-empty muted';
                li.textContent = 'Keine Treffer – Suchbegriff anpassen.';
                listEl.appendChild(li);
                return;
            }
            users.forEach((u) => {
                const li = document.createElement('li');
                const btn = document.createElement('button');
                btn.type = 'button';
                btn.className = 'ms365-egp-item ms365-eup-item';
                const mail = String(u.mail || u.userPrincipalName || '').trim();
                btn.innerHTML =
                    '<span class="ms365-egp-item__name">' +
                    escapeHtml(String(u.displayName || '')) +
                    '</span>' +
                    '<span class="ms365-egp-item__meta muted">' +
                    escapeHtml(mail || '–') +
                    '</span>';
                btn.addEventListener('click', () => {
                    close({
                        id: String(u.id),
                        displayName: String(u.displayName || ''),
                        mail,
                        label: formatUserOptionLabel(u)
                    });
                });
                li.appendChild(btn);
                listEl.appendChild(li);
            });
        }

        async function runSearch(q) {
            statusEl.textContent = 'Suche …';
            try {
                const list = await searchEntraUsers(q);
                statusEl.textContent = list.length ? list.length + ' Treffer' : 'Keine Treffer';
                renderResults(list);
            } catch (e) {
                statusEl.textContent = e && e.message ? e.message : String(e);
                renderResults([]);
            }
        }

        overlay.querySelector('.ms365-eup-cancel').addEventListener('click', () => close(null));
        overlay.addEventListener('click', (ev) => {
            if (ev.target === overlay) close(null);
        });

        searchEl.addEventListener('input', () => {
            const q = String(searchEl.value || '').trim();
            clearTimeout(debounce);
            if (q.length < 2) {
                statusEl.textContent = 'Mindestens 2 Zeichen eingeben.';
                listEl.replaceChildren();
                return;
            }
            debounce = setTimeout(() => runSearch(q), 280);
        });

        setTimeout(() => {
            searchEl.focus();
            if (initialQuery.length >= 2) {
                searchEl.value = initialQuery;
                runSearch(initialQuery);
            } else if (initialQuery) {
                searchEl.value = initialQuery;
                statusEl.textContent = 'Mindestens 2 Zeichen eingeben.';
            }
        }, 50);
    });
}

/**
 * Mehrere Entra-Benutzer suchen und auswählen.
 * @param {{ title?: string, hint?: string, initialQuery?: string, maxCount?: number }} [opts]
 * @returns {Promise<Array<{ id: string, displayName: string, mail: string, label: string }>>}
 */
export function pickEntraUsers(opts) {
    const title = (opts && opts.title) || 'Personen aus Microsoft Entra wählen';
    const hint =
        (opts && opts.hint) ||
        'Namen suchen, Treffer anhaken und mit „Übernehmen“ bestätigen.';
    const initialQuery = String((opts && opts.initialQuery) || '').trim();
    const maxCount =
        typeof (opts && opts.maxCount) === 'number' && opts.maxCount > 0 ? Math.floor(opts.maxCount) : 0;

    return new Promise((resolve) => {
        const overlay = document.createElement('div');
        overlay.className = 'modal-overlay ms365-entra-user-picker ms365-entra-user-picker--multi';
        overlay.setAttribute('role', 'dialog');
        overlay.setAttribute('aria-modal', 'true');
        overlay.innerHTML =
            '<div class="modal-box ms365-egp-modal">' +
            '<div class="ms365-egp-modal__head">' +
            '<span class="ms365-egp-modal__icon" aria-hidden="true"><i class="bi bi-people"></i></span>' +
            '<div class="ms365-egp-modal__titles">' +
            '<h3 class="modal-box__title ms365-egp-modal__title">' +
            escapeHtml(title) +
            '</h3>' +
            '<p class="muted ms365-egp-modal__hint">' +
            escapeHtml(hint) +
            (maxCount ? ' Maximal ' + maxCount + ' Person(en).' : '') +
            '</p></div></div>' +
            '<div class="field ms365-egp-search-wrap">' +
            '<label for="ms365-eup-multi-search">Suche in Microsoft Entra</label>' +
            '<div class="ms365-egp-search-row">' +
            '<i class="bi bi-search ms365-egp-search-icon" aria-hidden="true"></i>' +
            '<input type="search" id="ms365-eup-multi-search" class="ms365-eup-search ms365-egp-search" autocomplete="off" placeholder="Name oder E-Mail …">' +
            '</div></div>' +
            '<p class="ms365-eup-status ms365-egp-status muted" role="status" aria-live="polite"></p>' +
            '<ul class="ms365-eup-results ms365-egp-results" aria-label="Suchergebnisse"></ul>' +
            '<p class="ms365-eup-selected muted" style="margin:8px 0 0;font-size:0.88em;" aria-live="polite"></p>' +
            '<div class="modal-box__actions ms365-egp-modal__actions">' +
            '<button type="button" class="btn alt ms365-eup-cancel">Abbrechen</button>' +
            '<button type="button" class="btn btn-success ms365-eup-apply" disabled>Übernehmen</button>' +
            '</div></div>';

        document.body.appendChild(overlay);
        overlay.classList.add('open');

        const searchEl = overlay.querySelector('.ms365-eup-search');
        const statusEl = overlay.querySelector('.ms365-eup-status');
        const listEl = overlay.querySelector('.ms365-eup-results');
        const selectedEl = overlay.querySelector('.ms365-eup-selected');
        const applyBtn = overlay.querySelector('.ms365-eup-apply');

        /** @type {Map<string, { id: string, displayName: string, mail: string, label: string }>} */
        const selected = new Map();
        let debounce = 0;
        let closed = false;

        function close(result) {
            if (closed) return;
            closed = true;
            overlay.classList.remove('open');
            overlay.remove();
            resolve(Array.isArray(result) ? result : []);
        }

        function toPick(u) {
            const mail = String((u && (u.mail || u.userPrincipalName)) || '').trim();
            return {
                id: String((u && u.id) || ''),
                displayName: String((u && u.displayName) || ''),
                mail: mail,
                label: formatUserOptionLabel(u)
            };
        }

        function updateSelectedUi() {
            if (applyBtn) applyBtn.disabled = selected.size === 0;
            if (selectedEl) {
                selectedEl.textContent = selected.size
                    ? selected.size + ' ausgewählt: ' + Array.from(selected.values())
                          .map(function (p) {
                              return p.displayName || p.mail;
                          })
                          .join(', ')
                    : 'Noch niemand ausgewählt.';
            }
        }

        function renderResults(users) {
            listEl.replaceChildren();
            if (!users.length) {
                const li = document.createElement('li');
                li.className = 'ms365-egp-empty muted';
                li.textContent = 'Keine Treffer – Suchbegriff anpassen.';
                listEl.appendChild(li);
                return;
            }
            users.forEach((u) => {
                const pick = toPick(u);
                if (!pick.id) return;
                const li = document.createElement('li');
                const row = document.createElement('label');
                row.className = 'ms365-egp-item ms365-eup-item ms365-eup-item--check';
                row.style.cssText =
                    'display:flex;gap:10px;align-items:flex-start;cursor:pointer;width:100%;box-sizing:border-box;';
                const cb = document.createElement('input');
                cb.type = 'checkbox';
                cb.checked = selected.has(pick.id);
                cb.addEventListener('change', () => {
                    if (cb.checked) {
                        if (maxCount && selected.size >= maxCount && !selected.has(pick.id)) {
                            cb.checked = false;
                            statusEl.textContent = 'Maximal ' + maxCount + ' Person(en) erlaubt.';
                            return;
                        }
                        selected.set(pick.id, pick);
                    } else {
                        selected.delete(pick.id);
                    }
                    updateSelectedUi();
                });
                const body = document.createElement('span');
                body.innerHTML =
                    '<span class="ms365-egp-item__name">' +
                    escapeHtml(pick.displayName) +
                    '</span>' +
                    '<span class="ms365-egp-item__meta muted">' +
                    escapeHtml(pick.mail || '–') +
                    '</span>';
                row.appendChild(cb);
                row.appendChild(body);
                li.appendChild(row);
                listEl.appendChild(li);
            });
        }

        async function runSearch(q) {
            statusEl.textContent = 'Suche …';
            try {
                const list = await searchEntraUsers(q);
                statusEl.textContent = list.length ? list.length + ' Treffer' : 'Keine Treffer';
                renderResults(list);
            } catch (e) {
                statusEl.textContent = e && e.message ? e.message : String(e);
                renderResults([]);
            }
        }

        overlay.querySelector('.ms365-eup-cancel').addEventListener('click', () => close([]));
        applyBtn.addEventListener('click', () => close(Array.from(selected.values())));
        overlay.addEventListener('click', (ev) => {
            if (ev.target === overlay) close([]);
        });

        searchEl.addEventListener('input', () => {
            const q = String(searchEl.value || '').trim();
            clearTimeout(debounce);
            if (q.length < 2) {
                statusEl.textContent = 'Mindestens 2 Zeichen eingeben.';
                listEl.replaceChildren();
                return;
            }
            debounce = setTimeout(() => runSearch(q), 280);
        });

        updateSelectedUi();
        setTimeout(() => {
            searchEl.focus();
            if (initialQuery.length >= 2) {
                searchEl.value = initialQuery;
                runSearch(initialQuery);
            } else if (initialQuery) {
                searchEl.value = initialQuery;
                statusEl.textContent = 'Mindestens 2 Zeichen eingeben.';
            }
        }, 50);
    });
}

function escapeHtml(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

/**
 * Gruppenmitglieder (nur Benutzer mit Mail) auflösen – für Klassen-/Gruppenwahl.
 * @param {string} groupId
 * @param {string} [token]
 * @returns {Promise<Array<{ id: string, displayName: string, mail: string, userPrincipalName?: string }>>}
 */
export async function expandEntraGroupMembersToUsers(groupId, token) {
    const gid = String(groupId || '').trim();
    if (!gid) return [];
    const tok = token || (await graphApi().getGraphToken(GROUP_READ_SCOPES));
    const select = 'id,displayName,mail,userPrincipalName';
    let next =
        '/groups/' +
        encodeURIComponent(gid) +
        '/members?$select=' +
        encodeURIComponent(select) +
        '&$top=100';
    const out = [];
    const seen = new Set();
    let pages = 0;
    while (next && pages < 30 && out.length < 1500) {
        pages++;
        const data = await graphGet(tok, next, undefined);
        const vals = (data && data.value) || [];
        for (let i = 0; i < vals.length; i++) {
            const m = vals[i] || {};
            const odataType = String(m['@odata.type'] || '');
            if (odataType && odataType.indexOf('user') === -1) continue;
            const mail = String(m.mail || m.userPrincipalName || '')
                .trim()
                .toLowerCase();
            const id = String(m.id || '').trim();
            if (!id || !mail.includes('@') || seen.has(mail)) continue;
            seen.add(mail);
            out.push({
                id,
                displayName: String(m.displayName || '').trim() || mail,
                mail,
                userPrincipalName: String(m.userPrincipalName || '').trim()
            });
        }
        next = data && data['@odata.nextLink'] ? data['@odata.nextLink'] : '';
    }
    return out;
}

/**
 * Entra-Personensuche direkt in einen Host einbetten (kein zweites Modal).
 * Für Dialoge, die bereits als Overlay offen sind.
 *
 * @param {HTMLElement} host
 * @param {{
 *   multi?: boolean,
 *   includeGroups?: boolean,
 *   hint?: string,
 *   initialQuery?: string,
 *   maxCount?: number,
 *   excludeEmails?: string[]|Set<string>,
 *   onPick?: (user: { id: string, displayName: string, mail: string, label: string }) => void,
 *   onApply?: (users: Array<{ id: string, displayName: string, mail: string, label: string }>) => void,
 *   onCancel?: () => void
 * }} [opts]
 * @returns {{ destroy: () => void, focus: () => void }}
 */
export function mountInlineEntraUserPicker(host, opts) {
    const options = opts && typeof opts === 'object' ? opts : {};
    const multi = !!options.multi;
    const includeGroups = !!options.includeGroups;
    const hint =
        options.hint ||
        (multi
            ? includeGroups
                ? 'Personen oder Klassen/Gruppen suchen, anhaken und übernehmen.'
                : 'Name suchen, Treffer anhaken und übernehmen – ohne Extra-Fenster.'
            : 'Name oder E-Mail suchen und Person übernehmen – ohne Extra-Fenster.');
    const initialQuery = String(options.initialQuery || '').trim();
    const maxCount =
        typeof options.maxCount === 'number' && options.maxCount > 0
            ? Math.floor(options.maxCount)
            : 0;
    /** @type {Set<string>} */
    const exclude = new Set();
    const exclIn = options.excludeEmails;
    if (exclIn) {
        (exclIn instanceof Set ? Array.from(exclIn) : Array.isArray(exclIn) ? exclIn : []).forEach(
            function (e) {
                const m = String(e || '')
                    .trim()
                    .toLowerCase();
                if (m.indexOf('@') !== -1) exclude.add(m);
            }
        );
    }

    if (!host || !(host instanceof HTMLElement)) {
        return {
            destroy: function () {},
            focus: function () {}
        };
    }

    const uid = 'inline-eup-' + String(Date.now() % 1e9);
    const searchPlaceholder = includeGroups
        ? 'Person, Klasse oder Gruppe …'
        : 'Name oder E-Mail …';
    host.hidden = false;
    host.classList.add('ms365-inline-eup');
    if (includeGroups) host.classList.add('ms365-inline-eup--with-groups');
    host.innerHTML =
        '<div class="ms365-inline-eup__inner">' +
        '<p class="ms365-inline-eup__hint muted">' +
        escapeHtml(hint) +
        '</p>' +
        '<div class="field ms365-egp-search-wrap">' +
        '<label for="' +
        uid +
        '-search">Suche in Microsoft 365</label>' +
        '<div class="ms365-egp-search-row">' +
        '<i class="bi bi-search ms365-egp-search-icon" aria-hidden="true"></i>' +
        '<input type="search" id="' +
        uid +
        '-search" class="ms365-eup-search ms365-egp-search" autocomplete="off" placeholder="' +
        escapeHtml(searchPlaceholder) +
        '">' +
        '</div></div>' +
        '<p class="ms365-eup-status ms365-egp-status muted" role="status" aria-live="polite"></p>' +
        '<ul class="ms365-eup-results ms365-egp-results ms365-inline-eup__results" aria-label="Suchergebnisse"></ul>' +
        (multi
            ? '<p class="ms365-eup-selected muted ms365-inline-eup__selected" aria-live="polite"></p>'
            : '') +
        '<div class="ms365-inline-eup__actions">' +
        '<button type="button" class="btn btn-sm alt ms365-inline-eup-cancel">Schließen</button>' +
        (multi
            ? '<button type="button" class="btn btn-sm btn-success ms365-inline-eup-apply" disabled>Übernehmen</button>'
            : '') +
        '</div></div>';

    const searchEl = /** @type {HTMLInputElement|null} */ (host.querySelector('.ms365-eup-search'));
    const statusEl = host.querySelector('.ms365-eup-status');
    const listEl = host.querySelector('.ms365-eup-results');
    const selectedEl = host.querySelector('.ms365-eup-selected');
    const applyBtn = /** @type {HTMLButtonElement|null} */ (
        host.querySelector('.ms365-inline-eup-apply')
    );
    const cancelBtn = host.querySelector('.ms365-inline-eup-cancel');

    /**
     * @typedef {{ kind: 'user'|'group', key: string, id: string, displayName: string, mail: string, label: string }} InlinePick
     */
    /** @type {Map<string, InlinePick>} */
    const selected = new Map();
    let debounce = 0;
    let destroyed = false;
    let applying = false;

    function toUserPick(u) {
        const mail = String((u && (u.mail || u.userPrincipalName)) || '').trim();
        const id = String((u && u.id) || '');
        return {
            kind: /** @type {'user'} */ ('user'),
            key: 'u:' + id,
            id: id,
            displayName: String((u && u.displayName) || '').trim() || mail,
            mail: mail,
            label: formatUserOptionLabel(u)
        };
    }

    function toGroupPick(g) {
        const id = String((g && g.id) || '');
        const name = String((g && g.displayName) || '').trim() || '(Gruppe)';
        const mail = String((g && (g.mail || g.mailNickname)) || '').trim();
        return {
            kind: /** @type {'group'} */ ('group'),
            key: 'g:' + id,
            id: id,
            displayName: name,
            mail: mail,
            label: mail ? name + ' (' + mail + ')' : name
        };
    }

    /**
     * @param {'cancel'|'done'} [reason]
     */
    function destroy(reason) {
        if (destroyed) return;
        destroyed = true;
        clearTimeout(debounce);
        host.replaceChildren();
        host.hidden = true;
        host.classList.remove('ms365-inline-eup', 'ms365-inline-eup--with-groups');
        if (reason === 'cancel' && typeof options.onCancel === 'function') options.onCancel();
    }

    function updateSelectedUi() {
        if (applyBtn) applyBtn.disabled = selected.size === 0 || applying;
        if (selectedEl) {
            if (!selected.size) {
                selectedEl.textContent = includeGroups
                    ? 'Noch niemand / keine Gruppe ausgewählt.'
                    : 'Noch niemand ausgewählt.';
                return;
            }
            const parts = Array.from(selected.values()).map(function (p) {
                return p.kind === 'group'
                    ? (p.displayName || 'Gruppe') + ' (Gruppe)'
                    : p.displayName || p.mail;
            });
            selectedEl.textContent = selected.size + ' ausgewählt: ' + parts.join(', ');
        }
    }

    /**
     * @param {Array<object>} hits
     */
    function renderResults(hits) {
        if (!listEl || destroyed) return;
        listEl.replaceChildren();
        const filtered = (hits || []).filter(function (h) {
            if (!h) return false;
            if (h.kind === 'group') return !!h.id;
            const mail = String(h.mail || h.userPrincipalName || '')
                .trim()
                .toLowerCase();
            return !mail || !exclude.has(mail);
        });
        if (!filtered.length) {
            const li = document.createElement('li');
            li.className = 'ms365-egp-empty muted';
            li.textContent = 'Keine Treffer – Suchbegriff anpassen.';
            listEl.appendChild(li);
            return;
        }
        filtered.forEach(function (h) {
            const pick = h.kind === 'group' ? toGroupPick(h) : toUserPick(h);
            if (!pick.id) return;
            const li = document.createElement('li');
            if (multi) {
                const row = document.createElement('label');
                row.className = 'ms365-egp-item ms365-eup-item ms365-eup-item--check';
                if (selected.has(pick.key)) row.classList.add('is-selected');
                const cb = document.createElement('input');
                cb.type = 'checkbox';
                cb.checked = selected.has(pick.key);
                cb.addEventListener('change', function () {
                    if (cb.checked) {
                        if (
                            maxCount &&
                            pick.kind === 'user' &&
                            selected.size >= maxCount &&
                            !selected.has(pick.key)
                        ) {
                            cb.checked = false;
                            if (statusEl) {
                                statusEl.textContent = 'Maximal ' + maxCount + ' Person(en) erlaubt.';
                            }
                            return;
                        }
                        selected.set(pick.key, pick);
                        row.classList.add('is-selected');
                    } else {
                        selected.delete(pick.key);
                        row.classList.remove('is-selected');
                    }
                    updateSelectedUi();
                });
                const body = document.createElement('span');
                const badge =
                    pick.kind === 'group'
                        ? '<span class="ms365-eup-item__badge">Gruppe / Klasse</span>'
                        : '';
                body.innerHTML =
                    '<span class="ms365-egp-item__name">' +
                    escapeHtml(pick.displayName) +
                    badge +
                    '</span>' +
                    '<span class="ms365-egp-item__meta muted">' +
                    escapeHtml(
                        pick.kind === 'group'
                            ? pick.mail
                                ? pick.mail + ' · Mitglieder werden beim Übernehmen übernommen'
                                : 'Mitglieder werden beim Übernehmen übernommen'
                            : pick.mail || '–'
                    ) +
                    '</span>';
                row.appendChild(cb);
                row.appendChild(body);
                li.appendChild(row);
            } else {
                const btn = document.createElement('button');
                btn.type = 'button';
                btn.className = 'ms365-egp-item ms365-eup-item';
                btn.innerHTML =
                    '<span class="ms365-egp-item__name">' +
                    escapeHtml(pick.displayName) +
                    '</span>' +
                    '<span class="ms365-egp-item__meta muted">' +
                    escapeHtml(pick.mail || '–') +
                    '</span>';
                btn.addEventListener('click', function () {
                    if (typeof options.onPick === 'function') {
                        options.onPick({
                            id: pick.id,
                            displayName: pick.displayName,
                            mail: pick.mail,
                            label: pick.label
                        });
                    }
                    destroy('done');
                });
                li.appendChild(btn);
            }
            listEl.appendChild(li);
        });
    }

    async function runSearch(q) {
        if (!statusEl || destroyed) return;
        statusEl.textContent = 'Suche …';
        try {
            /** @type {Array<object>} */
            let hits = [];
            if (includeGroups) {
                const token = await graphApi().getGraphToken(GROUP_READ_SCOPES);
                const [users, groups] = await Promise.all([
                    searchEntraUsers(q, token),
                    searchEntraGroups(q, token).catch(function () {
                        return [];
                    })
                ]);
                if (destroyed) return;
                hits = (users || []).map(function (u) {
                    return Object.assign({}, u, { kind: 'user' });
                });
                (groups || []).forEach(function (g) {
                    if (g && g.id) hits.push(Object.assign({}, g, { kind: 'group' }));
                });
            } else {
                const list = await searchEntraUsers(q);
                if (destroyed) return;
                hits = (list || []).map(function (u) {
                    return Object.assign({}, u, { kind: 'user' });
                });
            }
            const nUsers = hits.filter(function (h) {
                return h.kind !== 'group';
            }).length;
            const nGroups = hits.length - nUsers;
            if (!hits.length) {
                statusEl.textContent = 'Keine Treffer';
            } else if (includeGroups && nGroups) {
                statusEl.textContent =
                    hits.length +
                    ' Treffer (' +
                    nUsers +
                    ' Personen, ' +
                    nGroups +
                    ' Gruppe' +
                    (nGroups === 1 ? '' : 'n') +
                    ')';
            } else {
                statusEl.textContent = hits.length + ' Treffer';
            }
            renderResults(hits);
        } catch (e) {
            if (destroyed) return;
            statusEl.textContent = e && e.message ? e.message : String(e);
            renderResults([]);
        }
    }

    async function applySelection() {
        if (applying || destroyed) return;
        const picks = Array.from(selected.values());
        if (!picks.length) return;
        applying = true;
        updateSelectedUi();
        try {
            /** @type {Array<{ id: string, displayName: string, mail: string, label: string }>} */
            const users = [];
            const seen = new Set();
            function pushUser(u) {
                const mail = String((u && u.mail) || '')
                    .trim()
                    .toLowerCase();
                if (!mail.includes('@') || seen.has(mail) || exclude.has(mail)) return;
                seen.add(mail);
                users.push({
                    id: String((u && u.id) || ''),
                    displayName: String((u && u.displayName) || '').trim() || mail,
                    mail: mail,
                    label: formatUserOptionLabel(u)
                });
            }
            picks.forEach(function (p) {
                if (p.kind === 'user') pushUser(p);
            });
            const groups = picks.filter(function (p) {
                return p.kind === 'group';
            });
            if (groups.length) {
                if (statusEl) {
                    statusEl.textContent =
                        'Mitglieder von ' +
                        groups.length +
                        ' Gruppe' +
                        (groups.length === 1 ? '' : 'n') +
                        ' werden geladen …';
                }
                const token = await graphApi().getGraphToken(GROUP_READ_SCOPES);
                for (let i = 0; i < groups.length; i++) {
                    if (destroyed) return;
                    const g = groups[i];
                    if (statusEl) {
                        statusEl.textContent =
                            'Mitglieder laden: ' +
                            (g.displayName || 'Gruppe') +
                            ' (' +
                            (i + 1) +
                            '/' +
                            groups.length +
                            ') …';
                    }
                    const members = await expandEntraGroupMembersToUsers(g.id, token);
                    members.forEach(pushUser);
                }
            }
            if (destroyed) return;
            if (typeof options.onApply === 'function') options.onApply(users);
            destroy('done');
        } catch (e) {
            applying = false;
            updateSelectedUi();
            if (statusEl) {
                statusEl.textContent = e && e.message ? e.message : String(e);
            }
        }
    }

    if (cancelBtn) {
        cancelBtn.addEventListener('click', function () {
            destroy('cancel');
        });
    }
    if (applyBtn) {
        applyBtn.addEventListener('click', function () {
            void applySelection();
        });
    }
    if (searchEl) {
        searchEl.addEventListener('input', function () {
            const q = String(searchEl.value || '').trim();
            clearTimeout(debounce);
            if (q.length < 2) {
                if (statusEl) statusEl.textContent = 'Mindestens 2 Zeichen eingeben.';
                if (listEl) listEl.replaceChildren();
                return;
            }
            debounce = window.setTimeout(function () {
                void runSearch(q);
            }, 280);
        });
    }

    if (multi) updateSelectedUi();
    setTimeout(function () {
        if (destroyed || !searchEl) return;
        searchEl.focus();
        if (initialQuery.length >= 2) {
            searchEl.value = initialQuery;
            void runSearch(initialQuery);
        } else if (initialQuery) {
            searchEl.value = initialQuery;
            if (statusEl) statusEl.textContent = 'Mindestens 2 Zeichen eingeben.';
        } else if (statusEl) {
            statusEl.textContent = 'Mindestens 2 Zeichen eingeben.';
        }
    }, 30);

    return {
        destroy: destroy,
        focus: function () {
            if (searchEl) searchEl.focus();
        }
    };
}

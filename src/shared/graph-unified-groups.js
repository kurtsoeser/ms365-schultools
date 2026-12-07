(function () {
    'use strict';

    /**
     * Default für getGraphToken() ohne Argument: nur User.Read (a4 / R3).
     * Write.All hängt nicht mehr an diesem Bundle. Konkrete Aufrufe holen
     * Lese- oder Schreibscopes über scopesForGraphCall (auth-login-scopes.js).
     * Schreibscopes gehen an die IT-App (it-app-auth.js), nicht an diese clientId.
     * Die Portal-App behält ihre Schreibscopes in Entra; hier werden sie nicht angefordert.
     */
    const GRAPH_SCOPES = ['https://graph.microsoft.com/User.Read'];

    let scopeMod = null;
    let scopeModUrl = '';
    let itModUrl = '';
    try {
        if (typeof document !== 'undefined' && document.currentScript && document.currentScript.src) {
            scopeModUrl = new URL('./auth-login-scopes.js', document.currentScript.src).href;
            itModUrl = new URL('./it-app-auth.js', document.currentScript.src).href;
        }
    } catch {
        scopeModUrl = '';
        itModUrl = '';
    }

    async function loadItMod() {
        try {
            return await import('./it-app-auth.js');
        } catch {
            /* klassisches Script: Import ist relativ zur HTML-Seite */
        }
        if (itModUrl) return import(/* @vite-ignore */ itModUrl);
        throw new Error('IT-App-Modul nicht geladen (it-app-auth.js).');
    }

    async function loadScopeMod() {
        if (scopeMod && typeof scopeMod.scopesForGraphCall === 'function') return scopeMod;
        try {
            const cached = typeof window !== 'undefined' ? window.__ms365AuthLoginScopesMod : null;
            if (cached && typeof cached.scopesForGraphCall === 'function') {
                scopeMod = cached;
                return scopeMod;
            }
        } catch {
            /* ignore */
        }
        try {
            scopeMod = await import('./auth-login-scopes.js');
            return scopeMod;
        } catch {
            /* klassisches Script: relativ zur HTML-Seite, nicht zu dieser Datei */
        }
        if (scopeModUrl) {
            try {
                scopeMod = await import(/* @vite-ignore */ scopeModUrl);
                return scopeMod;
            } catch {
                /* ignore */
            }
        }
        return null;
    }

    async function ensureTokenForGraphCall(method, path, token) {
        let mod = null;
        try {
            mod = await loadScopeMod();
        } catch {
            return token;
        }
        if (!mod || typeof mod.scopesForGraphCall !== 'function') return token;
        const needed = mod.scopesForGraphCall(method, path);
        if (!needed || !needed.length) return token;
        if (typeof mod.scopesRequireItApp === 'function' && mod.scopesRequireItApp(needed)) {
            return getGraphToken(needed);
        }
        if (
            token &&
            typeof mod.accessTokenIncludesScopes === 'function' &&
            mod.accessTokenIncludesScopes(token, needed)
        ) {
            return token;
        }
        return getGraphToken(needed);
    }

    const PERSON_SELECT = 'id,displayName,mail,userPrincipalName,otherMails,mailNickname';
    const USER_LICENSE_SELECT =
        'id,displayName,givenName,surname,mail,userPrincipalName,accountEnabled,userType,jobTitle,department,officeLocation,assignedLicenses,otherMails,mailNickname';

    let msalMod = null;
    let pca = null;

    function normStr(v) {
        return String(v ?? '').trim();
    }

    function normEmail(v) {
        return normStr(v).toLowerCase();
    }

    function noteAction(entry) {
        try {
            if (window.ms365ActionLog && typeof window.ms365ActionLog.append === 'function') {
                window.ms365ActionLog.append(entry);
                return;
            }
            const api = window.ms365AppDataV2;
            if (!api || typeof api.getSetup !== 'function' || typeof api.patchSetup !== 'function') return;
            const cur = api.getSetup() || {};
            const list = Array.isArray(cur.actionLog) ? cur.actionLog.slice() : [];
            list.push({
                at: new Date().toISOString(),
                tool: String((entry && entry.tool) || 'graph'),
                action: String((entry && entry.action) || 'write'),
                target: String((entry && entry.target) || ''),
                summary: String((entry && entry.summary) || ''),
                result: entry && entry.result === 'error' ? 'error' : 'ok'
            });
            while (list.length > 200) list.shift();
            api.patchSetup({ actionLog: list });
        } catch {
            /* Protokoll darf Writes nicht blockieren */
        }
    }

    async function loadMsal() {
        if (msalMod) return msalMod;
        const loader = await import('./msal-loader.js');
        if (typeof loader.loadMsalBrowser !== 'function') {
            throw new Error('MSAL-Loader: loadMsalBrowser fehlt.');
        }
        msalMod = await loader.loadMsalBrowser();
        return msalMod;
    }

    function isInteractionRequired(e) {
        return (
            e &&
            (e.name === 'InteractionRequiredAuthError' ||
                e.errorCode === 'interaction_required' ||
                (typeof e.message === 'string' && e.message.indexOf('interaction_required') !== -1))
        );
    }

    function resolveMsalConfig() {
        let cfg = window.MS365_MSAL_CONFIG;
        if (!cfg) cfg = {};
        let id = String(cfg.clientId || '').trim();
        if (!id) {
            const meta = document.querySelector('meta[name="ms365-graph-client-id"]');
            const fromMeta = meta && meta.getAttribute('content') ? meta.getAttribute('content').trim() : '';
            if (fromMeta) id = fromMeta;
        }
        if (!id) {
            throw new Error(
                'Keine clientId: ms365-config.js fehlt/leer oder blockiert. Seite mit Strg+F5 neu laden.'
            );
        }
        return {
            clientId: id,
            authority: cfg.authority || 'https://login.microsoftonline.com/organizations',
            redirectUri: (cfg.redirectUri || window.location.href.split('#')[0]).trim()
        };
    }

    async function getPca() {
        const m = await loadMsal();
        const PublicClientApplication = m.PublicClientApplication || (m.default && m.default.PublicClientApplication);
        if (!PublicClientApplication) {
            throw new Error('MSAL: PublicClientApplication nicht gefunden (Import).');
        }
        const cfg = resolveMsalConfig();
        if (!pca) {
            pca = new PublicClientApplication({
                auth: {
                    clientId: cfg.clientId,
                    authority: cfg.authority,
                    redirectUri: cfg.redirectUri
                },
                cache: {
                    cacheLocation: 'localStorage',
                    storeAuthStateInCookie: true
                }
            });
            await pca.initialize();
            await pca.handleRedirectPromise();
        }
        return pca;
    }

    function isUserCancelledAuth(e) {
        if (!e) return false;
        const msg = String((e && e.message) || e || '');
        const code = String((e && (e.errorCode || e.code)) || '');
        return (
            /abgebrochen|cancelled|canceled|user_cancelled/i.test(msg) ||
            /user_cancelled/i.test(code)
        );
    }

    function isPopupWindowError(e) {
        if (!e) return false;
        const code = String((e.errorCode || e.code) || '');
        const msg = String((e && e.message) || e || '');
        return (
            code === 'popup_window_error' ||
            /popup_window_error/i.test(msg) ||
            /error opening popup/i.test(msg)
        );
    }

    function rememberPostLoginReturnUrl() {
        const url = window.location.href;
        try {
            if (typeof window.ms365AuthRememberReturnUrl === 'function') {
                window.ms365AuthRememberReturnUrl(url);
                return;
            }
            sessionStorage.setItem('ms365-post-login-url', url);
        } catch {
            /* ignore */
        }
    }

    async function waitForMs365AuthUi(timeoutMs) {
        const limit = typeof timeoutMs === 'number' ? timeoutMs : 12000;
        const start = Date.now();
        while (Date.now() - start < limit) {
            if (
                typeof window.ms365AuthAcquireTokenPopup === 'function' ||
                typeof window.ms365AuthAcquireToken === 'function'
            ) {
                return true;
            }
            const tag = document.getElementById('ms365GlobalAuthUiScript');
            const linked = document.querySelector('script[src*="msal-auth-ui"]');
            if (!tag && !linked) {
                return false;
            }
            await sleep(40);
        }
        return (
            typeof window.ms365AuthAcquireTokenPopup === 'function' ||
            typeof window.ms365AuthAcquireToken === 'function'
        );
    }

    async function acquireGraphTokenViaAuthUi(scopeList) {
        if (typeof window.ms365AuthEnsureInitialized === 'function') {
            try {
                await window.ms365AuthEnsureInitialized();
            } catch {
                /* MSAL-Widget optional */
            }
        }
        if (typeof window.ms365AuthAcquireTokenSilent === 'function') {
            try {
                return await window.ms365AuthAcquireTokenSilent(scopeList);
            } catch {
                /* nicht angemeldet, fehlender Consent oder andere Scopes */
            }
        }
        if (typeof window.ms365AuthAcquireTokenPopup === 'function') {
            try {
                return await window.ms365AuthAcquireTokenPopup(scopeList);
            } catch (e) {
                if (isUserCancelledAuth(e)) {
                    throw e;
                }
                if (typeof window.ms365AuthAcquireToken === 'function') {
                    return window.ms365AuthAcquireToken(scopeList);
                }
                throw e;
            }
        }
        if (typeof window.ms365AuthAcquireToken === 'function') {
            return window.ms365AuthAcquireToken(scopeList);
        }
        return null;
    }

    async function getGraphTokenFor(kind) {
        const mod = await loadScopeMod();
        if (!mod || typeof mod.scopesForGraphKind !== 'function') {
            throw new Error('Scope-Katalog nicht geladen (auth-login-scopes.js).');
        }
        return getGraphToken(mod.scopesForGraphKind(kind));
    }

    async function getGraphToken(scopes) {
        const scopeList = Array.isArray(scopes) && scopes.length ? scopes : GRAPH_SCOPES;
        let needsIt = false;
        try {
            const scopeMod = await loadScopeMod();
            needsIt = !!(scopeMod && scopeMod.scopesRequireItApp && scopeMod.scopesRequireItApp(scopeList));
        } catch {
            needsIt = false;
        }
        if (needsIt) {
            const itMod = await loadItMod();
            return itMod.acquireItAppToken(scopeList, { mode: 'popup' });
        }
        await waitForMs365AuthUi();
        const viaUi = await acquireGraphTokenViaAuthUi(scopeList);
        if (viaUi) return viaUi;
        const instance = await getPca();
        let accounts = instance.getAllAccounts();
        if (!accounts.length) {
            try {
                await instance.loginPopup({ scopes: scopeList, prompt: 'select_account' });
            } catch (e) {
                if (!isUserCancelledAuth(e) && isPopupWindowError(e)) {
                    rememberPostLoginReturnUrl();
                    await instance.loginRedirect({
                        scopes: scopeList,
                        prompt: 'select_account',
                        redirectStartPage: window.location.href
                    });
                    throw new Error('Weiterleitung zur Anmeldung …');
                }
                throw e;
            }
            accounts = instance.getAllAccounts();
        }
        if (!accounts.length) {
            throw new Error('Anmeldung abgebrochen.');
        }
        const req = { scopes: scopeList, account: accounts[0] };
        try {
            return (await instance.acquireTokenSilent(req)).accessToken;
        } catch (e) {
            if (isInteractionRequired(e)) {
                try {
                    return (await instance.acquireTokenPopup(req)).accessToken;
                } catch (pe) {
                    if (!isUserCancelledAuth(pe) && isPopupWindowError(pe)) {
                        rememberPostLoginReturnUrl();
                        await instance.acquireTokenRedirect({
                            ...req,
                            redirectStartPage: window.location.href
                        });
                        throw new Error('Weiterleitung zur Anmeldung …');
                    }
                    throw pe;
                }
            }
            throw e;
        }
    }

    function sleep(ms) {
        return new Promise(function (r) {
            setTimeout(r, ms);
        });
    }

    async function graphRequest(method, path, token, body, extraHeaders) {
        token = await ensureTokenForGraphCall(method, path, token);
        const url = path.indexOf('http') === 0 ? path : 'https://graph.microsoft.com/v1.0' + path;
        let attempt = 0;
        while (true) {
            const headers = { Authorization: 'Bearer ' + token };
            if (extraHeaders && typeof extraHeaders === 'object') {
                Object.assign(headers, extraHeaders);
            }
            if (body !== undefined) headers['Content-Type'] = 'application/json';
            const res = await fetch(url, {
                method: method,
                headers: headers,
                body: body !== undefined ? JSON.stringify(body) : undefined
            });
            if (res.status === 429 && attempt < 8) {
                const ra = parseInt(res.headers.get('Retry-After') || '5', 10);
                // OneNote throttled oft hart – nicht minutenlang blockieren
                const isOnenote = /\/onenote\//i.test(url);
                const waitSec = isOnenote
                    ? Math.min(isNaN(ra) ? 3 : ra, 8)
                    : isNaN(ra)
                      ? 5
                      : ra;
                const maxAttempts = isOnenote ? 3 : 8;
                if (attempt >= maxAttempts) return res;
                await sleep(waitSec * 1000);
                attempt++;
                continue;
            }
            return res;
        }
    }

    async function graphJson(method, path, token, body, extraHeaders) {
        const res = await graphRequest(method, path, token, body, extraHeaders);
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
                typeof data === 'object' && data && data.error ? JSON.stringify(data.error) : text || String(res.status);
            throw new Error(method + ' ' + path + ': ' + msg);
        }
        return data || {};
    }

    async function graphRawRequest(method, path, token, body, extraHeaders) {
        token = await ensureTokenForGraphCall(method, path, token);
        const url = path.indexOf('http') === 0 ? path : 'https://graph.microsoft.com/v1.0' + path;
        let attempt = 0;
        while (true) {
            const headers = { Authorization: 'Bearer ' + token };
            if (extraHeaders && typeof extraHeaders === 'object') {
                Object.assign(headers, extraHeaders);
            }
            const res = await fetch(url, {
                method: method,
                headers: headers,
                body: body !== undefined ? body : undefined
            });
            if (res.status === 429 && attempt < 8) {
                const ra = parseInt(res.headers.get('Retry-After') || '5', 10);
                // OneNote throttled oft hart – nicht minutenlang blockieren
                const isOnenote = /\/onenote\//i.test(url);
                const waitSec = isOnenote
                    ? Math.min(isNaN(ra) ? 3 : ra, 8)
                    : isNaN(ra)
                      ? 5
                      : ra;
                const maxAttempts = isOnenote ? 3 : 8;
                if (attempt >= maxAttempts) return res;
                await sleep(waitSec * 1000);
                attempt++;
                continue;
            }
            return res;
        }
    }

    const GROUP_PHOTO_MAX_BYTES = 4 * 1024 * 1024;

    function groupPhotoInitials(displayName) {
        const s = String(displayName || '').trim();
        if (!s) return '?';
        const parts = s.split(/\s+/).filter(Boolean);
        if (parts.length >= 2) {
            return (parts[0].charAt(0) + parts[1].charAt(0)).toUpperCase();
        }
        return s.slice(0, 2).toUpperCase();
    }

    async function fetchGroupPhotoBlob(token, groupId) {
        const gid = encodeURIComponent(normStr(groupId));
        if (!gid) return null;
        const path = '/groups/' + gid + '/photo/$value';
        const res = await graphRawRequest('GET', path, token);
        if (res.status === 404) return null;
        if (!res.ok) {
            const text = await res.text();
            throw new Error('GET ' + path + ': ' + (text || String(res.status)));
        }
        return res.blob();
    }

    /**
     * Profilbild eines Users (klein). 404 → null (kein Foto).
     * @param {string} token
     * @param {string} userKey E-Mail / UPN / Object-ID
     * @param {'48x48'|'64x64'|'96x96'|'120x120'|'240x240'|'360x360'|'432x432'|'504x504'|'648x648'} [size]
     */
    async function fetchUserPhotoBlob(token, userKey, size) {
        const key = encodeURIComponent(normStr(userKey));
        if (!key) return null;
        const dim = normStr(size) || '48x48';
        const path =
            dim && /^\d+x\d+$/.test(dim)
                ? '/users/' + key + '/photos/' + dim + '/$value'
                : '/users/' + key + '/photo/$value';
        const res = await graphRawRequest('GET', path, token);
        if (res.status === 404) return null;
        if (!res.ok) {
            // Manche Tenants liefern 400 wenn kein Foto – wie 404 behandeln
            if (res.status === 400 || res.status === 403) return null;
            const text = await res.text();
            throw new Error('GET ' + path + ': ' + (text || String(res.status)));
        }
        return res.blob();
    }

    function userPhotoInitials(displayName) {
        return groupPhotoInitials(displayName);
    }

    async function setGroupPhoto(token, groupId, imageBlob, contentType) {
        const gid = encodeURIComponent(normStr(groupId));
        if (!gid) throw new Error('Gruppen-ID fehlt.');
        const blob = imageBlob instanceof Blob ? imageBlob : null;
        if (!blob || !blob.size) throw new Error('Kein Bild.');
        if (blob.size > GROUP_PHOTO_MAX_BYTES) {
            throw new Error('Bild zu groß (max. 4 MB).');
        }
        const ct = normStr(contentType || blob.type || 'image/jpeg') || 'image/jpeg';
        const path = '/groups/' + gid + '/photo/$value';
        const res = await graphRawRequest('PUT', path, token, blob, { 'Content-Type': ct });
        if (!res.ok) {
            const text = await res.text();
            throw new Error('PUT ' + path + ': ' + (text || String(res.status)));
        }
        noteAction({
            tool: 'graph',
            action: 'groupPhotoSet',
            target: decodeURIComponent(gid),
            summary: 'Gruppenbild gesetzt'
        });
    }

    async function deleteGroupPhoto(token, groupId) {
        const gid = encodeURIComponent(normStr(groupId));
        if (!gid) throw new Error('Gruppen-ID fehlt.');
        const path = '/groups/' + gid + '/photo/$value';
        const res = await graphRawRequest('DELETE', path, token);
        if (res.status === 404) return;
        if (!res.ok) {
            const text = await res.text();
            throw new Error('DELETE ' + path + ': ' + (text || String(res.status)));
        }
        noteAction({
            tool: 'graph',
            action: 'groupPhotoDelete',
            target: decodeURIComponent(gid),
            summary: 'Gruppenbild entfernt'
        });
    }

    async function setTeamPhoto(token, teamId, imageBlob, contentType) {
        const tid = encodeURIComponent(normStr(teamId));
        if (!tid) throw new Error('Team-ID fehlt.');
        const blob = imageBlob instanceof Blob ? imageBlob : null;
        if (!blob || !blob.size) throw new Error('Kein Bild.');
        if (blob.size > GROUP_PHOTO_MAX_BYTES) {
            throw new Error('Bild zu groß (max. 4 MB).');
        }
        const ct = normStr(contentType || blob.type || 'image/jpeg') || 'image/jpeg';
        const path = '/teams/' + tid + '/photo/$value';
        const res = await graphRawRequest('PUT', path, token, blob, { 'Content-Type': ct });
        if (!res.ok) {
            const text = await res.text();
            throw new Error('PUT ' + path + ': ' + (text || String(res.status)));
        }
        noteAction({
            tool: 'graph',
            action: 'teamPhotoSet',
            target: decodeURIComponent(tid),
            summary: 'Teams-Bild gesetzt'
        });
    }

    /**
     * Teams-Foto entfernen. Graph unterstützt DELETE für Teams laut Doku oft nicht –
     * Fehler werden abgefangen und als { ok: false } zurückgegeben.
     */
    async function deleteTeamPhoto(token, teamId) {
        const tid = encodeURIComponent(normStr(teamId));
        if (!tid) throw new Error('Team-ID fehlt.');
        const path = '/teams/' + tid + '/photo/$value';
        const res = await graphRawRequest('DELETE', path, token);
        if (res.status === 404) {
            return { ok: true, skipped: true, reason: 'Kein Teams-Bild vorhanden.' };
        }
        if (!res.ok) {
            const text = await res.text();
            return {
                ok: false,
                reason:
                    res.status === 405 || res.status === 501
                        ? 'Teams-Bild kann per Graph nicht gelöscht werden (Microsoft-Limitierung).'
                        : 'DELETE ' + path + ': ' + (text || String(res.status))
            };
        }
        noteAction({
            tool: 'graph',
            action: 'teamPhotoDelete',
            target: decodeURIComponent(tid),
            summary: 'Teams-Bild entfernt'
        });
        return { ok: true };
    }

    async function syncTeamPhotoForGroup(token, groupId, mode, imageBlob, contentType, opts) {
        const gid = normStr(groupId);
        if (!gid) return { ok: false, skipped: true, reason: 'Gruppen-ID fehlt.' };
        const o = opts && typeof opts === 'object' ? opts : {};
        let hasTeam = o.hasTeam === true || o.hasTeam === false ? o.hasTeam : null;
        if (hasTeam === null) {
            try {
                const g = await fetchGroup(token, gid);
                hasTeam = groupHasTeam(g);
            } catch {
                return { ok: false, skipped: true, reason: 'Team-Status unbekannt.' };
            }
        }
        if (!hasTeam) {
            return { ok: true, skipped: true, reason: 'Kein Microsoft Team.' };
        }
        try {
            if (mode === 'set') {
                await setTeamPhoto(token, gid, imageBlob, contentType);
                return { ok: true };
            }
            if (mode === 'delete') {
                return await deleteTeamPhoto(token, gid);
            }
        } catch (e) {
            return { ok: false, reason: String(e && e.message ? e.message : e) };
        }
        return { ok: false, reason: 'Unbekannter Modus.' };
    }

    function teamPhotoSyncHint(result) {
        if (!result || result.skipped) return '';
        if (result.ok && !result.skipped) return ' Teams-Bild mitgesetzt.';
        const r = String(result.reason || '').trim();
        if (!r) return ' Teams-Bild konnte nicht mitgesetzt werden.';
        return ' Teams: ' + r;
    }

    function odataEscape(s) {
        return String(s).replace(/'/g, "''");
    }

    function sanitizeMailNickname(name) {
        let n = String(name || '')
            .replace(/[^0-9a-zA-Z]/g, '')
            .slice(0, 60);
        if (!n) n = 'group';
        return n.toLowerCase();
    }

    /** group.mailNickname: unzulässig u. a. laut Microsoft Learn (validateProperties): @ ( ) \ [ ] " ; : < > , Leerzeichen */
    const GRAPH_MAILNICKNAME_INVALID = /[@()[\]\\";:<>,\s]/;

    function sanitizeUnifiedGroupMailNickname(raw) {
        const s = String(raw ?? '')
            .trim()
            .toLowerCase();
        let out = '';
        for (let i = 0; i < s.length; i++) {
            const c = s.charCodeAt(i);
            if (c < 32 || c === 127 || c > 127) continue;
            const ch = s.charAt(i);
            if (GRAPH_MAILNICKNAME_INVALID.test(ch)) continue;
            out += ch;
        }
        if (!out) out = 'group';
        return out.slice(0, 60);
    }

    function isUnifiedGroup(g) {
        const gt = g && g.groupTypes;
        return Array.isArray(gt) && gt.indexOf('Unified') !== -1;
    }

    function escapeSearchPhrase(raw) {
        return String(raw || '')
            .replace(/"/g, '\\"')
            .replace(/\r?\n/g, ' ')
            .trim();
    }

    const GROUP_SEARCH_SELECT =
        'id,displayName,mail,mailNickname,groupTypes,description,securityEnabled,mailEnabled';

    function sortLinkableGroups(list) {
        const rank = function (g) {
            const kind = inferGroupKind(g);
            if (kind === 'unified') return 0;
            if (kind === 'mailSecurity') return 1;
            if (kind === 'security') return 2;
            if (kind === 'distribution') return 3;
            return 9;
        };
        return (Array.isArray(list) ? list.slice() : []).sort(function (a, b) {
            return rank(a) - rank(b);
        });
    }

    async function searchUnifiedGroups(token, queryRaw) {
        const q = normStr(queryRaw);
        if (!q) return [];
        try {
            const phrase = escapeSearchPhrase(q);
            const aqs =
                '(displayName:' +
                phrase +
                ' OR mail:' +
                phrase +
                ' OR mailNickname:' +
                phrase +
                ' OR description:' +
                phrase +
                ')';
            const path =
                '/groups?$search=' +
                encodeURIComponent('"' + aqs + '"') +
                '&$select=' +
                encodeURIComponent(GROUP_SEARCH_SELECT) +
                '&$top=25';
            const data = await graphJson('GET', path, token, undefined, { ConsistencyLevel: 'eventual' });
            const list = (data && data.value) || [];
            return list.filter(isUnifiedGroup);
        } catch {
            // fallback
        }
        const esc = odataEscape(q);
        const filter =
            "groupTypes/any(c:c eq 'Unified') and (" +
            "startswith(displayName,'" +
            esc +
            "') or startswith(mailNickname,'" +
            esc +
            "') or startswith(mail,'" +
            esc +
            "') )";
        const path =
            '/groups?$filter=' +
            encodeURIComponent(filter) +
            '&$select=' +
            encodeURIComponent(GROUP_SEARCH_SELECT) +
            '&$top=25';
        const data = await graphJson('GET', path, token, undefined);
        return data.value || [];
    }

    /**
     * Suche für Klassen-/AG-Verknüpfung: Unified und E-Mail-Sicherheitsgruppen (kein Create).
     * @returns {Promise<object[]>}
     */
    async function searchLinkableGroups(token, queryRaw) {
        const q = normStr(queryRaw);
        if (!q) return [];
        try {
            const phrase = escapeSearchPhrase(q);
            const aqs =
                '(displayName:' +
                phrase +
                ' OR mail:' +
                phrase +
                ' OR mailNickname:' +
                phrase +
                ' OR description:' +
                phrase +
                ')';
            const path =
                '/groups?$search=' +
                encodeURIComponent('"' + aqs + '"') +
                '&$select=' +
                encodeURIComponent(GROUP_SEARCH_SELECT) +
                '&$top=40';
            const data = await graphJson('GET', path, token, undefined, { ConsistencyLevel: 'eventual' });
            return sortLinkableGroups((data && data.value) || []);
        } catch {
            /* Fallback unten */
        }
        const esc = odataEscape(q);
        const filter =
            "startswith(displayName,'" +
            esc +
            "') or startswith(mailNickname,'" +
            esc +
            "') or startswith(mail,'" +
            esc +
            "')";
        const path =
            '/groups?$filter=' +
            encodeURIComponent(filter) +
            '&$select=' +
            encodeURIComponent(GROUP_SEARCH_SELECT) +
            '&$top=40';
        const data = await graphJson('GET', path, token, undefined);
        return sortLinkableGroups((data && data.value) || []);
    }

    async function fetchGroup(token, id) {
        const path =
            '/groups/' +
            encodeURIComponent(id) +
            '?$select=' +
            encodeURIComponent(
                'id,displayName,mail,mailNickname,groupTypes,description,visibility,createdDateTime,expirationDateTime,renewedDateTime,resourceProvisioningOptions,securityEnabled,mailEnabled'
            );
        const g = await graphJson('GET', path, token, undefined);
        if (g && !g.expirationDateTime) {
            try {
                const extra = await graphJson(
                    'GET',
                    'https://graph.microsoft.com/beta/groups/' +
                        encodeURIComponent(id) +
                        '?$select=' +
                        encodeURIComponent('expirationDateTime,renewedDateTime'),
                    token
                );
                if (extra && extra.expirationDateTime) g.expirationDateTime = extra.expirationDateTime;
                if (extra && extra.renewedDateTime && !g.renewedDateTime) g.renewedDateTime = extra.renewedDateTime;
            } catch {
                /* v1.0 bleibt */
            }
        }
        return g;
    }

    function groupHasTeam(g) {
        const opts = g && g.resourceProvisioningOptions;
        return Array.isArray(opts) && opts.indexOf('Team') !== -1;
    }

    function groupArtLabel(g) {
        if (isUnifiedGroup(g)) return 'Microsoft 365‑Gruppe';
        if (g && g.securityEnabled && g.mailEnabled) return 'E-Mail-Sicherheitsgruppe';
        if (g && g.securityEnabled && !g.mailEnabled) return 'Sicherheitsgruppe';
        if (g && g.mailEnabled) return 'Verteilerliste';
        return '–';
    }

    /**
     * Kanonischer Gruppentyp für Organigramm-Anbindung.
     * @returns {'unified'|'security'|'mailSecurity'|'distribution'|''}
     */
    function inferGroupKind(g) {
        if (!g || typeof g !== 'object') return '';
        if (isUnifiedGroup(g)) return 'unified';
        if (g.securityEnabled && g.mailEnabled) return 'mailSecurity';
        if (g.securityEnabled && !g.mailEnabled) return 'security';
        if (g.mailEnabled) return 'distribution';
        return '';
    }

    async function createSecurityGroup(token, displayName, mailNickname, description) {
        const nick = sanitizeUnifiedGroupMailNickname(mailNickname);
        const body = {
            displayName: String(displayName).trim(),
            description: description || 'MS365-Schul-Tools – Sicherheitsgruppe',
            mailNickname: nick,
            mailEnabled: false,
            securityEnabled: true,
            groupTypes: []
        };
        const group = await graphJson('POST', '/groups', token, body);
        noteAction({
            tool: 'graph',
            action: 'create-security-group',
            target: nick,
            summary: 'Sicherheitsgruppe angelegt: ' + body.displayName
        });
        return group;
    }

    async function createMailEnabledSecurityGroup(token, displayName, mailNickname, description) {
        const nick = sanitizeUnifiedGroupMailNickname(mailNickname);
        const body = {
            displayName: String(displayName).trim(),
            description: description || 'MS365-Schul-Tools – E-Mail-Sicherheitsgruppe',
            mailNickname: nick,
            mailEnabled: true,
            securityEnabled: true,
            groupTypes: []
        };
        const group = await graphJson('POST', '/groups', token, body);
        noteAction({
            tool: 'graph',
            action: 'create-mail-security-group',
            target: nick,
            summary: 'E-Mail-Sicherheitsgruppe angelegt: ' + body.displayName
        });
        return group;
    }

    /** Cloud-Verteiler (mailEnabled, ohne Unified/Team). */
    async function createDistributionGroup(token, displayName, mailNickname, description) {
        const nick = sanitizeUnifiedGroupMailNickname(mailNickname);
        const body = {
            displayName: String(displayName).trim(),
            description: description || 'MS365-Schul-Tools – Verteilerliste',
            mailNickname: nick,
            mailEnabled: true,
            securityEnabled: false,
            groupTypes: []
        };
        const group = await graphJson('POST', '/groups', token, body);
        noteAction({
            tool: 'graph',
            action: 'create-distribution-group',
            target: nick,
            summary: 'Verteilerliste angelegt: ' + body.displayName
        });
        return group;
    }

    /**
     * @param {string} token
     * @param {'unified'|'security'|'mailSecurity'|'distribution'} kind
     * @param {string} displayName
     * @param {string} mailNickname
     * @param {string} [description]
     */
    async function createGroupByKind(token, kind, displayName, mailNickname, description) {
        const k = String(kind || 'unified');
        if (k === 'groupChat' || k === 'gruppenchat' || k === 'chat') {
            throw new Error(
                'Teams-Gruppenchats werden nicht über die Entra-Gruppen-API angelegt (KlassenChats-Werkzeug nutzen).'
            );
        }
        if (k === 'security') return createSecurityGroup(token, displayName, mailNickname, description);
        if (k === 'mailSecurity') {
            return createMailEnabledSecurityGroup(token, displayName, mailNickname, description);
        }
        if (k === 'distribution') {
            return createDistributionGroup(token, displayName, mailNickname, description);
        }
        return createUnifiedGroup(token, displayName, mailNickname, description);
    }

    function teamDeepLink(groupId, tenantId) {
        const gid = String(groupId || '').trim();
        if (!gid) return '';
        const tid = String(tenantId || '').trim();
        let url =
            'https://teams.microsoft.com/l/team/' +
            encodeURIComponent(gid) +
            '/conversations?groupId=' +
            encodeURIComponent(gid);
        if (tid) url += '&tenantId=' + encodeURIComponent(tid);
        return url;
    }

    async function getTenantId() {
        try {
            const instance = await getPca();
            const accounts = instance.getAllAccounts();
            const a = accounts[0];
            if (!a) return '';
            return String(a.tenantId || (a.idTokenClaims && a.idTokenClaims.tid) || '').trim();
        } catch {
            return '';
        }
    }

    async function fetchTeamWebUrl(token, groupId) {
        const gid = String(groupId || '').trim();
        if (!gid) return '';
        try {
            const t = await graphJson(
                'GET',
                '/teams/' + encodeURIComponent(gid) + '?$select=' + encodeURIComponent('id,webUrl'),
                token
            );
            const w = t && t.webUrl ? String(t.webUrl).trim() : '';
            if (w) return w;
        } catch {
            /* Fallback unten */
        }
        return teamDeepLink(gid, await getTenantId());
    }

    async function patchGroup(token, groupId, opts) {
        const o = opts && typeof opts === 'object' ? opts : {};
        const body = {};
        if (o.displayName !== undefined && o.displayName !== null) {
            body.displayName = String(o.displayName).trim();
        }
        if (o.description !== undefined && o.description !== null) {
            body.description = String(o.description).trim();
        }
        const vis = o.visibility !== undefined && o.visibility !== null ? String(o.visibility).trim() : '';
        if (vis === 'Private' || vis === 'Public') {
            body.visibility = vis;
        }
        if (o.mailNickname !== undefined && o.mailNickname !== null) {
            body.mailNickname = sanitizeUnifiedGroupMailNickname(o.mailNickname);
        }
        if (!Object.keys(body).length) return {};
        try {
            const res = await graphJson('PATCH', '/groups/' + encodeURIComponent(groupId), token, body);
            noteAction({
                tool: 'graph',
                action: 'patch-group',
                target: String(groupId),
                summary: 'Gruppe aktualisiert' + (body.displayName ? ': ' + body.displayName : '')
            });
            return res;
        } catch (e) {
            noteAction({
                tool: 'graph',
                action: 'patch-group',
                target: String(groupId),
                summary: String(e && e.message ? e.message : e),
                result: 'error'
            });
            throw e;
        }
    }

    async function patchGroupDisplayName(token, groupId, displayName, description) {
        return patchGroup(token, groupId, { displayName: displayName, description: description });
    }

    async function renewGroup(token, groupId) {
        return graphJson('POST', '/groups/' + encodeURIComponent(groupId) + '/renew', token, undefined);
    }

    function userRef(userId) {
        return 'https://graph.microsoft.com/v1.0/users/' + userId;
    }

    function directoryObjectRef(id) {
        return 'https://graph.microsoft.com/v1.0/directoryObjects/' + id;
    }

    function personLabel(p) {
        if (!p || typeof p !== 'object') return '';
        const dn = p.displayName ? String(p.displayName).trim() : '';
        const upn = p.userPrincipalName || p.mail ? String(p.userPrincipalName || p.mail).trim() : '';
        if (dn && upn && dn !== upn) return dn + ' (' + upn + ')';
        return dn || upn || (p.id ? String(p.id) : '');
    }

    function isDuplicateMemberError(e) {
        const m = String((e && e.message) || e || '');
        return (
            m.indexOf('added object references already exist') !== -1 ||
            m.indexOf('One or more added object references already exist') !== -1 ||
            m.indexOf('already exist') !== -1
        );
    }

    function compareDe(a, b) {
        try {
            return String(a || '').localeCompare(String(b || ''), 'de', { sensitivity: 'base' });
        } catch {
            return String(a || '').localeCompare(String(b || ''));
        }
    }

    async function fetchAllPagesSimple(token, initialPath, maxItems, onProgress) {
        const limit = typeof maxItems === 'number' && maxItems > 0 ? maxItems : 4000;
        const out = [];
        let next = initialPath;
        let pages = 0;
        while (next && pages < 40 && out.length < limit) {
            pages++;
            const data = await graphJson('GET', next, token, undefined);
            const vals = data.value;
            if (Array.isArray(vals)) {
                for (let i = 0; i < vals.length; i++) out.push(vals[i]);
            }
            next = data['@odata.nextLink'] || null;
            if (typeof onProgress === 'function') onProgress(out.length, pages, !!next);
        }
        return out;
    }

    async function fetchSubscribedSkus(token) {
        try {
            const data = await graphJson(
                'GET',
                '/subscribedSkus?$select=' +
                    encodeURIComponent('skuId,skuPartNumber,prepaidUnits,consumedUnits,capabilityStatus'),
                token,
                undefined
            );
            const list = Array.isArray(data.value) ? data.value : [];
            return { ok: true, skus: list };
        } catch (e) {
            return { ok: false, skus: [], error: e };
        }
    }

    function skuLookupFromSubscribed(skus) {
        const map = new Map();
        (Array.isArray(skus) ? skus : []).forEach(function (s) {
            const id = String((s && s.skuId) || '').toLowerCase();
            if (!id) return;
            map.set(id, {
                skuId: id,
                skuPartNumber: String((s && s.skuPartNumber) || '')
            });
        });
        return map;
    }

    async function fetchUsersWithAssignedLicenses(token, onProgress) {
        const path = '/users?$select=' + encodeURIComponent(USER_LICENSE_SELECT) + '&$top=999';
        return fetchAllPagesSimple(token, path, 8000, onProgress);
    }

    async function fetchUsersByAssignedSkuIds(token, skuIds, onProgress) {
        const ids = (Array.isArray(skuIds) ? skuIds : [])
            .map(function (id) {
                return String(id || '').toLowerCase();
            })
            .filter(Boolean);
        const byId = new Map();
        let filterFailed = 0;
        for (let i = 0; i < ids.length; i++) {
            const skuId = ids[i];
            const filter = "assignedLicenses/any(s:s/skuId eq " + skuId + ")";
            const path =
                '/users?$filter=' +
                encodeURIComponent(filter) +
                '&$select=' +
                encodeURIComponent(USER_LICENSE_SELECT) +
                '&$top=999';
            try {
                const batch = await fetchAllPagesSimple(token, path, 4000, function (count) {
                    if (typeof onProgress === 'function') {
                        onProgress(byId.size + count, i + 1, ids.length);
                    }
                });
                for (let j = 0; j < batch.length; j++) {
                    const u = batch[j];
                    if (u && u.id) byId.set(u.id, u);
                }
            } catch {
                filterFailed++;
            }
        }
        if (!byId.size && filterFailed === ids.length && ids.length) {
            return fetchUsersWithAssignedLicenses(token, onProgress);
        }
        return Array.from(byId.values());
    }

    async function searchUsers(token, query) {
        const q = normStr(query);
        if (!q) return [];
        const esc = odataEscape(q);
        let filter;
        if (q.indexOf('@') !== -1) {
            filter = "(mail eq '" + esc + "' or userPrincipalName eq '" + esc + "')";
        } else {
            filter =
                "(startswith(displayName,'" +
                esc +
                "') or startswith(userPrincipalName,'" +
                esc +
                "') or startswith(mail,'" +
                esc +
                "'))";
        }
        const path =
            '/users?$filter=' +
            encodeURIComponent(filter) +
            '&$select=' +
            encodeURIComponent(PERSON_SELECT) +
            '&$top=25';
        const data = await graphJson('GET', path, token, undefined);
        return data.value || [];
    }

    async function fetchGroupOwners(token, groupId) {
        const path =
            '/groups/' +
            encodeURIComponent(groupId) +
            '/owners?$select=' +
            encodeURIComponent(PERSON_SELECT) +
            '&$top=200';
        const owners = await fetchAllPagesSimple(token, path, 2000);
        owners.sort(function (a, b) {
            return compareDe(personLabel(a), personLabel(b));
        });
        return owners;
    }

    async function fetchGroupMemberCount(token, groupId) {
        const path = '/groups/' + encodeURIComponent(groupId) + '/members/$count';
        const res = await graphRequest('GET', path, token, undefined, { ConsistencyLevel: 'eventual' });
        const text = await res.text();
        if (!res.ok) return -1;
        const n = parseInt(String(text).trim(), 10);
        return isNaN(n) ? -1 : n;
    }

    async function fetchGroupMembers(token, groupId) {
        let next =
            '/groups/' +
            encodeURIComponent(groupId) +
            '/members?$select=' +
            encodeURIComponent(PERSON_SELECT) +
            '&$top=200';
        const out = [];
        let pages = 0;
        while (next && pages < 40 && out.length < 2000) {
            pages++;
            const data = await graphJson('GET', next, token, undefined);
            const vals = data.value || [];
            for (let i = 0; i < vals.length; i++) out.push(vals[i]);
            if (out.length >= 2000) break;
            next = data['@odata.nextLink'] || null;
        }
        out.sort(function (a, b) {
            return compareDe(personLabel(a), personLabel(b));
        });
        return { items: out, truncated: !!next || out.length >= 2000 };
    }

    async function addGroupOwner(token, groupId, userId) {
        await graphJson('POST', '/groups/' + encodeURIComponent(groupId) + '/owners/$ref', token, {
            '@odata.id': directoryObjectRef(userId)
        });
    }

    async function deleteUnifiedGroup(token, groupId) {
        const id = String(groupId || '').trim();
        if (!id) throw new Error('Gruppen-ID fehlt.');
        try {
            await graphJson('DELETE', '/groups/' + encodeURIComponent(id), token, undefined);
            noteAction({
                tool: 'graph',
                action: 'delete-group',
                target: id,
                summary: 'Gruppe gelöscht'
            });
        } catch (e) {
            noteAction({
                tool: 'graph',
                action: 'delete-group',
                target: id,
                summary: String(e && e.message ? e.message : e),
                result: 'error'
            });
            throw e;
        }
    }

    async function removeGroupOwner(token, groupId, ownerId) {
        await graphJson(
            'DELETE',
            '/groups/' + encodeURIComponent(groupId) + '/owners/' + encodeURIComponent(ownerId) + '/$ref',
            token,
            undefined
        );
    }

    async function removeGroupMember(token, groupId, memberId) {
        await graphJson(
            'DELETE',
            '/groups/' + encodeURIComponent(groupId) + '/members/' + encodeURIComponent(memberId) + '/$ref',
            token,
            undefined
        );
    }

    async function addOwnerWithMemberFallback(token, groupId, userId) {
        try {
            await addGroupOwner(token, groupId, userId);
        } catch (e1) {
            try {
                await graphAddMember(token, groupId, userId);
            } catch (e2) {
                if (!isDuplicateMemberError(e2)) throw e2;
            }
            await addGroupOwner(token, groupId, userId);
        }
    }

    async function resolveUserByEmail(token, email) {
        const em = normEmail(email);
        if (!em || em.indexOf('@') === -1) return null;
        const esc = odataEscape(em);
        const filter =
            "(mail eq '" +
            esc +
            "' or userPrincipalName eq '" +
            esc +
            "' or otherMails/any(x:x eq '" +
            esc +
            "'))";
        const path =
            '/users?$filter=' +
            encodeURIComponent(filter) +
            '&$select=' +
            encodeURIComponent(PERSON_SELECT) +
            '&$top=5';
        const data = await graphJson('GET', path, token, undefined);
        const list = data.value || [];
        return list[0] || null;
    }

    async function resolveUserByEmailForImport(token, email) {
        const em = normEmail(email);
        if (!em || em.indexOf('@') === -1) return null;
        const esc = odataEscape(em);
        const filter =
            "(mail eq '" +
            esc +
            "' or userPrincipalName eq '" +
            esc +
            "' or otherMails/any(x:x eq '" +
            esc +
            "'))";
        const path =
            '/users?$filter=' +
            encodeURIComponent(filter) +
            '&$select=' +
            encodeURIComponent(USER_LICENSE_SELECT) +
            '&$top=5';
        const data = await graphJson('GET', path, token, undefined);
        const list = data.value || [];
        return list[0] || null;
    }

    async function resolveUsersByEmailsForImport(token, emails) {
        const list = Array.isArray(emails) ? emails : [];
        const seen = new Set();
        const unique = [];
        list.forEach(function (raw) {
            const em = normEmail(raw);
            if (!em || em.indexOf('@') === -1 || seen.has(em)) return;
            seen.add(em);
            unique.push(em);
        });
        const out = [];
        for (let i = 0; i < unique.length; i++) {
            try {
                const u = await resolveUserByEmailForImport(token, unique[i]);
                if (u) out.push(u);
            } catch {
                /* Einzelner Treffer fehlgeschlagen – überspringen */
            }
        }
        return out;
    }

    /**
     * Baut aus Graph-User-Objekten einen E-Mail→User-Index (mail, UPN, otherMails).
     * @param {Array<object>} users
     * @returns {Map<string, object>}
     */
    function indexUsersByEmail(users) {
        const byEmail = new Map();
        function put(key, u) {
            const k = normEmail(key);
            if (!k || k.indexOf('@') === -1) return;
            if (!byEmail.has(k)) byEmail.set(k, u);
        }
        const list = Array.isArray(users) ? users : [];
        for (let i = 0; i < list.length; i++) {
            const u = list[i];
            if (!u || !u.id) continue;
            put(u.mail, u);
            put(u.userPrincipalName, u);
            const others = Array.isArray(u.otherMails) ? u.otherMails : [];
            for (let j = 0; j < others.length; j++) put(others[j], u);
        }
        return byEmail;
    }

    /**
     * Lädt User-Verzeichnis (mail/UPN/otherMails) und baut einen Lookup.
     * Effizient für Bulk-Abgleich vieler E-Mails (Klassenstärke / ganze Schule).
     * @param {string} token
     * @param {(loaded: number, pages: number, hasMore: boolean) => void} [onProgress]
     * @returns {Promise<Map<string, object>>}
     */
    async function buildUserEmailLookup(token, onProgress) {
        const select = 'id,displayName,mail,userPrincipalName,otherMails';
        const path = '/users?$select=' + encodeURIComponent(select) + '&$top=999';
        const users = await fetchAllPagesSimple(token, path, 20000, onProgress);
        return indexUsersByEmail(users);
    }

    /**
     * Löst viele E-Mails gegen Entra auf.
     * Ab ~25 Adressen: einmaliges Verzeichnis laden + lokaler Match (statt N Graph-Calls).
     * @param {string} token
     * @param {string[]} emails
     * @param {(p: { phase: string, loaded?: number, done?: number, total?: number }) => void} [onProgress]
     * @returns {Promise<{ byEmail: Map<string, object|null>, found: number, missed: number, mode: string, directorySize: number }>}
     */
    async function resolveUsersByEmailsBulk(token, emails, onProgress) {
        const list = Array.isArray(emails) ? emails : [];
        const seen = new Set();
        const unique = [];
        list.forEach(function (raw) {
            const em = normEmail(raw);
            if (!em || em.indexOf('@') === -1 || seen.has(em)) return;
            seen.add(em);
            unique.push(em);
        });
        const byEmail = new Map();
        let found = 0;
        let missed = 0;
        let directorySize = 0;
        if (!unique.length) {
            return { byEmail: byEmail, found: 0, missed: 0, mode: 'empty', directorySize: 0 };
        }

        const useDirectory = unique.length >= 25;
        if (useDirectory) {
            if (typeof onProgress === 'function') onProgress({ phase: 'directory', loaded: 0, total: unique.length });
            const lookup = await buildUserEmailLookup(token, function (loaded, pages, hasMore) {
                directorySize = loaded;
                if (typeof onProgress === 'function') {
                    onProgress({ phase: 'directory', loaded: loaded, pages: pages, hasMore: !!hasMore, total: unique.length });
                }
            });
            directorySize = Math.max(directorySize, lookup.size);
            for (let i = 0; i < unique.length; i++) {
                const em = unique[i];
                const u = lookup.get(em) || null;
                byEmail.set(em, u);
                if (u && u.id) found++;
                else missed++;
            }
            if (typeof onProgress === 'function') {
                onProgress({ phase: 'done', done: unique.length, total: unique.length, found: found, missed: missed });
            }
            return { byEmail: byEmail, found: found, missed: missed, mode: 'directory', directorySize: directorySize };
        }

        for (let i = 0; i < unique.length; i++) {
            const em = unique[i];
            if (typeof onProgress === 'function') {
                onProgress({ phase: 'lookup', done: i, total: unique.length });
            }
            try {
                const u = await resolveUserByEmail(token, em);
                if (u && u.id) {
                    byEmail.set(em, u);
                    found++;
                } else {
                    byEmail.set(em, null);
                    missed++;
                }
            } catch {
                byEmail.set(em, null);
                missed++;
            }
        }
        if (typeof onProgress === 'function') {
            onProgress({ phase: 'done', done: unique.length, total: unique.length, found: found, missed: missed });
        }
        return { byEmail: byEmail, found: found, missed: missed, mode: 'lookup', directorySize: 0 };
    }

    async function createUnifiedGroup(token, displayName, mailNickname, description) {
        const nick = sanitizeUnifiedGroupMailNickname(mailNickname);
        const body = {
            displayName: String(displayName).trim(),
            description: description || 'MS365-Schul-Tools – Microsoft 365-Gruppe',
            mailNickname: nick,
            mailEnabled: true,
            securityEnabled: false,
            groupTypes: ['Unified'],
            visibility: 'Private'
        };
        try {
            const group = await graphJson('POST', '/groups', token, body);
            await sleep(1500);
            noteAction({
                tool: 'graph',
                action: 'create-group',
                target: nick,
                summary: 'Gruppe angelegt: ' + String(displayName).trim()
            });
            return group;
        } catch (e) {
            noteAction({
                tool: 'graph',
                action: 'create-group',
                target: nick,
                summary: String(e && e.message ? e.message : e),
                result: 'error'
            });
            throw e;
        }
    }

    function buildPutTeamBody() {
        return {
            memberSettings: { allowCreatePrivateChannels: true, allowCreateUpdateChannels: true },
            messagingSettings: { allowUserEditMessages: true, allowUserDeleteMessages: true },
            funSettings: { allowGiphy: true, giphyContentRating: 'moderate' },
            guestSettings: { allowCreateUpdateChannels: false }
        };
    }

    async function provisionTeamForGroup(token, gid) {
        const teamUri = '/groups/' + encodeURIComponent(gid) + '/team';
        let lastError = null;
        for (let i = 0; i < 12; i++) {
            try {
                let group = null;
                try {
                    group = await fetchGroup(token, gid);
                } catch (e) {
                    lastError = e;
                    const replicationText = String(e && e.message ? e.message : e);
                    if (/404|NotFound|ItemNotFound|ResourceNotFound/i.test(replicationText)) {
                        await sleep(i < 3 ? 3000 : 5000);
                        token = await getGraphTokenFor('team-write');
                        continue;
                    }
                }
                if (group && groupHasTeam(group)) return;
                await graphJson('PUT', teamUri, token, buildPutTeamBody());
                return;
            } catch (e) {
                lastError = e;
                const msg = String(e && e.message ? e.message : e);
                const looksLikeReplication =
                    /404|NotFound|ItemNotFound|Request_ResourceNotFound|ResourceNotFound|Failed to execute MS Graph backend request/i.test(msg);
                const looksLikeConflict =
                    /\b409\b|Conflict|already exist|already provisioned/i.test(msg);
                if (looksLikeConflict) {
                    try {
                        const group = await fetchGroup(token, gid);
                        if (group && groupHasTeam(group)) return;
                    } catch {
                        /* Keep retrying replication */
                    }
                }
                if (i < 7 && looksLikeReplication) {
                    await sleep(5000);
                    token = await getGraphTokenFor('team-write');
                    continue;
                }
                if (i < 11 && (looksLikeReplication || looksLikeConflict)) {
                    await sleep(i < 6 ? 5000 : 8000);
                    token = await getGraphTokenFor('team-write');
                    continue;
                }
                throw e;
            }
        }
        throw lastError || new Error('Microsoft Team konnte nicht bereitgestellt werden.');
    }

    async function graphAddMember(token, groupId, userId) {
        await graphJson('POST', '/groups/' + encodeURIComponent(groupId) + '/members/$ref', token, {
            '@odata.id': directoryObjectRef(userId)
        });
    }

    async function ensureOwners(token, groupId, ownerEmails) {
        const emails = Array.isArray(ownerEmails) ? ownerEmails : [];
        let added = 0;
        for (let i = 0; i < emails.length; i++) {
            const em = emails[i];
            try {
                const u = await resolveUserByEmail(token, em);
                if (!u || !u.id) continue;
                try {
                    await graphJson('POST', '/groups/' + encodeURIComponent(groupId) + '/owners/$ref', token, {
                        '@odata.id': userRef(u.id)
                    });
                    added++;
                } catch (e) {
                    if (!isDuplicateMemberError(e)) {
                        // ignore einzelne Fehler
                    }
                }
            } catch {
                // ignore
            }
            if ((i + 1) % 6 === 0) await sleep(120);
        }
        if (added === 0) {
            try {
                const me = await graphJson('GET', '/me', token, undefined);
                const meId = me && me.id;
                if (meId) {
                    try {
                        await graphJson('POST', '/groups/' + encodeURIComponent(groupId) + '/owners/$ref', token, {
                            '@odata.id': userRef(meId)
                        });
                    } catch (e) {
                        if (!isDuplicateMemberError(e)) throw e;
                    }
                    try {
                        await graphJson('POST', '/groups/' + encodeURIComponent(groupId) + '/members/$ref', token, {
                            '@odata.id': userRef(meId)
                        });
                    } catch (e) {
                        if (!isDuplicateMemberError(e)) throw e;
                    }
                }
            } catch {
                // optional
            }
        }
    }

    async function syncEmailsToGroup(token, groupId, emails, label, onLog) {
        const log =
            onLog ||
            function () {
                /* noop */
            };
        let ok = 0;
        let skip = 0;
        let fail = 0;
        for (let i = 0; i < emails.length; i++) {
            const em = emails[i];
            try {
                const u = await resolveUserByEmail(token, em);
                if (!u || !u.id) {
                    log(label + ': Kein Benutzer für ' + em, 'warn');
                    fail++;
                    continue;
                }
                try {
                    await graphAddMember(token, groupId, u.id);
                    ok++;
                    log(label + ': ' + em + ' → Mitglied', 'ok');
                } catch (e) {
                    if (isDuplicateMemberError(e)) {
                        skip++;
                        log(label + ': ' + em + ' (war schon Mitglied)', 'warn');
                    } else {
                        fail++;
                        log(label + ': ' + em + ' — ' + (e.message || e), 'err');
                    }
                }
            } catch (e) {
                fail++;
                log(label + ': ' + em + ' — ' + (e.message || e), 'err');
            }
            // N2: staerkeres Throttling bei grossen Listen (429-Schutz)
            if ((i + 1) % 5 === 0) await sleep(emails.length > 80 ? 280 : 160);
        }
        return { ok: ok, skip: skip, fail: fail };
    }

    async function removeEmailsFromGroup(token, groupId, emails, label, onLog) {
        const log =
            onLog ||
            function () {
                /* noop */
            };
        let ok = 0;
        let skip = 0;
        let fail = 0;
        for (let i = 0; i < emails.length; i++) {
            const em = emails[i];
            try {
                const u = await resolveUserByEmail(token, em);
                if (!u || !u.id) {
                    log(label + ': Kein Benutzer für ' + em, 'warn');
                    fail++;
                    continue;
                }
                try {
                    await removeGroupMember(token, groupId, u.id);
                    ok++;
                    log(label + ': ' + em + ' → entfernt', 'ok');
                } catch (e) {
                    const msg = String(e && e.message ? e.message : e);
                    if (msg.indexOf('404') !== -1 || msg.indexOf('Request_ResourceNotFound') !== -1) {
                        skip++;
                        log(label + ': ' + em + ' (war kein Mitglied)', 'warn');
                    } else {
                        fail++;
                        log(label + ': ' + em + ' — ' + msg, 'err');
                    }
                }
            } catch (e) {
                fail++;
                log(label + ': ' + em + ' — ' + (e.message || e), 'err');
            }
            if ((i + 1) % 5 === 0) await sleep(emails.length > 80 ? 280 : 160);
        }
        return { ok: ok, skip: skip, fail: fail };
    }

    window.ms365GraphUnifiedGroups = {
        GRAPH_SCOPES,
        getGraphTokenFor,
        PERSON_SELECT,
        USER_LICENSE_SELECT,
        getGraphToken,
        sleep,
        graphRequest,
        graphJson,
        odataEscape,
        sanitizeMailNickname,
        sanitizeUnifiedGroupMailNickname,
        isUnifiedGroup,
        groupHasTeam,
        groupArtLabel,
        inferGroupKind,
        fetchTeamWebUrl,
        teamDeepLink,
        searchUnifiedGroups,
        searchLinkableGroups,
        fetchGroup,
        createUnifiedGroup,
        createSecurityGroup,
        createMailEnabledSecurityGroup,
        createDistributionGroup,
        createGroupByKind,
        provisionTeamForGroup,
        graphAddMember,
        addGroupOwner,
        removeGroupOwner,
        removeGroupMember,
        addOwnerWithMemberFallback,
        deleteUnifiedGroup,
        fetchGroupOwners,
        fetchGroupMembers,
        fetchGroupMemberCount,
        searchUsers,
        personLabel,
        userRef,
        directoryObjectRef,
        isDuplicateMemberError,
        resolveUserByEmail,
        resolveUserByEmailForImport,
        resolveUsersByEmailsForImport,
        buildUserEmailLookup,
        indexUsersByEmail,
        resolveUsersByEmailsBulk,
        ensureOwners,
        syncEmailsToGroup,
        removeEmailsFromGroup,
        fetchAllPagesSimple,
        patchGroup,
        patchGroupDisplayName,
        renewGroup,
        GROUP_PHOTO_MAX_BYTES,
        groupPhotoInitials,
        userPhotoInitials,
        fetchGroupPhotoBlob,
        fetchUserPhotoBlob,
        setGroupPhoto,
        deleteGroupPhoto,
        setTeamPhoto,
        deleteTeamPhoto,
        syncTeamPhotoForGroup,
        teamPhotoSyncHint,
        fetchSubscribedSkus,
        skuLookupFromSubscribed,
        fetchUsersWithAssignedLicenses,
        fetchUsersByAssignedSkuIds
    };
})();

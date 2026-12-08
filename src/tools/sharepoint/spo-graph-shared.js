(function (global) {
    'use strict';

    /**
     * Graph-Transport: shared/graph-client.js (R22 / b11), wenn auf window.
     * Bleibt bewusst klassisches Script (viele HTML-Einbindungen ohne type=module).
     * Kein dynamisches Nachladen von ESM: Vite würde sonst ein import-Statement
     * voranstellen und die Datei als klassisches Script unausführbar machen → ms365SpoGraph fehlt.
     * Öffentliche Signaturen von ms365SpoGraph bleiben unverändert.
     */
    var freshTokenByKey = Object.create(null);

    async function getGraphToken(scopes) {
        var list = Array.isArray(scopes) ? scopes.filter(Boolean) : [];
        var key = list.join(' ');
        if (freshTokenByKey[key]) return freshTokenByKey[key];
        // Einmal pro Seitenaufruf still erneuern, damit eine neue Gruppenmitgliedschaft
        // ohne Abmelden in allen Schul-Tools gilt.
        if (typeof global.ms365AuthAcquireTokenFresh === 'function') {
            try {
                var fresh = await global.ms365AuthAcquireTokenFresh(list.length ? list : undefined);
                if (fresh) {
                    freshTokenByKey[key] = fresh;
                    return fresh;
                }
            } catch (e) {
                /* Cache oder Anmeldung – unten der bisherige Weg */
            }
        }
        // Popup zuerst: Formulare bleiben erhalten (kein Seiten-Redirect).
        if (typeof global.ms365AuthAcquireTokenPopup === 'function') {
            try {
                var popupTok = await global.ms365AuthAcquireTokenPopup(scopes);
                if (popupTok) freshTokenByKey[key] = popupTok;
                return popupTok;
            } catch (e) {
                const msg = String((e && e.message) || e || '');
                const code = String((e && (e.errorCode || e.code)) || '');
                // Nutzer hat Popup geschlossen → nicht still auf Redirect umschalten.
                if (
                    /abgebrochen|cancelled|canceled|user_cancelled/i.test(msg) ||
                    /user_cancelled/i.test(code)
                ) {
                    throw e;
                }
                // Popup blockiert o. Ä. → Redirect-Fallback (Formular wird von der Aufrufer-Seite gesichert).
            }
        }
        if (typeof global.ms365AuthAcquireToken === 'function') {
            var tok = await global.ms365AuthAcquireToken(scopes);
            if (tok) freshTokenByKey[key] = tok;
            return tok;
        }
        throw new Error('Bitte oben rechts anmelden (MSAL-Widget nicht verfügbar).');
    }

    function ensureSharedGraphClient() {
        if (global.ms365GraphClient) {
            return Promise.resolve(global.ms365GraphClient);
        }
        return Promise.resolve(null);
    }

    function localSleep(ms) {
        return new Promise(function (r) {
            setTimeout(r, ms);
        });
    }

    function sleep(ms) {
        var c = global.ms365GraphClient;
        if (c && typeof c.sleep === 'function') return c.sleep(ms);
        return localSleep(ms);
    }

    function graphBase(version) {
        const v = version === 'beta' ? 'beta' : 'v1.0';
        return 'https://graph.microsoft.com/' + v;
    }

    function shouldRetryLocal(status) {
        var n = Number(status) || 0;
        return n === 429 || (n >= 500 && n <= 599);
    }

    /** Fallback wenn shared/graph-client.js nicht geladen werden kann (Tests/vm). */
    async function localGraphRequest(method, pathOrUrl, token, body, version) {
        let url = pathOrUrl;
        if (url.indexOf('http') !== 0) {
            url = graphBase(version) + (pathOrUrl.indexOf('/') === 0 ? pathOrUrl : '/' + pathOrUrl);
        }
        let attempt = 0;
        while (true) {
            const headers = { Authorization: 'Bearer ' + token };
            if (body !== undefined) {
                headers['Content-Type'] = 'application/json';
            }
            const res = await fetch(url, {
                method: method,
                headers: headers,
                body: body !== undefined ? JSON.stringify(body) : undefined
            });
            if (shouldRetryLocal(res.status) && attempt < 8) {
                const ra = parseInt(res.headers.get('Retry-After') || '5', 10);
                await localSleep((isNaN(ra) ? 5 : ra) * 1000);
                attempt++;
                continue;
            }
            return res;
        }
    }

    function formatGraphErrorMessage(data, fallbackText, status) {
        if (data && typeof data === 'object' && data.error && typeof data.error === 'object') {
            const e = data.error;
            const parts = [];
            if (e.code) parts.push(String(e.code));
            if (e.message) parts.push(String(e.message));
            const inner = e.innerError;
            if (inner && typeof inner === 'object') {
                if (inner.message && String(inner.message) !== String(e.message || '')) {
                    parts.push(String(inner.message));
                }
                if (inner.code && String(inner.code) !== String(e.code || '')) {
                    parts.push('inner:' + String(inner.code));
                }
            }
            if (parts.length) return parts.join(' – ');
            try {
                return JSON.stringify(e);
            } catch {
                /* fall through */
            }
        }
        if (fallbackText) return String(fallbackText);
        return status != null ? 'HTTP ' + status : 'Unbekannter Graph-Fehler';
    }

    async function localGraphJson(method, pathOrUrl, token, body, version) {
        const res = await localGraphRequest(method, pathOrUrl, token, body, version);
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
            const msg = formatGraphErrorMessage(data, text, res.status);
            const err = new Error(method + ' ' + pathOrUrl + ': ' + msg);
            err.status = res.status;
            err.payload = data;
            throw err;
        }
        return data || {};
    }

    /**
     * @param {string} method
     * @param {string} pathOrUrl
     * @param {string} token
     * @param {unknown} [body]
     * @param {string} [version] 'v1.0' | 'beta' (bestehende spo-API)
     */
    async function graphRequest(method, pathOrUrl, token, body, version) {
        const client = await ensureSharedGraphClient();
        if (client && typeof client.graphRequest === 'function') {
            return client.graphRequest(method, pathOrUrl, token, body, undefined, {
                version: version === 'beta' ? 'beta' : 'v1.0'
            });
        }
        return localGraphRequest(method, pathOrUrl, token, body, version);
    }

    /**
     * @param {string} method
     * @param {string} pathOrUrl
     * @param {string} token
     * @param {unknown} [body]
     * @param {string} [version] 'v1.0' | 'beta' (bestehende spo-API)
     */
    async function graphJson(method, pathOrUrl, token, body, version) {
        const client = await ensureSharedGraphClient();
        if (client && typeof client.graphJson === 'function') {
            return client.graphJson(method, pathOrUrl, token, body, undefined, {
                version: version === 'beta' ? 'beta' : 'v1.0'
            });
        }
        return localGraphJson(method, pathOrUrl, token, body, version);
    }

    async function getSharePointHostname(token) {
        const sitesRead = [
            'https://graph.microsoft.com/User.Read',
            'https://graph.microsoft.com/Sites.Read.All'
        ];
        let t = token;
        if (!t) t = await getGraphToken(sitesRead);
        const root = await graphJson('GET', '/sites/root', t, undefined, 'v1.0');
        const w = root && root.webUrl ? String(root.webUrl) : '';
        if (!w) return '';
        try {
            return new URL(w).hostname;
        } catch {
            return '';
        }
    }

    /**
     * Location nach Site-Create zeigt manchmal auf *.sharepoint.com (_api/v2…),
     * nicht auf graph.microsoft.com → Graph-Token → invalidAudienceUri.
     * Operation-ID extrahieren und immer über Graph beta pollen.
     * @param {string} operationUrl
     * @returns {string}
     */
    function normalizeSiteOperationPollUrl(operationUrl) {
        const raw = String(operationUrl || '').trim();
        if (!raw) return '';

        let abs = raw;
        if (abs.indexOf('http') !== 0) {
            abs = 'https://graph.microsoft.com' + (abs.indexOf('/') === 0 ? '' : '/') + abs;
        }

        let opId = '';
        const mFn = abs.match(/getOperationStatus\s*\(\s*operationId\s*=\s*'([^']+)'\s*\)/i);
        if (mFn) opId = mFn[1];
        if (!opId) {
            const mFn2 = abs.match(/getOperationStatus\s*\(\s*operationId\s*=\s*"([^"]+)"\s*\)/i);
            if (mFn2) opId = mFn2[1];
        }
        if (!opId) {
            try {
                const u = new URL(abs);
                opId = u.searchParams.get('operationId') || u.searchParams.get('opId') || '';
            } catch {
                /* ignore */
            }
        }
        if (!opId) {
            const mPath = abs.match(/operations?\/([A-Za-z0-9_\-=+%]+)/i);
            if (mPath) opId = decodeURIComponent(mPath[1]);
        }

        if (opId) {
            return (
                'https://graph.microsoft.com/beta/sites/getOperationStatus(operationId=\'' +
                opId.replace(/'/g, '') +
                '\')'
            );
        }

        try {
            const u = new URL(abs);
            if (/\.sharepoint\.com$/i.test(u.hostname) || /sharepoint\.com$/i.test(u.hostname)) {
                /* Keine ID → Caller muss Fallback (Site-Existenz) nutzen */
                return '';
            }
        } catch {
            /* ignore */
        }
        return abs;
    }

    function isInvalidAudienceError(status, text) {
        if (status !== 401 && status !== 403) return false;
        return /invalidAudienceUri|Invalid audience|audience Uri/i.test(String(text || ''));
    }

    /**
     * Wartet, bis die Site per Graph erreichbar ist (Fallback wenn Op-URL SPO/Audience-Problem).
     * @param {string} siteWebUrl
     * @param {string} token
     */
    async function waitUntilSiteExists(siteWebUrl, token) {
        const max = 45;
        for (let i = 0; i < max; i++) {
            try {
                const site = await resolveSiteFromWebUrl(token, siteWebUrl);
                if (site && site.id) {
                    return {
                        status: 'succeeded',
                        resourceId: site.id,
                        resourceLocation: site.webUrl || siteWebUrl,
                        fallback: 'site-exists'
                    };
                }
            } catch (e) {
                const st = e && e.status;
                if (st && st !== 404 && !/itemNotFound|not found/i.test(String(e && e.message ? e.message : e))) {
                    /* andere Fehler kurz tolerieren, Site kann noch provisionieren */
                }
            }
            await sleep(2000);
        }
        throw new Error(
            'Timeout: Site noch nicht sichtbar unter ' +
                siteWebUrl +
                '. Bitte im SharePoint Admin Center prüfen – die Erstellung kann trotzdem laufen.'
        );
    }

    /**
     * @param {string} operationUrl Vollständige URL aus dem Location-Header (202)
     * @param {string} token Graph-Zugriffstoken
     * @param {{ siteWebUrl?: string }} [opts] Fallback: auf Site-Existenz pollen
     */
    async function pollRichLongRunningOperation(operationUrl, token, opts) {
        const siteWebUrl = opts && opts.siteWebUrl ? String(opts.siteWebUrl).trim() : '';
        let pollUrl = normalizeSiteOperationPollUrl(operationUrl);

        if (!pollUrl) {
            if (siteWebUrl) return await waitUntilSiteExists(siteWebUrl, token);
            throw new Error(
                'Vorgangs-URL zeigt auf SharePoint (nicht Graph) und enthält keine operationId. ' +
                    'Site ggf. im Admin Center prüfen.'
            );
        }

        const max = 45;
        for (let i = 0; i < max; i++) {
            let res;
            try {
                res = await fetch(pollUrl, {
                    method: 'GET',
                    headers: { Authorization: 'Bearer ' + token },
                    redirect: 'manual'
                });
            } catch (e) {
                if (siteWebUrl && i > 2) return await waitUntilSiteExists(siteWebUrl, token);
                throw e;
            }

            /* Cross-Host-Redirect auf SPO / opaque → Graph-Token ungültig */
            if (res.type === 'opaqueredirect' || (res.status >= 300 && res.status < 400)) {
                const loc = res.headers.get('Location') || res.headers.get('location') || '';
                const rewritten = loc ? normalizeSiteOperationPollUrl(loc) : '';
                if (rewritten && rewritten !== pollUrl) {
                    pollUrl = rewritten;
                    continue;
                }
                if (siteWebUrl) return await waitUntilSiteExists(siteWebUrl, token);
                throw new Error('Vorgang: Redirect auf nicht-Graph-URL – ' + (loc || res.status));
            }

            const text = await res.text();
            let data = null;
            if (text) {
                try {
                    data = JSON.parse(text);
                } catch {
                    data = { raw: text };
                }
            }
            if (!res.ok) {
                if (isInvalidAudienceError(res.status, text)) {
                    const again = normalizeSiteOperationPollUrl(pollUrl);
                    if (again && again !== pollUrl) {
                        pollUrl = again;
                        continue;
                    }
                    if (siteWebUrl) return await waitUntilSiteExists(siteWebUrl, token);
                }
                throw new Error('Vorgang: HTTP ' + res.status + ' – ' + (text || ''));
            }
            const status = data && (data.status || data.Status);
            const s = String(status || '').toLowerCase();
            if (s === 'succeeded' || s === 'completed' || s === 'complete') {
                return data;
            }
            if (s === 'failed' || s === 'cancelled' || s === 'canceled') {
                throw new Error(
                    'Vorgang fehlgeschlagen: ' +
                        (data && (data.error || data.resourceId)
                            ? JSON.stringify(data.error || data)
                            : JSON.stringify(data))
                );
            }
            /* notStarted, running, waiting … → weiter pollen */
            await sleep(2000);
        }
        if (siteWebUrl) {
            try {
                return await waitUntilSiteExists(siteWebUrl, token);
            } catch {
                /* unten Timeout */
            }
        }
        throw new Error('Timeout: Die Site-Erstellung dauert ungewöhnlich lange. Bitte im SharePoint Admin Center prüfen.');
    }

    /**
     * SharePoint REST: RequestDigest, dann RegisterHubSite (kann im Browser an CORS scheitern).
     * @param {string} siteWebUrl z. B. https://tenant.sharepoint.com/sites/Intranet
     * @param {string} spoToken Zugriffstoken mit Audience https://tenant.sharepoint.com/
     */
    async function registerHubSiteViaSpoRest(siteWebUrl, spoToken) {
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        if (!origin || !spoToken) throw new Error('Site-URL oder SharePoint-Token fehlt.');
        const digest = await getSpoRequestDigest(origin, spoToken);
        const hubRes = await spoRestFetch(origin, spoToken, digest, 'POST', '/_api/site/RegisterHubSite', '');
        if (!hubRes.ok) {
            throw new Error('RegisterHubSite: ' + hubRes.status + ' ' + (hubRes.text || ''));
        }
        return hubRes.data;
    }

    /**
     * @param {string} siteWebUrl
     * @param {string} spoToken
     * @returns {Promise<string>} FormDigestValue
     */
    async function getSpoRequestDigest(siteWebUrl, spoToken) {
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        if (!origin || !spoToken) throw new Error('Site-URL oder SharePoint-Token fehlt.');
        const ctxRes = await fetch(origin + '/_api/contextinfo', {
            method: 'POST',
            headers: {
                Accept: 'application/json;odata=nometadata',
                'Content-Type': 'application/json;odata=nometadata;charset=utf-8',
                Authorization: 'Bearer ' + spoToken
            }
        });
        const ctxText = await ctxRes.text();
        if (!ctxRes.ok) {
            throw new Error('contextinfo: ' + ctxRes.status + ' ' + (ctxText || ''));
        }
        let ctxJson = null;
        try {
            ctxJson = JSON.parse(ctxText);
        } catch {
            throw new Error('contextinfo: keine JSON-Antwort');
        }
        const digest =
            (ctxJson && ctxJson.FormDigestValue) ||
            (ctxJson &&
                ctxJson.d &&
                ctxJson.d.GetContextWebInformation &&
                ctxJson.d.GetContextWebInformation.FormDigestValue) ||
            '';
        if (!digest) throw new Error('Kein FormDigestValue erhalten.');
        return digest;
    }

    /**
     * @returns {Promise<{ ok: boolean, status: number, text: string, data: any }>}
     */
    async function spoRestFetch(siteWebUrl, spoToken, digest, method, apiPath, body) {
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        const path = String(apiPath || '');
        const url = path.indexOf('http') === 0 ? path : origin + (path.indexOf('/') === 0 ? path : '/' + path);
        const headers = {
            Accept: 'application/json;odata=nometadata',
            Authorization: 'Bearer ' + spoToken
        };
        if (digest) headers['X-RequestDigest'] = digest;
        let payload = body;
        if (payload !== undefined && payload !== '' && typeof payload !== 'string') {
            headers['Content-Type'] = 'application/json;odata=nometadata;charset=utf-8';
            payload = JSON.stringify(payload);
        } else if (payload !== undefined && payload !== '') {
            headers['Content-Type'] = 'application/json;odata=nometadata;charset=utf-8';
        }
        const res = await fetch(url, {
            method: method || 'GET',
            headers: headers,
            body: payload === undefined || payload === '' ? undefined : payload
        });
        const text = await res.text();
        let data = null;
        if (text) {
            try {
                data = JSON.parse(text);
            } catch {
                data = { raw: text };
            }
        }
        return { ok: res.ok, status: res.status, text: text, data: data };
    }

    /**
     * Vererbung an einer Liste/Bibliothek brechen.
     * @param {boolean} [copyRoleAssignments=true]
     */
    /**
     * Elementberechtigungen der Liste (SharePoint „Erweiterte Einstellungen“).
     * ReadSecurity: 1 = alle Elemente, 2 = nur eigene.
     * WriteSecurity: 1 = alle, 2 = nur eigene erstellen/bearbeiten, 4 = keine.
     * @param {number} readSecurity
     * @param {number} writeSecurity
     */
    function spoListApiSegment(listTitle, listId) {
        const id = String(listId || '').trim();
        if (id) {
            return "/lists(guid'" + id.replace(/'/g, "''") + "')";
        }
        const title = String(listTitle || '').trim().replace(/'/g, "''");
        if (!title) throw new Error('Listen-Titel oder -ID fehlt.');
        return "/lists/getbytitle('" + title + "')";
    }

    /**
     * @returns {Promise<{ readSecurity: number, writeSecurity: number, title: string }>}
     */
    async function spoGetListItemLevelPermissions(siteWebUrl, spoToken, digest, listTitle, listId) {
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        const api =
            '/_api/web' +
            spoListApiSegment(listTitle, listId) +
            '?$select=Title,ReadSecurity,WriteSecurity';
        const res = await spoRestFetch(siteWebUrl, spoToken, digest, 'GET', api);
        if (!res.ok) {
            throw new Error('Elementberechtigungen lesen: ' + res.status + ' ' + (res.text || ''));
        }
        const d = res.data || {};
        return {
            title: String(d.Title || listTitle || ''),
            readSecurity: Number(d.ReadSecurity),
            writeSecurity: Number(d.WriteSecurity)
        };
    }

    async function spoSetListItemLevelPermissions(
        siteWebUrl,
        spoToken,
        digest,
        listTitle,
        readSecurity,
        writeSecurity,
        listId
    ) {
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        const api = '/_api/web' + spoListApiSegment(listTitle, listId);
        const url = origin + api;
        const rs = Number(readSecurity);
        const ws = Number(writeSecurity);
        const payloads = [
            {
                headers: {
                    Accept: 'application/json;odata=verbose',
                    'Content-Type': 'application/json;odata=verbose'
                },
                body: {
                    __metadata: { type: 'SP.List' },
                    ReadSecurity: rs,
                    WriteSecurity: ws
                }
            },
            {
                headers: {
                    Accept: 'application/json;odata=nometadata',
                    'Content-Type': 'application/json;odata=nometadata'
                },
                body: { ReadSecurity: rs, WriteSecurity: ws }
            }
        ];
        let lastErr = '';
        for (let i = 0; i < payloads.length; i++) {
            const p = payloads[i];
            const headers = Object.assign(
                {
                    Authorization: 'Bearer ' + spoToken,
                    'X-HTTP-Method': 'MERGE',
                    'IF-MATCH': '*'
                },
                p.headers
            );
            if (digest) headers['X-RequestDigest'] = digest;
            const res = await fetch(url, {
                method: 'POST',
                headers,
                body: JSON.stringify(p.body)
            });
            const text = await res.text();
            if (res.ok || res.status === 204) {
                return { ok: true };
            }
            lastErr = res.status + ' ' + (text || '');
        }
        throw new Error('Listen-Elementberechtigungen: ' + lastErr);
    }

    async function spoBreakListInheritance(siteWebUrl, spoToken, digest, listTitle, copyRoleAssignments) {
        const title = String(listTitle || '').trim();
        if (!title) throw new Error('Listen-Titel fehlt.');
        const copy = copyRoleAssignments !== false;
        const api =
            "/_api/web/lists/getbytitle('" +
            title.replace(/'/g, "''") +
            "')/breakroleinheritance(copyRoleAssignments=" +
            (copy ? 'true' : 'false') +
            ',clearSubscopes=true)';
        const res = await spoRestFetch(siteWebUrl, spoToken, digest, 'POST', api, '');
        if (!res.ok && res.status !== 204) {
            throw new Error('breakroleinheritance: ' + res.status + ' ' + (res.text || ''));
        }
        return res.data;
    }

    async function spoListRoleAssignments(siteWebUrl, spoToken, digest, listTitle) {
        const title = String(listTitle || '').trim();
        const api =
            "/_api/web/lists/getbytitle('" +
            title.replace(/'/g, "''") +
            "')/roleassignments?$expand=Member,RoleDefinitionBindings";
        const res = await spoRestFetch(siteWebUrl, spoToken, digest, 'GET', api);
        if (!res.ok) throw new Error('roleassignments: ' + res.status + ' ' + (res.text || ''));
        const value = (res.data && (res.data.value || (res.data.d && res.data.d.results))) || [];
        return Array.isArray(value) ? value : [];
    }

    async function spoRemoveRoleAssignment(siteWebUrl, spoToken, digest, listTitle, principalId) {
        const title = String(listTitle || '').trim();
        const pid = Number(principalId);
        if (!pid) throw new Error('principalId fehlt.');
        const api =
            "/_api/web/lists/getbytitle('" +
            title.replace(/'/g, "''") +
            "')/roleassignments/getbyprincipalid(" +
            pid +
            ')';
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        const del = await fetch(origin + api, {
            method: 'POST',
            headers: {
                Accept: 'application/json;odata=nometadata',
                Authorization: 'Bearer ' + spoToken,
                'X-RequestDigest': digest,
                'X-HTTP-Method': 'DELETE',
                'IF-MATCH': '*'
            }
        });
        const text = await del.text();
        if (!del.ok && del.status !== 204) {
            throw new Error('remove roleassignment: ' + del.status + ' ' + text);
        }
        return true;
    }

    /**
     * EnsureUser: Entra-Gruppe oder User → PrincipalId.
     * @param {string} logonName z. B. c:0o.c|federateddirectoryclaimprovider|{guid}
     */
    async function spoEnsureUser(siteWebUrl, spoToken, digest, logonName) {
        const login = String(logonName || '').trim();
        if (!login) throw new Error('logonName fehlt.');
        const res = await spoRestFetch(siteWebUrl, spoToken, digest, 'POST', '/_api/web/ensureuser', {
            logonName: login
        });
        if (!res.ok) throw new Error('ensureuser: ' + res.status + ' ' + (res.text || ''));
        const d = res.data || {};
        const id = d.Id != null ? d.Id : d.d && d.d.Id;
        if (!id) throw new Error('ensureuser: keine Id in der Antwort.');
        return { id: Number(id), title: d.Title || (d.d && d.d.Title) || '', loginName: d.LoginName || login };
    }

    async function spoAddRoleAssignment(siteWebUrl, spoToken, digest, listTitle, principalId, roleDefId) {
        const title = String(listTitle || '').trim();
        const pid = Number(principalId);
        const rid = Number(roleDefId);
        if (!pid || !rid) throw new Error('principalId/roleDefId fehlen.');
        const api =
            "/_api/web/lists/getbytitle('" +
            title.replace(/'/g, "''") +
            "')/roleassignments/addroleassignment(principalid=" +
            pid +
            ',roledefid=' +
            rid +
            ')';
        const res = await spoRestFetch(siteWebUrl, spoToken, digest, 'POST', api, '');
        if (!res.ok && res.status !== 204) {
            throw new Error('addroleassignment: ' + res.status + ' ' + (res.text || ''));
        }
        return true;
    }

    /**
     * @param {string} siteWebUrl
     * @param {string} spoToken
     * @param {string} digest
     * @param {string} title
     * @param {string} [description]
     * @param {number} baseTemplate 100 = Liste, 101 = Dokumentbibliothek
     * @returns {Promise<{ Id?: string, Title?: string, id?: string }>}
     */
    async function spoCreateListByTemplate(siteWebUrl, spoToken, digest, title, description, baseTemplate) {
        const name = String(title || '').trim();
        if (!name) throw new Error('Listenname fehlt.');
        const template = Number(baseTemplate) === 101 ? 101 : 100;
        const res = await spoRestFetch(siteWebUrl, spoToken, digest, 'POST', '/_api/web/lists', {
            Title: name,
            Description: String(description || ''),
            BaseTemplate: template,
            AllowContentTypes: true,
            ContentTypesEnabled: false
        });
        if (!res.ok) {
            const msg =
                (res.data && (res.data.error_description || res.data['odata.error'] || res.data.error)) ||
                res.text ||
                String(res.status);
            const kind = template === 101 ? 'Bibliothek' : 'Liste';
            throw new Error(kind + ' anlegen (SPO REST): ' + (typeof msg === 'string' ? msg : JSON.stringify(msg)));
        }
        const d = res.data || {};
        return {
            Id: d.Id || (d.d && d.d.Id) || '',
            Title: d.Title || (d.d && d.d.Title) || name,
            id: d.Id || (d.d && d.d.Id) || ''
        };
    }

    /**
     * Dokumentbibliothek anlegen (BaseTemplate 101) – oft zuverlässiger als Graph POST /lists.
     * @returns {Promise<{ Id?: string, Title?: string, id?: string }>}
     */
    async function spoCreateDocumentLibrary(siteWebUrl, spoToken, digest, title, description) {
        return spoCreateListByTemplate(siteWebUrl, spoToken, digest, title, description, 101);
    }

    /**
     * Benutzerdefinierte Liste anlegen (BaseTemplate 100) – Fallback wenn Graph accessDenied liefert.
     * @returns {Promise<{ Id?: string, Title?: string, id?: string }>}
     */
    async function spoCreateGenericList(siteWebUrl, spoToken, digest, title, description) {
        return spoCreateListByTemplate(siteWebUrl, spoToken, digest, title, description, 100);
    }

    /**
     * Site-Web-URL auflösen (Aufrufer oder Graph).
     * @param {string} siteId
     * @param {string} siteWebUrl
     * @param {string} graphToken
     */
    async function resolveSiteWebUrlForListCreate(siteId, siteWebUrl, graphToken) {
        let url = String(siteWebUrl || '').trim();
        if (url) return url;
        if (!siteId || !graphToken) return '';
        try {
            const siteInfo = await graphJson(
                'GET',
                graphPathSite(siteId) + '?$select=webUrl,displayName',
                graphToken,
                undefined,
                'v1.0'
            );
            return siteInfo && siteInfo.webUrl ? String(siteInfo.webUrl).trim() : '';
        } catch {
            return '';
        }
    }

    /**
     * Liste anlegen: bevorzugt SharePoint REST (AllSites.FullControl), sonst Graph.
     * Graph POST /lists liefert in manchen Schul-Tenants accessDenied trotz Site-Besitzer.
     * @returns {Promise<{ id: string, displayName: string, webUrl: string, via: 'graph'|'spo' }>}
     */
    async function createGenericListPreferGraph(siteId, siteWebUrl, graphToken, title, description, write) {
        const name = String(title || '').trim();
        if (!name) throw new Error('Listenname fehlt.');
        const log = typeof write === 'function' ? write : function () {};
        const url = await resolveSiteWebUrlForListCreate(siteId, siteWebUrl, graphToken);
        let spoErr = '';

        if (url) {
            try {
                let host = '';
                try {
                    host = new URL(url).hostname;
                } catch {
                    host = '';
                }
                if (host) {
                    log('Lege Liste per SharePoint REST an …');
                    const spoToken = await getGraphToken(['https://' + host + '/AllSites.FullControl']);
                    const digest = await getSpoRequestDigest(url, spoToken);
                    const existing = await spoGetListByTitle(url, spoToken, digest, name);
                    if (existing && (existing.Id || existing.id)) {
                        return {
                            id: String(existing.Id || existing.id),
                            displayName: String(existing.Title || name).trim(),
                            webUrl: '',
                            via: 'spo'
                        };
                    }
                    const spoList = await spoCreateGenericList(url, spoToken, digest, name, description);
                    const id = String((spoList && (spoList.Id || spoList.id)) || '').trim();
                    if (!id) throw new Error('Listen-ID fehlt in der SPO-Antwort.');
                    return {
                        id: id,
                        displayName: String((spoList && spoList.Title) || name).trim(),
                        webUrl: '',
                        via: 'spo'
                    };
                }
            } catch (e) {
                spoErr = String((e && e.message) || e || '');
                log('SharePoint-REST-Anlage: ' + spoErr + ' – versuche Graph …');
            }
        }

        try {
            const created = await graphJson(
                'POST',
                graphPathSite(siteId) + '/lists',
                graphToken,
                {
                    displayName: name,
                    description: String(description || ''),
                    list: { template: 'genericList' }
                },
                'v1.0'
            );
            const id = created && created.id ? String(created.id) : '';
            if (!id) throw new Error('Listen-ID fehlt in der Graph-Antwort.');
            return {
                id: id,
                displayName: String((created && created.displayName) || name).trim(),
                webUrl: created && created.webUrl ? String(created.webUrl) : '',
                via: 'graph'
            };
        } catch (e) {
            const graphMsg = String((e && e.message) || e || '');
            throw new Error(
                graphMsg +
                    (spoErr
                        ? '\n\nZusätzlich SharePoint-REST: ' + spoErr
                        : url
                          ? ''
                          : '\n\nKeine Site-URL für SharePoint-REST-Fallback.')
            );
        }
    }

    /**
     * Spalten ergänzen: Graph POST zuerst, bei accessDenied SharePoint REST.
     * Optional Choice-Werte per Graph PATCH nachziehen (Fehler werden geloggt, nicht geworfen).
     *
     * @param {{
     *   siteId: string,
     *   listId: string,
     *   graphToken: string,
     *   defs: object[],
     *   siteWebUrl?: string,
     *   listTitle?: string,
     *   write?: (msg: string) => void,
     *   toBody?: (def: object) => object,
     *   updateChoices?: boolean,
     *   skipTitleIfExists?: boolean
     * }} opts
     * @returns {Promise<{ added: number, updated: number }>}
     */
    async function addMissingColumnsPreferSpo(opts) {
        const o = opts && typeof opts === 'object' ? opts : {};
        const siteId = String(o.siteId || '').trim();
        const listId = String(o.listId || '').trim();
        const graphToken = o.graphToken;
        const defs = Array.isArray(o.defs) ? o.defs : [];
        const write = typeof o.write === 'function' ? o.write : function () {};
        const toBody = typeof o.toBody === 'function' ? o.toBody : function (d) {
            return d;
        };
        const updateChoices = o.updateChoices !== false;
        const skipTitleIfExists = o.skipTitleIfExists !== false;
        if (!siteId || !listId || !graphToken) {
            throw new Error('addMissingColumnsPreferSpo: siteId/listId/graphToken fehlen.');
        }

        const colsPath = graphPathSite(siteId) + '/lists/' + encodeURIComponent(listId) + '/columns?$top=200';
        const colsData = await graphJson('GET', colsPath, graphToken, undefined, 'v1.0');
        const existingCols = (colsData && colsData.value) || [];
        const byName = new Map(
            existingCols
                .map(function (c) {
                    return [String((c && c.name) || '').trim(), c];
                })
                .filter(function (pair) {
                    return pair[0];
                })
        );
        const base = graphPathSite(siteId) + '/lists/' + encodeURIComponent(listId) + '/columns';
        const titleForSpo = String(o.listTitle || '').trim();
        let graphColumnsOk = true;
        let spoCtx = null;

        async function ensureSpoCtx() {
            if (spoCtx) return spoCtx;
            const url = String(o.siteWebUrl || '').trim();
            if (!url) throw new Error('Keine Site-URL für SharePoint-REST-Spalten.');
            let host = '';
            try {
                host = new URL(url).hostname;
            } catch {
                host = '';
            }
            if (!host) throw new Error('Site-URL ungültig für SharePoint-REST.');
            const spoToken = await getGraphToken(['https://' + host + '/AllSites.FullControl']);
            const digest = await getSpoRequestDigest(url, spoToken);
            spoCtx = { url: url, spoToken: spoToken, digest: digest };
            return spoCtx;
        }

        function sameChoiceSet(a, b) {
            const left = (Array.isArray(a) ? a : []).map(function (x) {
                return String(x);
            }).sort();
            const right = (Array.isArray(b) ? b : []).map(function (x) {
                return String(x);
            }).sort();
            if (left.length !== right.length) return false;
            return left.every(function (v, i) {
                return v === right[i];
            });
        }

        let added = 0;
        let updated = 0;
        for (let i = 0; i < defs.length; i++) {
            const def = defs[i];
            if (!def || !def.name) continue;
            if (skipTitleIfExists && String(def.name) === 'Title' && byName.has('Title')) continue;
            const existing = byName.get(def.name);
            if (!existing) {
                const body = toBody(def);
                let created = false;
                if (graphColumnsOk) {
                    try {
                        await graphJson('POST', base, graphToken, body, 'v1.0');
                        created = true;
                    } catch (e) {
                        const msg = String((e && e.message) || e || '');
                        if (!/access denied|accessdenied|403|forbidden/i.test(msg)) throw e;
                        write('  Graph accessDenied für Spalte „' + def.name + '“ – SharePoint REST …');
                        graphColumnsOk = false;
                    }
                }
                if (!created) {
                    const ctx = await ensureSpoCtx();
                    const spoRes = await spoCreateListFieldFromGraphDef(
                        ctx.url,
                        ctx.spoToken,
                        ctx.digest,
                        titleForSpo,
                        body,
                        listId
                    );
                    write(
                        '  + Spalte ' +
                            def.name +
                            ' per SharePoint REST' +
                            (spoRes && spoRes.existed ? ' (war schon da)' : '')
                    );
                } else {
                    write('  + Spalte ' + def.name);
                }
                byName.set(def.name, { name: def.name });
                added++;
                await sleep(120);
                continue;
            }
            if (
                updateChoices &&
                def.choice &&
                existing.id &&
                Array.isArray(def.choice.choices)
            ) {
                const current = (existing.choice && existing.choice.choices) || [];
                const wanted = def.choice.choices || [];
                if (!sameChoiceSet(current, wanted)) {
                    try {
                        await graphJson(
                            'PATCH',
                            base + '/' + encodeURIComponent(existing.id),
                            graphToken,
                            {
                                choice: {
                                    allowTextEntry: !!def.choice.allowTextEntry,
                                    choices: wanted.slice()
                                }
                            },
                            'v1.0'
                        );
                        updated++;
                        write('  ~ Choice-Spalte ' + def.name + ' aktualisiert');
                        await sleep(120);
                    } catch (e) {
                        write(
                            '  ! Choice-Spalte ' +
                                def.name +
                                ': ' +
                                (e && e.message ? e.message : e)
                        );
                    }
                }
            }
        }
        return { added: added, updated: updated };
    }

    /**
     * Graph-Spaltendefinition → SchemaXml für SPO createfieldasxml
     * (zuverlässiger als FieldTypeKind + DisplayFormat auf SP.Field).
     * @param {object} def
     * @returns {string}
     */
    function spoFieldSchemaXmlFromGraphColumnDef(def) {
        const d = def && typeof def === 'object' ? def : {};
        const name = String(d.name || '').trim();
        const title = String(d.displayName || name).trim();
        if (!name) return '';
        const esc = function (s) {
            return String(s || '')
                .replace(/&/g, '&amp;')
                .replace(/"/g, '&quot;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;');
        };
        const req = d.required ? 'TRUE' : 'FALSE';
        if (d.dateTime) {
            const fmt = d.dateTime.format === 'dateOnly' ? 'DateOnly' : 'DateTime';
            return (
                '<Field Type="DateTime" Name="' +
                esc(name) +
                '" StaticName="' +
                esc(name) +
                '" DisplayName="' +
                esc(title) +
                '" Format="' +
                fmt +
                '" Required="' +
                req +
                '" />'
            );
        }
        if (d.choice && Array.isArray(d.choice.choices)) {
            const fill = d.choice.allowTextEntry ? 'TRUE' : 'FALSE';
            const choices = d.choice.choices
                .map(function (c) {
                    return '<CHOICE>' + esc(c) + '</CHOICE>';
                })
                .join('');
            return (
                '<Field Type="Choice" Name="' +
                esc(name) +
                '" StaticName="' +
                esc(name) +
                '" DisplayName="' +
                esc(title) +
                '" Required="' +
                req +
                '" FillInChoice="' +
                fill +
                '"><CHOICES>' +
                choices +
                '</CHOICES></Field>'
            );
        }
        if (d.personOrGroup) {
            const multi = d.personOrGroup.allowMultipleSelection ? 'TRUE' : 'FALSE';
            return (
                '<Field Type="User" Name="' +
                esc(name) +
                '" StaticName="' +
                esc(name) +
                '" DisplayName="' +
                esc(title) +
                '" Required="' +
                req +
                '" Mult="' +
                multi +
                '" UserSelectionMode="PeopleOnly" List="UserInfo" />'
            );
        }
        if (d.number) {
            return (
                '<Field Type="Number" Name="' +
                esc(name) +
                '" StaticName="' +
                esc(name) +
                '" DisplayName="' +
                esc(title) +
                '" Required="' +
                req +
                '" />'
            );
        }
        if (d.boolean || d.bool) {
            return (
                '<Field Type="Boolean" Name="' +
                esc(name) +
                '" StaticName="' +
                esc(name) +
                '" DisplayName="' +
                esc(title) +
                '" Required="' +
                req +
                '"><Default>0</Default></Field>'
            );
        }
        if (d.text && d.text.allowMultipleLines) {
            return (
                '<Field Type="Note" Name="' +
                esc(name) +
                '" StaticName="' +
                esc(name) +
                '" DisplayName="' +
                esc(title) +
                '" Required="' +
                req +
                '" NumLines="6" RichText="FALSE" />'
            );
        }
        const max = (d.text && d.text.maxLength) || 255;
        return (
            '<Field Type="Text" Name="' +
            esc(name) +
            '" StaticName="' +
            esc(name) +
            '" DisplayName="' +
            esc(title) +
            '" Required="' +
            req +
            '" MaxLength="' +
            max +
            '" />'
        );
    }

    /**
     * Spalte per SPO REST anlegen (Fallback wenn Graph columns accessDenied).
     * Options 25 = AddToDefaultContentType (1) + AddFieldInternalNameHint (8) + AddToDefaultView (16).
     * Ohne Hint 8 vergibt SharePoint oft einen anderen InternalName (z. B. DisplayName „E-Mail“ → E_x002d_Mail),
     * und Graph-Item-Writes scheitern mit „Field 'EMail' is not recognized“.
     * Verbose + __metadata: sonst ignorieren manche Tenants Options.
     * @param {string} [listId] bevorzugt GUID statt Titel
     */
    async function spoCreateListFieldFromGraphDef(siteWebUrl, spoToken, digest, listTitle, def, listId) {
        const schemaXml = spoFieldSchemaXmlFromGraphColumnDef(def);
        if (!schemaXml) throw new Error('Spalten-Definition ungültig.');
        const listName = String(listTitle || '').trim();
        const id = String(listId || '').trim();
        if (!listName && !id) throw new Error('Listenname oder Listen-ID fehlt.');
        const segment = spoListApiSegment(listName, id);
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        const url = origin + '/_api/web' + segment + '/fields/createfieldasxml';
        const res = await fetch(url, {
            method: 'POST',
            headers: {
                Accept: 'application/json;odata=verbose',
                Authorization: 'Bearer ' + spoToken,
                'X-RequestDigest': digest,
                'Content-Type': 'application/json;odata=verbose;charset=utf-8'
            },
            body: JSON.stringify({
                parameters: {
                    __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
                    SchemaXml: schemaXml,
                    // 1+8+16: ContentType + InternalNameHint + DefaultView
                    Options: 25
                }
            })
        });
        const text = await res.text();
        let data = null;
        if (text) {
            try {
                data = JSON.parse(text);
            } catch {
                data = { raw: text };
            }
        }
        if (!res.ok) {
            if (/already exists|bereits vorhanden|duplicate/i.test(text)) {
                return { ok: true, existed: true };
            }
            throw new Error(
                'Spalte „' +
                    (def && def.name ? def.name : '') +
                    '“ (SPO): ' +
                    (res.status + ' ' + text).slice(0, 500)
            );
        }
        const d = (data && data.d) || data || {};
        const internal =
            String(d.InternalName || d.EntityPropertyName || d.StaticName || (def && def.name) || '').trim();
        return { ok: true, existed: false, internalName: internal };
    }

    async function spoGetListByTitle(siteWebUrl, spoToken, digest, title) {
        const name = String(title || '').trim();
        const api =
            "/_api/web/lists/getbytitle('" +
            name.replace(/'/g, "''") +
            "')?$select=Id,Title,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder";
        const res = await spoRestFetch(siteWebUrl, spoToken, digest, 'GET', api);
        if (!res.ok) {
            if (res.status === 404) return null;
            const text = String(res.text || '');
            if (/not exist|nicht vorhanden|ListDoesNotExist/i.test(text)) return null;
            throw new Error('getbytitle: ' + res.status + ' ' + text);
        }
        const d = res.data || {};
        return {
            Id: d.Id || (d.d && d.d.Id) || '',
            Title: d.Title || (d.d && d.d.Title) || name,
            id: d.Id || (d.d && d.d.Id) || ''
        };
    }

    /**
     * Listenansicht anlegen, falls Titel noch nicht existiert (Gruppierung + Sortierung).
     * @param {{ title: string, groupBy?: string, orderBy?: string, fields?: string[], rowLimit?: number }} def
     */
    async function spoEnsureListView(siteWebUrl, spoToken, digest, listTitle, def) {
        const listName = String(listTitle || '').trim();
        const viewTitle = String((def && def.title) || '').trim();
        if (!listName || !viewTitle) throw new Error('Listen- oder Ansichtstitel fehlt.');
        const esc = listName.replace(/'/g, "''");
        const existing = await spoRestFetch(
            siteWebUrl,
            spoToken,
            digest,
            'GET',
            "/_api/web/lists/getbytitle('" + esc + "')/views?$select=Title,Id"
        );
        if (!existing.ok) {
            throw new Error('views lesen: ' + existing.status + ' ' + (existing.text || ''));
        }
        const views =
            (existing.data && (existing.data.value || (existing.data.d && existing.data.d.results))) || [];
        const hit = (Array.isArray(views) ? views : []).find(function (v) {
            return String((v && v.Title) || '').toLowerCase() === viewTitle.toLowerCase();
        });
        if (hit) return { created: false, id: hit.Id || hit.id || '', title: viewTitle };

        const groupBy = String((def && def.groupBy) || '').trim();
        const orderBy = String((def && def.orderBy) || 'Nachname').trim();
        let viewQuery = '';
        if (groupBy) {
            viewQuery +=
                '<GroupBy Collapse="TRUE" GroupLimit="100"><FieldRef Name="' +
                groupBy +
                '" /></GroupBy>';
        }
        if (orderBy) {
            viewQuery +=
                '<OrderBy><FieldRef Name="' + orderBy + '" Ascending="TRUE" /></OrderBy>';
        }
        const body = {
            Title: viewTitle,
            PersonalView: false,
            ViewType: 'HTML',
            RowLimit: Number((def && def.rowLimit) || 100) || 100,
            ViewQuery: viewQuery
        };

        const res = await spoRestFetch(
            siteWebUrl,
            spoToken,
            digest,
            'POST',
            "/_api/web/lists/getbytitle('" + esc + "')/views",
            body
        );
        if (!res.ok) {
            throw new Error(
                'view anlegen „' + viewTitle + '": ' + res.status + ' ' + (res.text || '')
            );
        }
        const d = res.data || {};
        return {
            created: true,
            id: d.Id || (d.d && d.d.Id) || '',
            title: viewTitle
        };
    }

    function spoListFieldApiPath(listTitle, fieldInternalName, listId) {
        const field = String(fieldInternalName || '').trim();
        if (!field) throw new Error('Feldname fehlt.');
        const segment = spoListApiSegment(listTitle, listId);
        return (
            '/_api/web' +
            segment +
            "/fields/getbyinternalnameortitle('" +
            field.replace(/'/g, "''") +
            "')"
        );
    }

    /**
     * Listenfeld löschen (z. B. falsch vergebener InternalName ohne Options:8).
     */
    async function spoDeleteListField(siteWebUrl, spoToken, digest, listTitle, fieldInternalName, listId) {
        const field = String(fieldInternalName || '').trim();
        if (!field) throw new Error('Feldname fehlt.');
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        const api = spoListFieldApiPath(listTitle, field, listId);
        const res = await fetch(origin + api, {
            method: 'POST',
            headers: {
                Accept: 'application/json;odata=nometadata',
                Authorization: 'Bearer ' + spoToken,
                'X-RequestDigest': digest,
                'X-HTTP-Method': 'DELETE',
                'IF-MATCH': '*'
            }
        });
        if (!res.ok && res.status !== 204) {
            const text = await res.text();
            throw new Error('Feld „' + field + '“ löschen: ' + res.status + ' ' + text.slice(0, 400));
        }
        return true;
    }

    /**
     * Formeln wie „=false“, die das Feld dauerhaft im Formular ausblenden.
     * Spiegel von src/shared/spo-field-visibility.js (IIFE ohne ESM-Import).
     */
    function isAlwaysHideShowFormula(formula) {
        const s = String(formula || '')
            .trim()
            .toLowerCase()
            .replace(/\s+/g, '');
        return s === '=false' || s === "='false'" || s === "=if(true,'false','true')";
    }

    /**
     * Beliebiges Listenfeld per MERGE patchen (CustomFormatter, Required, DefaultValue, …).
     * Hinweis: ConditionalShowFormula gehört nicht hierher – SPO typed Field-MERGE lehnt die
     * Eigenschaft ab; siehe spoSetFieldConditionalShowFormula / spoSetFieldShowInForms.
     * @param {Record<string, unknown>} body
     */
    async function spoPatchListField(siteWebUrl, spoToken, digest, listTitle, fieldInternalName, body) {
        const field = String(fieldInternalName || '').trim();
        const api = spoListFieldApiPath(listTitle, field);
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        const payload = body && typeof body === 'object' ? { ...body } : {};
        if ('ConditionalShowFormula' in payload) {
            delete payload.ConditionalShowFormula;
        }
        if (!Object.keys(payload).length) return true;
        const res = await fetch(origin + api, {
            method: 'POST',
            headers: {
                Accept: 'application/json;odata=nometadata',
                Authorization: 'Bearer ' + spoToken,
                'X-RequestDigest': digest,
                'Content-Type': 'application/json;odata=nometadata;charset=utf-8',
                'X-HTTP-Method': 'MERGE',
                'IF-MATCH': '*'
            },
            body: JSON.stringify(payload)
        });
        const text = await res.text();
        if (!res.ok && res.status !== 204) {
            throw new Error('Feld „' + field + '": ' + res.status + ' ' + text);
        }
        return true;
    }

    /**
     * Feld in New/Edit/Display-Formularen ein-/ausblenden (zuverlässige REST-Methoden).
     * @param {boolean} show
     */
    async function spoSetFieldShowInForms(
        siteWebUrl,
        spoToken,
        digest,
        listTitle,
        fieldInternalName,
        show
    ) {
        const field = String(fieldInternalName || '').trim();
        const api = spoListFieldApiPath(listTitle, field);
        const flag = show === true;
        const methods = ['setshowinnewform', 'setshowineditform', 'setshowindisplayform'];
        for (let i = 0; i < methods.length; i++) {
            const res = await spoRestFetch(
                siteWebUrl,
                spoToken,
                digest,
                'POST',
                api + '/' + methods[i] + '(' + flag + ')',
                ''
            );
            if (!res.ok && res.status !== 204) {
                throw new Error(
                    'Feld „' +
                        field +
                        '": ' +
                        methods[i] +
                        ' ' +
                        res.status +
                        ' ' +
                        (res.text || '')
                );
            }
        }
        return true;
    }

    /**
     * Bedingte Formular-Sichtbarkeit setzen.
     * SPO lehnt ConditionalShowFormula am typed Field-MERGE ab; daher:
     * 1) Verbose-MERGE als SP.Field (manche Tenants),
     * 2) bei immer-ausblenden: setshowin*form(false),
     * 3) sonst Best-Effort – Aufrufer kann soft warnen.
     * @returns {Promise<{ via: string }>}
     */
    async function spoSetFieldConditionalShowFormula(
        siteWebUrl,
        spoToken,
        digest,
        listTitle,
        fieldInternalName,
        formula
    ) {
        const field = String(fieldInternalName || '').trim();
        const formulaStr = String(formula || '').trim();
        if (!field || !formulaStr) throw new Error('Feld oder Formel fehlt.');
        const api = spoListFieldApiPath(listTitle, field);
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');

        const verboseRes = await fetch(origin + api, {
            method: 'POST',
            headers: {
                Accept: 'application/json;odata=verbose',
                Authorization: 'Bearer ' + spoToken,
                'X-RequestDigest': digest,
                'Content-Type': 'application/json;odata=verbose;charset=utf-8',
                'X-HTTP-Method': 'MERGE',
                'IF-MATCH': '*'
            },
            body: JSON.stringify({
                __metadata: { type: 'SP.Field' },
                ConditionalShowFormula: formulaStr
            })
        });
        if (verboseRes.ok || verboseRes.status === 204) {
            return { via: 'verbose-sp-field' };
        }
        const verboseText = await verboseRes.text();

        if (isAlwaysHideShowFormula(formulaStr)) {
            await spoSetFieldShowInForms(
                siteWebUrl,
                spoToken,
                digest,
                listTitle,
                field,
                false
            );
            return { via: 'show-in-forms' };
        }

        throw new Error(
            'Feld „' +
                field +
                '": ConditionalShowFormula nicht setzbar (' +
                verboseRes.status +
                ' ' +
                verboseText +
                ')'
        );
    }

    /**
     * ClientFormCustomFormatter am List-ContentType „Item“/„Element“.
     * @param {string} formatterJsonString
     */
    async function spoSetListClientFormCustomFormatter(
        siteWebUrl,
        spoToken,
        digest,
        listTitle,
        formatterJsonString
    ) {
        const listName = String(listTitle || '').trim();
        if (!listName) throw new Error('Listen-Titel fehlt.');
        const esc = listName.replace(/'/g, "''");
        const ctRes = await spoRestFetch(
            siteWebUrl,
            spoToken,
            digest,
            'GET',
            "/_api/web/lists/getbytitle('" + esc + "')/contenttypes?$select=StringId,Name"
        );
        if (!ctRes.ok) {
            throw new Error('contenttypes: ' + ctRes.status + ' ' + (ctRes.text || ''));
        }
        const cts =
            (ctRes.data && (ctRes.data.value || (ctRes.data.d && ctRes.data.d.results))) || [];
        const list = Array.isArray(cts) ? cts : [];
        let ct =
            list.find(function (c) {
                const n = String((c && c.Name) || '').toLowerCase();
                return n === 'item' || n === 'element';
            }) ||
            list.find(function (c) {
                const id = String((c && c.StringId) || '');
                return /^0x01/i.test(id) && !/^0x0120/i.test(id);
            });
        if (!ct || !ct.StringId) throw new Error('Content Type Item/Element nicht gefunden.');
        const origin = String(siteWebUrl || '').replace(/\/+$/, '');
        const api =
            "/_api/web/lists/getbytitle('" +
            esc +
            "')/contenttypes('" +
            String(ct.StringId).replace(/'/g, "''") +
            "')";
        const res = await fetch(origin + api, {
            method: 'POST',
            headers: {
                Accept: 'application/json;odata=verbose',
                Authorization: 'Bearer ' + spoToken,
                'X-RequestDigest': digest,
                'Content-Type': 'application/json;odata=verbose;charset=utf-8',
                'X-HTTP-Method': 'MERGE',
                'IF-MATCH': '*'
            },
            body: JSON.stringify({
                __metadata: { type: 'SP.ContentType' },
                ClientFormCustomFormatter: String(formatterJsonString || '')
            })
        });
        const text = await res.text();
        if (!res.ok && res.status !== 204) {
            throw new Error('ClientFormCustomFormatter: ' + res.status + ' ' + text);
        }
        return { stringId: ct.StringId, name: ct.Name || '' };
    }

    /**
     * Title-Feld: Anzeigename + optional nicht mehr pflichtig (Listenformular nutzt Nachname/Vorname).
     */
    async function spoPatchTitleField(siteWebUrl, spoToken, digest, listTitle, opts) {
        const o = opts || {};
        return spoPatchListField(siteWebUrl, spoToken, digest, listTitle, 'Title', {
            Title: String(o.displayName || 'Name (Nachname, Vorname)'),
            Description: String(
                o.description ||
                    'Anzeige aus Nachname und Vorname (Formular blendet dieses Feld aus).'
            ),
            Required: o.required === true
        });
    }

    /**
     * @returns {{ host: string, serverRelativeUrl: string } | null}
     */
    function parseSharePointWebUrl(input) {
        let raw = String(input || '').trim();
        if (!raw) return null;
        if (!/^https?:\/\//i.test(raw)) raw = 'https://' + raw;
        let u;
        try {
            u = new URL(raw);
        } catch {
            return null;
        }
        const host = String(u.hostname || '')
            .trim()
            .toLowerCase();
        if (!host) return null;
        let pathname = u.pathname || '';
        if (pathname.length > 1 && pathname.endsWith('/')) pathname = pathname.slice(0, -1);
        if (!pathname || pathname === '') pathname = '/';
        return { host: host, serverRelativeUrl: pathname };
    }

    /**
     * GET /sites/{hostname}:/{path} – liefert Site-Ressource inkl. id.
     */
    async function resolveSiteFromWebUrl(token, webUrlInput) {
        const parts = parseSharePointWebUrl(webUrlInput);
        if (!parts) throw new Error('Ungültige SharePoint-Website-URL.');
        const hostPath = parts.host + ':' + parts.serverRelativeUrl;
        const seg = encodeURIComponent(hostPath);
        return await graphJson('GET', '/sites/' + seg, token, undefined, 'v1.0');
    }

    function graphPathSite(siteId) {
        return '/sites/' + encodeURIComponent(siteId);
    }

    function normEmailKey(email) {
        return String(email || '').trim().toLowerCase();
    }

    function membershipLogonName(email) {
        const em = normEmailKey(email);
        if (!em || em.indexOf('@') === -1) return '';
        return 'i:0#.f|membership|' + em;
    }

    /**
     * Systemliste „User Information List“ (interner Listenname users, lokalisiertes displayName).
     * Graph liefert sie nur mit $select=…,system; Erkennung über name, nicht nur englisches displayName.
     * @returns {Promise<object|null>}
     */
    async function findSiteUserInformationList(token, siteId) {
        let path = graphPathSite(siteId) + '/lists?$select=id,displayName,name,system&$top=999';
        while (path) {
            const data = await graphJson('GET', path, token, undefined, 'v1.0');
            const lists = (data && data.value) || [];
            const userList =
                lists.find(function (l) {
                    return String(l.name || '').trim().toLowerCase() === 'users';
                }) ||
                lists.find(function (l) {
                    return String(l.displayName || '') === 'User Information List';
                }) ||
                lists.find(function (l) {
                    return /user information/i.test(String(l.displayName || ''));
                }) ||
                lists.find(function (l) {
                    return /benutzerinformationsliste/i.test(String(l.displayName || ''));
                }) ||
                null;
            if (userList && userList.id) return userList;
            path = data && data['@odata.nextLink'] ? data['@odata.nextLink'] : '';
        }
        return null;
    }

    /**
     * Lädt die User Information List und baut E-Mail → Listenelement-ID (LookupId).
     * @returns {Promise<Map<string, string>>}
     */
    async function loadSiteUserInfoEmailIndex(token, siteId) {
        const userList = await findSiteUserInformationList(token, siteId);
        if (!userList || !userList.id) {
            throw new Error('User Information List auf dieser Site nicht gefunden.');
        }
        const index = new Map();
        let path =
            graphPathSite(siteId) +
            '/lists/' +
            encodeURIComponent(userList.id) +
            '/items?$expand=fields&$top=200';
        while (path) {
            const data = await graphJson('GET', path, token, undefined, 'v1.0');
            const rows = (data && data.value) || [];
            for (let i = 0; i < rows.length; i++) {
                const row = rows[i];
                const f = (row && row.fields) || {};
                const id = row && row.id != null ? String(row.id) : '';
                if (!id) continue;
                const candidates = [f.EMail, f.Email, f.UserName, f.SipAddress, f.Name]
                    .map(function (x) {
                        return String(x || '').trim().toLowerCase();
                    })
                    .filter(Boolean);
                for (let c = 0; c < candidates.length; c++) {
                    const raw = candidates[c];
                    if (raw.indexOf('@') === -1) continue;
                    if (!index.has(raw)) index.set(raw, id);
                    const pipe = raw.indexOf('|');
                    if (pipe !== -1) {
                        const tail = raw.slice(pipe + 1);
                        if (tail.indexOf('@') !== -1 && !index.has(tail)) index.set(tail, id);
                    }
                }
            }
            path = data && data['@odata.nextLink'] ? data['@odata.nextLink'] : '';
        }
        return index;
    }

    /**
     * @param {object} fields
     * @param {string} columnName interner Spaltenname (ohne LookupId)
     * @param {number[]} lookupIds SharePoint User Information LookupIds
     */
    /**
     * Graph/SPO: große Mehrfach-Personenfelder scheitern oft mit „Invalid request“.
     * Hartes Limit beim Schreiben; Aufrufer soll vorher warnen.
     */
    const MULTI_PERSON_LOOKUP_SOFT_MAX = 40;

    function applyMultiPersonLookupFields(fields, columnName, lookupIds) {
        const name = String(columnName || '').trim();
        let nums = (Array.isArray(lookupIds) ? lookupIds : [])
            .map(function (x) {
                return Number(x);
            })
            .filter(function (n) {
                return n > 0;
            });
        if (!name || !nums.length) return fields;
        if (nums.length > MULTI_PERSON_LOOKUP_SOFT_MAX) {
            nums = nums.slice(0, MULTI_PERSON_LOOKUP_SOFT_MAX);
        }
        fields[name + 'LookupId@odata.type'] = 'Collection(Edm.Int32)';
        fields[name + 'LookupId'] = nums;
        return fields;
    }

    function applySinglePersonLookupField(fields, columnName, lookupId) {
        const name = String(columnName || '').trim();
        const id = Number(lookupId);
        if (!name || !id) return fields;
        fields[name + 'LookupId'] = id;
        return fields;
    }

    /**
     * Personen-LookupIds für eine Site (Index + optional ensureUser).
     * @param {string} siteWebUrl
     * @param {string} graphToken
     * @param {string} siteId
     * @param {{ ensureMissing?: boolean, write?: function }} [opts]
     */
    async function createSitePersonResolver(siteWebUrl, graphToken, siteId, opts) {
        const write = opts && typeof opts.write === 'function' ? opts.write : function () {};
        const ensureMissing = !(opts && opts.ensureMissing === false);
        const index = await loadSiteUserInfoEmailIndex(graphToken, siteId);
        let spoToken = '';
        let digest = '';
        if (ensureMissing) {
            let host = '';
            try {
                host = new URL(siteWebUrl).hostname;
            } catch {
                host = '';
            }
            if (host) {
                const spoScope = 'https://' + host + '/AllSites.Write';
                try {
                    spoToken = await getGraphToken([spoScope]);
                    digest = await getSpoRequestDigest(siteWebUrl, spoToken);
                } catch (e) {
                    write(
                        'Hinweis: ensureUser nicht verfügbar (' +
                            (e && e.message ? e.message : e) +
                            ') – nur bereits bekannte Site-Benutzer werden verknüpft.'
                    );
                    spoToken = '';
                }
            }
        }

        async function lookupIdForEmail(email) {
            const em = normEmailKey(email);
            if (!em) return 0;
            if (index.has(em)) return Number(index.get(em));
            if (!ensureMissing || !spoToken || !digest) return 0;
            const logon = membershipLogonName(em);
            if (!logon) return 0;
            try {
                const principal = await spoEnsureUser(siteWebUrl, spoToken, digest, logon);
                const id = principal && principal.id ? Number(principal.id) : 0;
                if (id) index.set(em, String(id));
                return id;
            } catch (e) {
                write('ensureUser fehlgeschlagen für ' + em + ': ' + (e && e.message ? e.message : e));
                return 0;
            }
        }

        return { lookupIdForEmail: lookupIdForEmail, index: index };
    }

    /**
     * Access-Token nur für die SharePoint-Ressource des Hosts.
     * Graph-Scopes (User.Read) gehören nicht dazu: AADSTS28000, ein Token = eine Ressource.
     * Zuerst still (Write, dann Read). Interaktiv erst, wenn beides fehlt.
     * Write zuerst: oft schon per Admin-Consent da; Read allein öffnet sonst den Zustimmungsdialog.
     * @param {string} host z. B. contoso.sharepoint.com
     * @returns {Promise<string>}
     */
    async function acquireSharePointToken(host) {
        const h = String(host || '')
            .trim()
            .replace(/^https?:\/\//i, '')
            .split('/')[0];
        if (!h || h.indexOf('.') < 0) throw new Error('SharePoint-Host fehlt.');
        const scopes = [
            ['https://' + h + '/AllSites.Write'],
            ['https://' + h + '/AllSites.Read']
        ];
        if (typeof global.ms365AuthAcquireTokenSilent === 'function') {
            for (let i = 0; i < scopes.length; i++) {
                try {
                    const silent = await global.ms365AuthAcquireTokenSilent(scopes[i]);
                    if (silent) return silent;
                } catch {
                    /* nächster Scope, danach interaktiv */
                }
            }
        }
        let lastErr = '';
        for (let i = 0; i < scopes.length; i++) {
            try {
                const tok = await getGraphToken(scopes[i]);
                if (tok) return tok;
            } catch (e) {
                lastErr = e && e.message ? String(e.message) : String(e);
                if (/abgebrochen|cancelled|canceled|user_cancelled/i.test(lastErr)) break;
            }
        }
        throw new Error('SharePoint-Token fehlt (' + (lastErr || 'AllSites.Read') + ')');
    }

    global.ms365SpoGraph = {
        getGraphToken: getGraphToken,
        acquireSharePointToken: acquireSharePointToken,
        sleep: sleep,
        graphRequest: graphRequest,
        graphJson: graphJson,
        getSharePointHostname: getSharePointHostname,
        pollRichLongRunningOperation: pollRichLongRunningOperation,
        registerHubSiteViaSpoRest: registerHubSiteViaSpoRest,
        getSpoRequestDigest: getSpoRequestDigest,
        spoRestFetch: spoRestFetch,
        spoBreakListInheritance: spoBreakListInheritance,
        spoSetListItemLevelPermissions: spoSetListItemLevelPermissions,
        spoGetListItemLevelPermissions: spoGetListItemLevelPermissions,
        spoListRoleAssignments: spoListRoleAssignments,
        spoRemoveRoleAssignment: spoRemoveRoleAssignment,
        spoEnsureUser: spoEnsureUser,
        spoAddRoleAssignment: spoAddRoleAssignment,
        spoCreateDocumentLibrary: spoCreateDocumentLibrary,
        spoCreateGenericList: spoCreateGenericList,
        createGenericListPreferGraph: createGenericListPreferGraph,
        addMissingColumnsPreferSpo: addMissingColumnsPreferSpo,
        spoCreateListFieldFromGraphDef: spoCreateListFieldFromGraphDef,
        spoDeleteListField: spoDeleteListField,
        spoGetListByTitle: spoGetListByTitle,
        spoEnsureListView: spoEnsureListView,
        spoPatchTitleField: spoPatchTitleField,
        spoPatchListField: spoPatchListField,
        spoSetFieldShowInForms: spoSetFieldShowInForms,
        spoSetFieldConditionalShowFormula: spoSetFieldConditionalShowFormula,
        isAlwaysHideShowFormula: isAlwaysHideShowFormula,
        spoSetListClientFormCustomFormatter: spoSetListClientFormCustomFormatter,
        graphBase: graphBase,
        parseSharePointWebUrl: parseSharePointWebUrl,
        resolveSiteFromWebUrl: resolveSiteFromWebUrl,
        graphPathSite: graphPathSite,
        membershipLogonName: membershipLogonName,
        findSiteUserInformationList: findSiteUserInformationList,
        loadSiteUserInfoEmailIndex: loadSiteUserInfoEmailIndex,
        applyMultiPersonLookupFields: applyMultiPersonLookupFields,
        applySinglePersonLookupField: applySinglePersonLookupField,
        MULTI_PERSON_LOOKUP_SOFT_MAX: MULTI_PERSON_LOOKUP_SOFT_MAX,
        createSitePersonResolver: createSitePersonResolver
    };
})(typeof window !== 'undefined' ? window : globalThis);

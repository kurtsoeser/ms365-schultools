/**
 * Client für BIP-Proxy bzw. Demo-Fixtures.
 */
import { loadBipDemoPayload } from './bip-demo-fixtures.js';
import { mapBipPayloadToImportBundle } from './bip-stammdaten-map.js';

const DEFAULT_PROXY_BASE = '';

function resolveProxyBase(explicit) {
    const fromArg = String(explicit || '').trim().replace(/\/$/, '');
    if (fromArg) return fromArg;
    try {
        const cfg = window.ms365BipProxyBase || (window.MS365_CONFIG && window.MS365_CONFIG.bipProxyBase);
        if (cfg) return String(cfg).trim().replace(/\/$/, '');
    } catch {
        /* ignore */
    }
    return DEFAULT_PROXY_BASE;
}

async function fetchJson(url, body) {
    const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(body || {})
    });
    const text = await res.text();
    let data = null;
    try {
        data = text ? JSON.parse(text) : null;
    } catch {
        data = { raw: text };
    }
    if (!res.ok) {
        const err = new Error((data && data.error) || 'BIP-Proxy Fehler ' + res.status);
        err.status = res.status;
        err.data = data;
        throw err;
    }
    return data;
}

/**
 * @param {{ orgId?: string, mode?: 'demo'|'proxy', proxyBase?: string, timechanged?: number }} opts
 */
export async function fetchBipStammdatenPayload(opts) {
    const o = opts || {};
    const mode = o.mode === 'proxy' ? 'proxy' : 'demo';
    const orgId = String(o.orgId || '900001').trim() || '900001';

    if (mode === 'demo') {
        return loadBipDemoPayload(orgId);
    }

    const base = resolveProxyBase(o.proxyBase);
    if (!base) {
        throw new Error('Kein BIP-Proxy konfiguriert (ms365BipProxyBase). Demo-Modus verwenden.');
    }
    const org = await fetchJson(base + '/api/bip/org', {
        orgids: orgId
    });
    const users = await fetchJson(base + '/api/bip/users', {
        orgids: orgId,
        usertypes: 'std,tch',
        timechanged: Number(o.timechanged) || 0
    });
    return { org: org, users: users, orgId: orgId, mock: false };
}

/**
 * @param {{ orgId?: string, mode?: 'demo'|'proxy', proxyBase?: string, timechanged?: number }} opts
 */
export async function fetchBipImportBundle(opts) {
    const payload = await fetchBipStammdatenPayload(opts);
    return mapBipPayloadToImportBundle(payload);
}

export async function probeBipConnection(opts) {
    const o = opts || {};
    const mode = o.mode === 'proxy' ? 'proxy' : 'demo';
    if (mode === 'demo') {
        return { ok: true, mode: 'demo', message: 'Demo-Modus bereit (Fixtures, kein Live-BIP).' };
    }
    const base = resolveProxyBase(o.proxyBase);
    if (!base) {
        return { ok: false, mode: 'proxy', message: 'Proxy-URL fehlt.' };
    }
    const res = await fetch(base + '/api/bip/health');
    if (!res.ok) {
        return { ok: false, mode: 'proxy', message: 'Proxy Health HTTP ' + res.status };
    }
    const data = await res.json().catch(function () {
        return {};
    });
    return {
        ok: !!data.ok,
        mode: 'proxy',
        message: data.ok ? 'Proxy erreichbar (Mock oder Live).' : 'Proxy meldet nicht ok.',
        data: data
    };
}

if (typeof window !== 'undefined') {
    window.ms365BipStammdatenClient = {
        fetchBipStammdatenPayload,
        fetchBipImportBundle,
        probeBipConnection
    };
}

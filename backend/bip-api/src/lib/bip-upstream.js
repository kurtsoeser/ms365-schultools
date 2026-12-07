'use strict';

/**
 * Live-Aufruf Bildungsportal (erst nach Q-Freigabe).
 * Auth laut OpenAPI: Basic Auth; Partner-Key/IP serverseitig.
 */

function bipMode() {
    return String(process.env.BIP_MODE || 'mock').toLowerCase() === 'live' ? 'live' : 'mock';
}

function basicAuthHeader() {
    const user = String(process.env.BIP_BASIC_USER || '').trim();
    const pass = String(process.env.BIP_BASIC_PASS || '').trim();
    if (!user) return '';
    const token = Buffer.from(user + ':' + pass, 'utf8').toString('base64');
    return 'Basic ' + token;
}

async function postBip(pathSuffix, body) {
    const base = String(process.env.BIP_BASE_URL || 'https://www.bildung.gv.at').replace(/\/$/, '');
    const url =
        base + '/local/eduportal/webservice/server.php/' + String(pathSuffix || '').replace(/^\//, '');
    const headers = {
        'Content-Type': 'application/json',
        Accept: 'application/json'
    };
    const auth = basicAuthHeader();
    if (auth) headers.Authorization = auth;

    const res = await fetch(url, {
        method: 'POST',
        headers,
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
        const err = new Error('BIP upstream HTTP ' + res.status);
        err.status = res.status;
        err.data = data;
        throw err;
    }
    return data;
}

async function readOrgLive(orgids) {
    return postBip('local_eduportal_iface_readorgdata', { orgids: String(orgids || '') });
}

async function readUsersLive(opts) {
    const o = opts || {};
    return postBip('local_eduportal_iface_readuserdata_v3', {
        orgids: String(o.orgids || ''),
        usertypes: String(o.usertypes || 'std,tch'),
        timechanged: Number(o.timechanged) || 0,
        limitnum: Number(o.limitnum) || 50000,
        cursor: String(o.cursor || '')
    });
}

module.exports = {
    bipMode,
    readOrgLive,
    readUsersLive
};

'use strict';

const { app } = require('@azure/functions');
const {
    jsonResponse,
    corsPreflightResponse,
    readJsonBody,
    adminKeyOk
} = require('../lib/http-utils');
const { filterOrg, filterUsers } = require('../lib/mock-fixtures');
const { bipMode, readOrgLive, readUsersLive } = require('../lib/bip-upstream');

function unauthorized(request) {
    return jsonResponse(request, 401, { error: 'Admin-Key fehlt oder ungültig.', code: 'unauthorized' });
}

app.http('bipHealth', {
    methods: ['GET', 'OPTIONS'],
    authLevel: 'anonymous',
    route: 'bip/health',
    handler: async (request) => {
        if (request.method === 'OPTIONS') return corsPreflightResponse(request);
        return jsonResponse(request, 200, {
            ok: true,
            service: 'bip-api',
            mode: bipMode()
        });
    }
});

app.http('bipOrg', {
    methods: ['POST', 'OPTIONS'],
    authLevel: 'anonymous',
    route: 'bip/org',
    handler: async (request) => {
        if (request.method === 'OPTIONS') return corsPreflightResponse(request);
        if (!adminKeyOk(request)) return unauthorized(request);
        const body = await readJsonBody(request);
        const orgids = String(body.orgids || body.orgId || '').trim();
        try {
            if (bipMode() === 'live') {
                const data = await readOrgLive(orgids);
                return jsonResponse(request, 200, data);
            }
            return jsonResponse(request, 200, filterOrg(orgids));
        } catch (e) {
            return jsonResponse(request, e.status || 502, {
                error: e.message || 'BIP org failed',
                data: e.data || null
            });
        }
    }
});

app.http('bipUsers', {
    methods: ['POST', 'OPTIONS'],
    authLevel: 'anonymous',
    route: 'bip/users',
    handler: async (request) => {
        if (request.method === 'OPTIONS') return corsPreflightResponse(request);
        if (!adminKeyOk(request)) return unauthorized(request);
        const body = await readJsonBody(request);
        const orgids = String(body.orgids || body.orgId || '').trim();
        const timechanged = Number(body.timechanged) || 0;
        const usertypes = String(body.usertypes || 'std,tch');
        try {
            if (bipMode() === 'live') {
                const data = await readUsersLive({
                    orgids,
                    usertypes,
                    timechanged,
                    limitnum: body.limitnum,
                    cursor: body.cursor
                });
                return jsonResponse(request, 200, data);
            }
            return jsonResponse(request, 200, filterUsers(orgids, timechanged));
        } catch (e) {
            return jsonResponse(request, e.status || 502, {
                error: e.message || 'BIP users failed',
                data: e.data || null
            });
        }
    }
});

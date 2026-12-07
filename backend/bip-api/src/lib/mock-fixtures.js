'use strict';

/** Spiegel der Frontend-/Test-Fixtures (readorgdata + readuserdata_v3). */

const ORG = {
    orgs: [
        {
            orgid: '900001',
            name: 'Demo-HTL Beispielstadt',
            officialname: 'Höhere technische Bundeslehranstalt Beispielstadt',
            shortname: 'HTL Beispielstadt',
            email: 'direktion@htl-beispielstadt.ac.at',
            genuine: true,
            operational: true,
            classcount: 3,
            timechanged: 1730000000,
            classes: [{ name: '1AK' }, { name: '2AK' }, { name: '3AK' }],
            departments: [
                { name: 'Informationstechnik', classes: [{ name: '1AK' }, { name: '2AK' }] }
            ]
        }
    ]
};

const USERS = {
    users: [
        {
            bpkbf: 'BF:DEMO-TCH-001',
            sokratesids: ['T10001'],
            firstname: 'Maria',
            lastname: 'Müller',
            emails: [{ address: 'mueller@htl-beispielstadt.ac.at', preferred: true }],
            deleted: false,
            suspended: false,
            timechanged: 1730000100,
            orgs: [{ orgid: '900001', roles: ['tch'], classes: [] }]
        },
        {
            bpkbf: 'BF:DEMO-TCH-002',
            sokratesids: ['T10002'],
            firstname: 'Thomas',
            lastname: 'Binder',
            emails: [{ address: 'binder@htl-beispielstadt.ac.at', preferred: true }],
            deleted: false,
            suspended: false,
            timechanged: 1730000200,
            orgs: [{ orgid: '900001', roles: ['tch', 'dir'], classes: [] }]
        },
        {
            bpkbf: 'BF:DEMO-STD-001',
            sokratesids: ['S20001'],
            firstname: 'Lena',
            lastname: 'Berger',
            emails: [{ address: 'lena.berger@htl-beispielstadt.ac.at', preferred: true }],
            deleted: false,
            suspended: false,
            timechanged: 1730000300,
            orgs: [{ orgid: '900001', roles: ['std'], classes: [{ name: '1AK' }] }]
        },
        {
            bpkbf: 'BF:DEMO-STD-002',
            sokratesids: ['S20002'],
            firstname: 'Jonas',
            lastname: 'Hofer',
            emails: [{ address: 'jonas.hofer@htl-beispielstadt.ac.at', preferred: true }],
            deleted: false,
            suspended: false,
            timechanged: 1730000400,
            orgs: [{ orgid: '900001', roles: ['std'], classes: [{ name: '2AK' }] }]
        },
        {
            bpkbf: 'BF:DEMO-STD-003',
            sokratesids: ['S20003'],
            firstname: 'Mia',
            lastname: 'Steiner',
            emails: [],
            deleted: true,
            suspended: false,
            timechanged: 1730000500,
            orgs: [{ orgid: '900001', roles: ['std'], classes: [{ name: '3AK' }] }]
        }
    ],
    meta: { has_more: false, next_cursor: '' }
};

function filterOrg(orgids) {
    const wanted = String(orgids || '')
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    if (!wanted.length) return ORG;
    return {
        orgs: ORG.orgs.filter((o) => wanted.includes(String(o.orgid)))
    };
}

function filterUsers(orgids, timechanged) {
    const wanted = String(orgids || '')
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    const since = Number(timechanged) || 0;
    const users = USERS.users.filter((u) => {
        if (since && Number(u.timechanged) <= since) return false;
        if (!wanted.length) return true;
        const orgs = Array.isArray(u.orgs) ? u.orgs : [];
        return orgs.some((o) => wanted.includes(String(o.orgid)));
    });
    return { users, meta: { has_more: false, next_cursor: '' } };
}

module.exports = {
    ORG,
    USERS,
    filterOrg,
    filterUsers
};

'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert/strict');
const { filterOrg, filterUsers } = require('../src/lib/mock-fixtures');

describe('bip-api mock fixtures', () => {
    it('filterOrg by orgid', () => {
        const r = filterOrg('900001');
        assert.equal(r.orgs.length, 1);
        assert.equal(r.orgs[0].classes.length, 3);
    });

    it('filterUsers respects timechanged', () => {
        const all = filterUsers('900001', 0);
        assert.ok(all.users.length >= 4);
        const delta = filterUsers('900001', 1730000400);
        assert.ok(delta.users.every((u) => Number(u.timechanged) > 1730000400));
    });
});

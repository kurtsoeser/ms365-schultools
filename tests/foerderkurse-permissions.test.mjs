import { describe, it, expect } from 'vitest';
import {
    normalizeFkPermissionsConfig,
    fkAudienceHasGrant,
    formatFkAudienceSummary
} from '../src/tools/foerderkurse-planer/foerderkurse-permissions-ui.js';
import { withKoordinatorAsAdmin } from '../src/tools/foerderkurse-planer/foerderkurse-list-permissions.js';

describe('foerderkurse permissions', () => {
    it('normalizes multi-group config and skip flag', () => {
        const c = normalizeFkPermissionsConfig({
            adminGroups: [
                {
                    groupId: '11111111-1111-1111-1111-111111111111',
                    groupLabel: 'Admin'
                }
            ],
            leserGroups: [
                {
                    groupId: '22222222-2222-2222-2222-222222222222',
                    groupLabel: 'Lehrer'
                }
            ],
            einreicherUsers: [{ mail: 's@schule.at', displayName: 'S' }],
            skipPerms: false
        });
        expect(c.adminGroups).toHaveLength(1);
        expect(c.groupAdminId).toBe('11111111-1111-1111-1111-111111111111');
        expect(fkAudienceHasGrant(c, 'admin')).toBe(true);
        expect(fkAudienceHasGrant(c, 'leser')).toBe(true);
        expect(fkAudienceHasGrant(c, 'einreicher')).toBe(true);
        expect(formatFkAudienceSummary({ groups: c.adminGroups })).toMatch(/Admin/);
    });

    it('adds koordinator as admin user once', () => {
        const once = withKoordinatorAsAdmin(
            { adminUsers: [] },
            'koordinator@schule.at'
        );
        expect(once.adminUsers).toHaveLength(1);
        const twice = withKoordinatorAsAdmin(once, 'koordinator@schule.at');
        expect(twice.adminUsers).toHaveLength(1);
    });
});

import { describe, expect, it, vi } from 'vitest';
import { createSchulstrukturProvisioners } from '../src/tools/schulstruktur-sync/schulstruktur-sync-provision.js';

function createDeps(overrides = {}) {
    const state = {
        rows: [{ id: 'row-1', typ: 'Klasse', bezeichnung: '1A' }],
        memberships: {
            'row-1': {
                owners: [{ id: 'owner-1' }],
                members: [{ id: 'member-1' }]
            }
        },
        settings: {}
    };
    const saveState = vi.fn();
    const calls = {
        owner: vi.fn(),
        member: vi.fn(),
        match: vi.fn(),
        team: vi.fn(),
        graphJson: vi.fn().mockResolvedValue({ id: 'user-1' })
    };
    const deps = {
        loadState: vi.fn(() => structuredClone(state)),
        saveState,
        computeTenantCreateSuggestionPure: vi.fn(() => ({
            displayName: 'Klasse 1A',
            mailNick: 'klasse-1a'
        })),
        resolveKursteamKlasseFachForRow: vi.fn(),
        defaultAnlegenSchemas: vi.fn(() => ({})),
        defaultTenantVisibilityForTypeStr: vi.fn(() => 'Private'),
        defaultTenantTargetForTypeStr: vi.fn(() => 'team'),
        createMailEnabledSecurityGroup: vi.fn(),
        createUnifiedGroup: vi.fn().mockResolvedValue({ id: 'group-1' }),
        createTeamForGroup: calls.team,
        addOwnerWithMemberFallback: calls.owner,
        addGroupMember: calls.member,
        isGraphDuplicateRefError: vi.fn(() => false),
        saveMatchLinkPublic: calls.match,
        normStr: (value) => String(value ?? '').trim(),
        mailNicknameFromUpn: (upn) => upn.split('@')[0],
        generateGraphTempPassword: vi.fn(() => 'Temp-123!'),
        dlgConfirm: vi.fn().mockResolvedValue(true),
        getGraphToken: vi.fn().mockResolvedValue('token'),
        graphJson: calls.graphJson,
        graphObjectCreateScopes: ['scope'],
        ...overrides
    };
    return { deps, state, saveState, calls };
}

describe('schulstruktur-sync provision', () => {
    it('provisioniert eine Gruppe samt Team, Mitgliedern und lokalen Updates', async () => {
        const { deps, state, calls, saveState } = createDeps();
        const provisioners = createSchulstrukturProvisioners(deps);

        await expect(
            provisioners.graphProvisionStructureGroupRow(state.rows[0])
        ).resolves.toEqual({ groupId: 'group-1' });

        expect(deps.createUnifiedGroup).toHaveBeenCalledWith(
            'Klasse 1A',
            '',
            'klasse-1a',
            'Private'
        );
        expect(calls.team).toHaveBeenCalledWith('group-1');
        expect(calls.owner).toHaveBeenCalledWith('group-1', 'owner-1');
        expect(calls.member).toHaveBeenCalledWith('group-1', 'member-1');
        expect(saveState).toHaveBeenCalledWith(
            expect.objectContaining({
                rows: [
                    expect.objectContaining({
                        tenantGroupId: 'group-1',
                        tenantMailNickname: 'klasse-1a',
                        tenantTarget: 'team',
                        syncStatus: 'Ok'
                    })
                ]
            })
        );
        expect(calls.match).toHaveBeenCalledWith('row-1', 'group-1', 'Schritt 5');
    });

    it('legt einen Benutzer an und normalisiert UPN und lokale Verknüpfung', async () => {
        const { deps, calls, saveState } = createDeps();
        deps.loadState.mockReturnValue({
            rows: [{ id: 'person-1', typ: 'Person' }],
            memberships: {},
            settings: {}
        });
        const provisioners = createSchulstrukturProvisioners(deps);

        await expect(
            provisioners.graphProvisionPersonRowPublic(
                {
                    id: 'person-1',
                    typ: 'Person',
                    personName: 'Anna Beispiel',
                    personEmail: ' ANNA@SCHULE.AT '
                },
                { skipConfirm: true }
            )
        ).resolves.toEqual({ userId: 'user-1', tempPassword: 'Temp-123!' });

        expect(deps.dlgConfirm).not.toHaveBeenCalled();
        expect(calls.graphJson).toHaveBeenCalledWith(
            'POST',
            '/users',
            'token',
            expect.objectContaining({
                displayName: 'Anna Beispiel',
                mailNickname: 'anna',
                userPrincipalName: 'anna@schule.at'
            }),
            undefined
        );
        expect(saveState).toHaveBeenCalledWith(
            expect.objectContaining({
                rows: [
                    expect.objectContaining({
                        tenantUserId: 'user-1',
                        personEmail: 'anna@schule.at',
                        syncStatus: 'Ok'
                    })
                ]
            })
        );
    });

    it('weist ungültige oder bereits verknüpfte Personen vor Graph-Aufrufen ab', async () => {
        const { deps, calls } = createDeps();
        const provisioners = createSchulstrukturProvisioners(deps);

        await expect(
            provisioners.graphProvisionPersonRowPublic({
                id: 'person-1',
                personName: 'Anna',
                personEmail: 'ungueltig'
            })
        ).rejects.toThrow('UPN/E-Mail fehlt.');
        await expect(
            provisioners.graphProvisionPersonRowPublic({
                id: 'person-2',
                personName: 'Bert',
                personEmail: 'bert@schule.at',
                tenantUserId: 'existing'
            })
        ).rejects.toThrow('Benutzer bereits verknüpft.');

        expect(calls.graphJson).not.toHaveBeenCalled();
        expect(deps.getGraphToken).not.toHaveBeenCalled();
    });
});

/**
 * Provisionierungs-Abläufe für Strukturzeilen.
 * Abhängigkeiten werden injiziert, damit das Modul ohne Rückimport aus bind.js testbar bleibt.
 */
export function createSchulstrukturProvisioners(deps) {
    const {
        loadState,
        saveState,
        computeTenantCreateSuggestionPure,
        resolveKursteamKlasseFachForRow,
        defaultAnlegenSchemas,
        defaultTenantVisibilityForTypeStr,
        defaultTenantTargetForTypeStr,
        createMailEnabledSecurityGroup,
        createUnifiedGroup,
        createTeamForGroup,
        addOwnerWithMemberFallback,
        addGroupMember,
        isGraphDuplicateRefError,
        saveMatchLinkPublic,
        normStr,
        mailNicknameFromUpn,
        generateGraphTempPassword,
        dlgConfirm,
        getGraphToken,
        graphJson,
        graphObjectCreateScopes
    } = deps;

    function computeTenantCreateSuggestionFromRow(row, schemaState) {
        const st = typeof loadState === 'function' ? loadState() : { rows: [] };
        const allRows = (st && st.rows) || [];
        return computeTenantCreateSuggestionPure(row, schemaState, (r) =>
            resolveKursteamKlasseFachForRow(r, allRows)
        );
    }

    function patchStructureRowById(rowId, patch) {
        const st = loadState();
        const idx = st.rows.findIndex((r) => String(r.id) === String(rowId));
        if (idx === -1) return false;
        const rows = st.rows.slice();
        rows[idx] = Object.assign({}, rows[idx], patch);
        saveState({ rows, memberships: st.memberships, settings: st.settings });
        try {
            window.dispatchEvent(new CustomEvent('ms365-structure-changed', { detail: {} }));
        } catch {
            // ignore
        }
        return true;
    }

    async function graphProvisionStructureGroupRow(row) {
        const st = loadState();
        const schemaState = Object.assign({}, defaultAnlegenSchemas(), st.settings || {});
        const sug = computeTenantCreateSuggestionFromRow(row, schemaState);
        if (!sug.displayName) throw new Error('Keine Bezeichnung.');
        if (!sug.mailNick) throw new Error('Mail‑Nickname leer (Schema prüfen).');
        const desc = normStr(row.beschreibung || '');
        const typ = String(row.typ || '');
        let created;
        if (typ === 'Jahrgang') {
            created = await createMailEnabledSecurityGroup(sug.displayName, desc, sug.mailNick);
        } else {
            const vis = defaultTenantVisibilityForTypeStr(row.typ);
            created = await createUnifiedGroup(sug.displayName, desc, sug.mailNick, vis);
        }
        const gid = String(created.id || '').trim();
        if (!gid) throw new Error('Keine Gruppen-ID von Graph.');
        const target = typ === 'Jahrgang' ? 'security' : defaultTenantTargetForTypeStr(row.typ);
        if (target === 'team') await createTeamForGroup(gid);
        const mem = st.memberships[String(row.id)] || { owners: [], members: [] };
        const ownerIds = (mem.owners || []).map((p) => String(p.id || '')).filter(Boolean);
        const memberIds = (mem.members || []).map((p) => String(p.id || '')).filter(Boolean);
        for (let i = 0; i < ownerIds.length; i++) {
            try {
                await addOwnerWithMemberFallback(gid, ownerIds[i]);
            } catch {
                /* optional */
            }
        }
        for (let j = 0; j < memberIds.length; j++) {
            try {
                await addGroupMember(gid, memberIds[j]);
            } catch (e) {
                if (!isGraphDuplicateRefError(e)) throw e;
            }
        }
        patchStructureRowById(row.id, {
            tenantGroupId: gid,
            tenantMailNickname: sug.mailNick,
            tenantTarget: target,
            tenantVisibility: typ === 'Jahrgang' ? '' : defaultTenantVisibilityForTypeStr(row.typ),
            syncStatus: 'Ok',
            letzteFehlermeldung: ''
        });
        saveMatchLinkPublic(String(row.id), gid, 'Schritt 5');
        return { groupId: gid };
    }

    async function graphProvisionPersonRowPublic(row, opts) {
        const o = opts && typeof opts === 'object' ? opts : {};
        const skipConfirm = !!o.skipConfirm;
        const displayName = normStr(row.personName) || normStr(row.bezeichnung);
        const upn = normStr(row.personEmail).toLowerCase();
        if (!displayName) throw new Error('Name fehlt (Person).');
        if (!upn || upn.indexOf('@') === -1) throw new Error('UPN/E-Mail fehlt.');
        if (normStr(row.tenantUserId)) throw new Error('Benutzer bereits verknüpft.');
        const mailNick = mailNicknameFromUpn(upn);
        const pwd = generateGraphTempPassword();
        if (!skipConfirm) {
            if (!(await dlgConfirm(
                'Benutzer in Entra anlegen?\n\n' + displayName + '\n' + upn,
                { title: 'Entra', okText: 'Anlegen' }
            ))) {
                throw new Error('Abgebrochen.');
            }
        }
        const token = await getGraphToken(graphObjectCreateScopes);
        const body = {
            accountEnabled: true,
            displayName,
            mailNickname: mailNick,
            userPrincipalName: upn,
            passwordProfile: {
                forceChangePasswordNextSignIn: true,
                password: pwd
            }
        };
        const created = await graphJson('POST', '/users', token, body, undefined);
        const uid = String(created.id || '').trim();
        if (!uid) throw new Error('Keine Benutzer-ID von Graph.');
        patchStructureRowById(row.id, {
            personName: displayName,
            personEmail: upn,
            tenantUserId: uid,
            syncStatus: 'Ok',
            letzteFehlermeldung: ''
        });
        return { userId: uid, tempPassword: pwd };
    }

    return {
        computeTenantCreateSuggestionFromRow,
        patchStructureRowById,
        graphProvisionStructureGroupRow,
        graphProvisionPersonRowPublic
    };
}

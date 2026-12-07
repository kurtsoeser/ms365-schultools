/**
 * Klassenvorstände-Sammelgruppe in den Stammdaten (Klassen-Register).
 * @param {Record<string, any>} ctx
 */
export function installTenantSchoolGroupsKv(ctx) {
    ctx.getKvSammelGroupId = function getKvSammelGroupId() {
        const api = window.ms365AppDataV2;
        const setup = api && typeof api.getSetup === 'function' ? api.getSetup() : null;
        const matched = setup && setup.matched ? setup.matched : {};
        return ctx.normStr(matched.kvGroupId || '');
    };

    ctx.patchKvSammelGroupId = function patchKvSammelGroupId(group) {
        const api = window.ms365AppDataV2;
        if (!api || typeof api.patchSetup !== 'function') return;
        const gid = ctx.normStr(group && group.id);
        api.patchSetup({ matched: { kvGroupId: gid || null } });
        if (gid && group && typeof api.upsertCatalogLink === 'function') {
            api.upsertCatalogLink({
                kind: 'sammelgruppe',
                code: 'klassenvorstaende',
                graphGroupId: gid,
                displayName: ctx.normStr(group.displayName),
                mailNickname: ctx.normStr(group.mailNickname),
                mode: group.mode || 'matched',
                syncStatus: ''
            });
        } else if (!gid && typeof api.removeCatalogLink === 'function') {
            api.removeCatalogLink('sammelgruppe', 'klassenvorstaende');
        } else if (!gid && typeof api.upsertCatalogLink === 'function') {
            api.upsertCatalogLink({
                kind: 'sammelgruppe',
                code: 'klassenvorstaende',
                graphGroupId: '',
                displayName: '',
                mailNickname: '',
                mode: '',
                syncStatus: ''
            });
        }
        ctx.updateKvSammelGroupMatchActions();
    };

    ctx.updateKvSammelGroupMatchActions = function updateKvSammelGroupMatchActions() {
        const gid = ctx.getKvSammelGroupId();
        if (ctx.btnUnmatchKvGroup) ctx.btnUnmatchKvGroup.hidden = !gid;
        if (ctx.btnOpenKvGroup) ctx.btnOpenKvGroup.hidden = false;
        if (ctx.kvGroupMatchCell) ctx.kvGroupMatchCell.style.cursor = 'pointer';
        if (gid && ctx.kvGroupMatchCell && typeof ctx.setSingleGroupMatchStatus === 'function') {
            ctx.setSingleGroupMatchStatus(
                ctx.kvGroupMatchCell,
                {
                    found: true,
                    group: {
                        id: gid,
                        displayName: ctx.expectedKvGroupDisplayName(),
                        mailNickname: ctx.expectedKvGroupMailNickname()
                    }
                },
                ctx.expectedKvGroupMailNickname()
            );
        } else if (!gid && ctx.kvGroupMatchCell && typeof ctx.setSingleGroupMatchStatus === 'function') {
            const text = ctx.kvGroupMatchCell.textContent || '';
            if (/verknüpft|gefunden/i.test(text) || ctx.kvGroupMatchCell.dataset.state === 'ok') {
                ctx.setSingleGroupMatchStatus(ctx.kvGroupMatchCell, null);
            }
        }
    };

    ctx.expectedKvGroupMailNickname = function expectedKvGroupMailNickname() {
        const api = window.ms365AppDataV2;
        const link =
            api && typeof api.getCatalogLink === 'function'
                ? api.getCatalogLink('sammelgruppe', 'klassenvorstaende')
                : null;
        const fromLink = link && ctx.normStr(link.mailNickname);
        if (fromLink) return ctx.graphApi().sanitizeUnifiedGroupMailNickname(fromLink);
        const setup = api && typeof api.getSetup === 'function' ? api.getSetup() : null;
        const draftNick =
            setup && setup.kvDraft && ctx.normStr(setup.kvDraft.kvNewMailNick)
                ? ctx.normStr(setup.kvDraft.kvNewMailNick)
                : 'klassenvorstaende';
        return ctx.graphApi().sanitizeUnifiedGroupMailNickname(draftNick || 'klassenvorstaende');
    };

    ctx.expectedKvGroupDisplayName = function expectedKvGroupDisplayName() {
        const api = window.ms365AppDataV2;
        const link =
            api && typeof api.getCatalogLink === 'function'
                ? api.getCatalogLink('sammelgruppe', 'klassenvorstaende')
                : null;
        const fromLink = link && ctx.normStr(link.displayName);
        if (fromLink) return fromLink;
        const setup = api && typeof api.getSetup === 'function' ? api.getSetup() : null;
        const draftDn =
            setup && setup.kvDraft && ctx.normStr(setup.kvDraft.kvNewDisplayName)
                ? ctx.normStr(setup.kvDraft.kvNewDisplayName)
                : '';
        if (draftDn) return draftDn;
        const school =
            typeof ctx.getSchoolName === 'function'
                ? ctx.normStr(ctx.getSchoolName())
                : ctx.schoolNameInput
                  ? ctx.normStr(ctx.schoolNameInput.value)
                  : '';
        return school ? 'Klassenvorstände ' + school : 'Klassenvorstände';
    };

    ctx.collectKvEmailsFromClasses = function collectKvEmailsFromClasses() {
        const rows =
            typeof ctx.getClassesFromTextarea === 'function' ? ctx.getClassesFromTextarea() || [] : [];
        const out = [];
        const seen = new Set();
        rows.forEach(function (r) {
            const em = ctx.normStr(r && r.headEmail).toLowerCase();
            if (!em || em.indexOf('@') === -1 || seen.has(em)) return;
            seen.add(em);
            out.push(em);
        });
        return out;
    };

    ctx.restoreStoredKvGroupMatchStatus = function restoreStoredKvGroupMatchStatus() {
        const gid = ctx.getKvSammelGroupId();
        if (!ctx.kvGroupMatchCell || typeof ctx.setSingleGroupMatchStatus !== 'function') return;
        if (gid) {
            ctx.setSingleGroupMatchStatus(
                ctx.kvGroupMatchCell,
                {
                    found: true,
                    group: {
                        id: gid,
                        displayName: ctx.expectedKvGroupDisplayName(),
                        mailNickname: ctx.expectedKvGroupMailNickname()
                    }
                },
                ctx.expectedKvGroupMailNickname()
            );
        } else {
            ctx.setSingleGroupMatchStatus(ctx.kvGroupMatchCell, null);
        }
        ctx.updateKvSammelGroupMatchActions();
    };
}

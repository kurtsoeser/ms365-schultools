/**
 * Persistente Match-/Katalog-Brücke für Schulstruktur-Sync.
 * Abhängigkeiten werden injiziert, um Rückimporte aus bind.js zu vermeiden.
 */
export function createSchulstrukturMatchStore(deps) {
    const {
        loadState,
        loadMatchState,
        saveMatchState,
        isStructureTreeRootId,
        mergeStructureTreeRootRow,
        defaultStructureTreeRootRow,
        rootIds,
        catalogRefForStructureRow,
        applyMatchLinkUpdate,
        overlayCatalogOnMatchLinks,
        getAppData
    } = deps;

    function structureRowForMatchId(structureId) {
        const id = String(structureId || '');
        const st = loadState();
        if (isStructureTreeRootId(id)) {
            const details = st.settings && st.settings.structRootDetails;
            return mergeStructureTreeRootRow(id, details) || defaultStructureTreeRootRow(id);
        }
        const rows = Array.isArray(st.rows) ? st.rows : [];
        return rows.find((r) => String(r.id) === id) || null;
    }

    function syncMatchToCatalogAndDirectory(structureId, tenantGroupId, tenantUserId) {
        const api = getAppData();
        if (!api) return;
        const row = structureRowForMatchId(structureId);
        if (!row) return;
        const ref = catalogRefForStructureRow(row);
        if (ref && typeof api.upsertCatalogLink === 'function') {
            const existing =
                typeof api.getCatalogLink === 'function'
                    ? api.getCatalogLink(ref.kind, ref.code)
                    : null;
            api.upsertCatalogLink({
                kind: ref.kind,
                code: ref.code,
                graphGroupId: tenantGroupId || '',
                displayName:
                    existing && existing.displayName ? existing.displayName : '',
                mailNickname:
                    existing && existing.mailNickname ? existing.mailNickname : '',
                mode: tenantGroupId
                    ? (existing && existing.mode) || 'matched'
                    : ''
            });
        }
        if (String(row.typ || '') !== 'Person' || typeof api.patchSetup !== 'function') {
            return;
        }
        const em = String(row.personEmail || '')
            .trim()
            .toLowerCase();
        if (!em || em.indexOf('@') === -1) return;
        const uid = String(tenantUserId || '').trim();
        if (uid) {
            api.patchSetup({
                directoryMatchByEmail: {
                    [em]: {
                        graphUserId: uid,
                        displayName: String(row.personName || row.bezeichnung || ''),
                        userPrincipalName: em
                    }
                }
            });
        } else {
            api.patchSetup({ directoryMatchByEmailRemove: { [em]: true } });
        }
    }

    function saveMatchLinkPublic(structureId, tenantGroupId, note, tenantUserId) {
        const cur = loadMatchState().links || {};
        const next = applyMatchLinkUpdate(cur, structureId, {
            tenantGroupId,
            tenantUserId,
            note
        });
        saveMatchState(next);
        try {
            syncMatchToCatalogAndDirectory(
                structureId,
                tenantGroupId,
                tenantUserId
            );
        } catch {
            // ignore
        }
        try {
            window.__ms365MatchLinks = next;
        } catch {
            // ignore
        }
        try {
            window.dispatchEvent(
                new CustomEvent('ms365-match-links-changed', {
                    detail: { links: next }
                })
            );
        } catch {
            // ignore
        }
        return next;
    }

    function readCatalogSetup() {
        try {
            const api = getAppData();
            if (api && typeof api.getSetup === 'function') {
                return api.getSetup();
            }
        } catch {
            // ignore
        }
        return { catalogLinks: [], matched: {}, directoryMatchByEmail: {} };
    }

    function structureRowsForCatalogMatch(rows, settings) {
        const details = settings && settings.structRootDetails;
        const roots = rootIds
            .map((rootId) => mergeStructureTreeRootRow(rootId, details))
            .filter(Boolean);
        return (Array.isArray(rows) ? rows : []).concat(roots);
    }

    function effectiveMatchLinksFromStore() {
        const st = loadState();
        return overlayCatalogOnMatchLinks(
            loadMatchState().links || {},
            structureRowsForCatalogMatch(st.rows, st.settings),
            readCatalogSetup()
        );
    }

    return {
        structureRowForMatchId,
        syncMatchToCatalogAndDirectory,
        saveMatchLinkPublic,
        readCatalogSetup,
        structureRowsForCatalogMatch,
        effectiveMatchLinksFromStore
    };
}

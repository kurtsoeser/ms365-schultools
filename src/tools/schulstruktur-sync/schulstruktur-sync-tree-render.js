import { structureTreeRowShowsAddChildControl } from './schulstruktur-sync-helpers.js';
import { compareDe } from '../../shared/utils/strings.js';
import { getEl } from '../../shared/utils/dom.js';
import { buildStructuredTreeOrder, treeIconForRow, treeIconForVirtualItem } from './schulstruktur-sync-tree.js';
import { applyFilters, pillClass } from './schulstruktur-sync-stats.js';
import { renderStats } from './schulstruktur-sync-render.js';
export function renderTree(rows, selectedId, mode, collapsedSet, onToggleCollapse, structRootDetails, onStructureTreeAdd) {
    const tree = getEl('ssTree');
    if (!tree) return;
    tree.replaceChildren();

    const visible = applyFilters(rows, mode);
    renderStats(visible, mode);

    if (!visible.length) {
        const li = document.createElement('li');
        li.style.padding = '10px 12px';
        li.style.color = '#6c757d';
        li.textContent = rows.length ? 'Keine Treffer für den Filter.' : 'Noch keine Einheiten. Mit „Demo“ oder „Neu“ starten.';
        tree.appendChild(li);
        return;
    }

    const coll = collapsedSet || new Set();

    const ordered =
        mode === 'tenant'
            ? visible
                  .slice()
                  .sort((a, b) => compareDe(a.bezeichnung, b.bezeichnung))
                  .map((r) => ({ r, depth: 0 }))
            : buildStructuredTreeOrder(visible, collapsedSet, structRootDetails);

    for (const item of ordered) {
        if (item.virtual) {
            const li = document.createElement('li');
            const isSelectableRoot = (mode === 'struktur' || mode === 'match') && item.kind === 'root';
            const showBranchToggle = (mode === 'struktur' || mode === 'match') && item.hasKids && onToggleCollapse;

            if (showBranchToggle) {
                li.style.display = 'flex';
                li.style.alignItems = 'stretch';
                const togg = document.createElement('button');
                togg.type = 'button';
                togg.setAttribute(
                    'aria-expanded',
                    coll.has(String(item.rootId)) ? 'false' : 'true'
                );
                togg.setAttribute('aria-label', coll.has(String(item.rootId)) ? 'Bereich aufklappen' : 'Bereich einklappen');
                togg.style.flexShrink = '0';
                togg.style.width = '32px';
                togg.style.alignSelf = 'center';
                togg.style.border = 'none';
                togg.style.background = 'transparent';
                togg.style.cursor = 'pointer';
                togg.style.color = '#32325d';
                togg.textContent = coll.has(String(item.rootId)) ? '▸' : '▾';
                togg.addEventListener('click', (e) => {
                    e.stopPropagation();
                    onToggleCollapse(String(item.rootId));
                });
                li.appendChild(togg);
            }

            const isKursteamsPlaceholder = item.kind === 'kursteams';
            const row = isSelectableRoot || isKursteamsPlaceholder ? document.createElement('button') : document.createElement('div');
            if (isSelectableRoot) {
                row.type = 'button';
                row.dataset.ssSelect = String(item.rootId);
                row.dataset.ssType = String(item.typ || '');
                row.setAttribute(
                    'aria-current',
                    selectedId && String(selectedId) === String(item.rootId) ? 'true' : 'false'
                );
                row.style.border = 'none';
                row.style.background = 'rgba(50, 50, 93, 0.06)';
                row.style.font = 'inherit';
                row.style.textAlign = 'left';
                row.style.cursor = 'pointer';
                row.style.width = showBranchToggle ? 'auto' : '100%';
            } else if (isKursteamsPlaceholder) {
                row.type = 'button';
                row.dataset.ssOpenKursteams = '1';
                row.dataset.ssKurClassId = String(item.classId || '');
                row.setAttribute('aria-label', 'Kursteams öffnen');
                row.style.border = 'none';
                row.style.background = 'rgba(50, 50, 93, 0.03)';
                row.style.font = 'inherit';
                row.style.textAlign = 'left';
                row.style.cursor = 'pointer';
                row.style.width = showBranchToggle ? 'auto' : '100%';
            } else {
                row.style.background = 'rgba(50, 50, 93, 0.06)';
            }
            // Mit Zweig-Toggle: Zeile muss restliche Breite füllen, sonst kleben „Ordner“/Status-Pills am Namen.
            if (showBranchToggle) {
                row.style.flex = '1';
                row.style.minWidth = '0';
            } else if (!isSelectableRoot) {
                row.style.width = '100%';
            }
            row.style.display = 'flex';
            row.style.alignItems = 'center';
            row.style.gap = '8px';
            row.style.padding = '10px 12px';
            row.style.paddingLeft = String(12 + (item.depth || 0) * 18) + 'px';
            row.style.borderRadius = '6px';

            const vIcon = document.createElement('i');
            vIcon.setAttribute('aria-hidden', 'true');
            vIcon.className = 'bi ' + treeIconForVirtualItem(item);
            vIcon.style.flexShrink = '0';
            vIcon.style.fontSize = '1.1em';
            vIcon.style.lineHeight = '1';
            vIcon.style.opacity = '0.92';
            vIcon.style.color = 'var(--brand1)';

            const name = document.createElement('div');
            name.style.minWidth = '0';
            name.style.flex = '1';
            name.style.fontWeight = '900';
            name.style.color = '#32325d';
            name.style.overflow = 'hidden';
            name.style.textOverflow = 'ellipsis';
            name.style.whiteSpace = 'nowrap';
            name.textContent = item.label;

            const meta2 = document.createElement('div');
            meta2.className = 'pill';
            meta2.title = 'Bereich';
            meta2.textContent = item.typLabel
                ? item.typLabel
                : item.typ === 'SchuelerInnen'
                  ? 'Schüler:innen'
                  : item.typ === 'LehrerInnen'
                    ? 'Lehrer:innen'
                    : 'Verwaltung';

            const meta = document.createElement('div');
            meta.className = 'pill';
            meta.title = 'Sync-Status';
            if (item.kind === 'root' && item.rootSyncStatus) {
                meta.className = 'pill ' + pillClass(item.rootSyncStatus);
                meta.textContent = String(item.rootSyncStatus);
            } else {
                meta.textContent = '–';
            }
            if (mode === 'struktur' || mode === 'match') {
                // Im Struktur-Baum nur Typ/Labels anzeigen – keine Status-Pills.
                meta.style.display = 'none';
            }

            row.appendChild(vIcon);
            row.appendChild(name);
            row.appendChild(meta2);
            row.appendChild(meta);
            if (structureTreeRowShowsAddChildControl(mode, item) && typeof onStructureTreeAdd === 'function' && isSelectableRoot) {
                const addB = document.createElement('button');
                addB.type = 'button';
                addB.className = 'ss-tree-add-btn';
                addB.title = 'Unterpunkt hinzufügen';
                addB.setAttribute('aria-label', 'Unterpunkt hinzufügen');
                addB.textContent = '+';
                addB.style.cssText =
                    'flex-shrink:0;align-self:center;width:38px;min-width:38px;height:38px;border:1px solid color-mix(in srgb, var(--brand1) 28%, transparent);border-radius:10px;background:#fff;font-weight:1000;cursor:pointer;color:#32325d;line-height:1;padding:0;margin:0 4px 0 0;';
                addB.addEventListener('click', (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    onStructureTreeAdd(String(item.rootId || ''), String(item.typ || ''), addB);
                });
                const wrap = document.createElement('div');
                wrap.style.cssText = showBranchToggle
                    ? 'display:flex;flex:1;min-width:0;align-items:stretch;gap:0;'
                    : 'display:flex;width:100%;min-width:0;align-items:stretch;gap:0;';
                row.style.flex = '1';
                row.style.minWidth = '0';
                if (isSelectableRoot) row.style.width = 'auto';
                wrap.appendChild(row);
                wrap.appendChild(addB);
                li.appendChild(wrap);
            } else {
                li.appendChild(row);
            }
            tree.appendChild(li);
            continue;
        }

        const { r, depth, hasKids } = item;
        const li = document.createElement('li');
        const showToggle = (mode === 'struktur' || mode === 'match') && hasKids && onToggleCollapse;
        if (showToggle) {
            li.style.display = 'flex';
            li.style.alignItems = 'stretch';
            const togg = document.createElement('button');
            togg.type = 'button';
            togg.setAttribute('aria-expanded', coll.has(String(r.id)) ? 'false' : 'true');
            togg.setAttribute('aria-label', coll.has(String(r.id)) ? 'Zweig aufklappen' : 'Zweig einklappen');
            togg.style.flexShrink = '0';
            togg.style.width = '32px';
            togg.style.alignSelf = 'center';
            togg.style.border = 'none';
            togg.style.background = 'transparent';
            togg.style.cursor = 'pointer';
            togg.style.color = '#32325d';
            togg.textContent = coll.has(String(r.id)) ? '▸' : '▾';
            togg.addEventListener('click', (e) => {
                e.stopPropagation();
                onToggleCollapse(String(r.id));
            });
            li.appendChild(togg);
        }

        const btn = document.createElement('button');
        btn.type = 'button';
        btn.dataset.ssSelect = String(r.id);
        btn.dataset.ssType = String(r.typ || '');
        btn.setAttribute('aria-current', selectedId && String(selectedId) === String(r.id) ? 'true' : 'false');
        btn.style.paddingLeft = String(12 + depth * 18) + 'px';
        btn.style.display = 'flex';
        btn.style.alignItems = 'center';
        btn.style.gap = '8px';
        if (showToggle) btn.style.flex = '1';
        if (mode === 'struktur' || mode === 'match') {
            btn.draggable = true;
        }

        const rowIcon = document.createElement('i');
        rowIcon.setAttribute('aria-hidden', 'true');
        rowIcon.className = 'bi ' + treeIconForRow(r, mode);
        rowIcon.style.flexShrink = '0';
        rowIcon.style.fontSize = '1.08em';
        rowIcon.style.lineHeight = '1';
        rowIcon.style.opacity = '0.92';
        rowIcon.style.color = 'var(--brand1)';

        const name = document.createElement('div');
        name.style.minWidth = '0';
        name.style.flex = '1';
        name.style.fontWeight = '900';
        name.style.color = '#32325d';
        name.style.overflow = 'hidden';
        name.style.textOverflow = 'ellipsis';
        name.style.whiteSpace = 'nowrap';
        name.textContent = r.bezeichnung || '(ohne Bezeichnung)';

        const meta = document.createElement('div');
        if (mode === 'match') {
            const linkMap =
                (typeof window !== 'undefined' && window.__ms365MatchLinks) || {};
            const link = linkMap[String(r.id)] || null;
            const linked = !!(
                link &&
                (String(link.tenantGroupId || '').trim() || String(link.tenantUserId || '').trim())
            );
            meta.className =
                'jg-match-badge gd-sync-badge ' +
                (linked ? 'is-ok gd-sync-badge--ok' : 'is-warn gd-sync-badge--warn');
            meta.title = linked ? 'Mit Microsoft 365 verknüpft' : 'Noch nicht verknüpft';
            meta.innerHTML = linked
                ? '<i class="bi bi-check-circle-fill" aria-hidden="true"></i>Verknüpft'
                : '<i class="bi bi-exclamation-circle" aria-hidden="true"></i>Nicht verknüpft';
            btn.classList.add(linked ? 'is-matched' : 'is-unmatched');
        } else {
            meta.className = 'pill ' + pillClass(r.syncStatus);
            meta.title = mode === 'tenant' ? 'Art' : 'Sync-Status';
            meta.textContent =
                mode === 'tenant'
                    ? r.hiddenMembership
                        ? 'Kursteam'
                        : String(r.typ || '–')
                    : String(r.syncStatus || 'Ausstehend');
            if (mode === 'struktur') {
                // Im Struktur-Baum soll nicht der Status im Fokus stehen.
                meta.style.display = 'none';
            }
        }

        const meta2 = document.createElement('div');
        meta2.className = 'pill';
        meta2.title = mode === 'tenant' ? 'Alias / E-Mail' : 'Typ / Schuljahr';
        meta2.textContent =
            mode === 'tenant'
                ? String(r.alias || r.mail || '–')
                : mode === 'struktur'
                  ? String(r.typ || '–')
                  : String(r.typ || '–') + (r.schuljahr ? ' · ' + String(r.schuljahr) : '');

        btn.appendChild(
            mode === 'tenant' &&
                window.ms365GroupPhotoThumb &&
                typeof window.ms365GroupPhotoThumb.createThumb === 'function'
                ? window.ms365GroupPhotoThumb.createThumb({
                      groupId: String(r.id || ''),
                      displayName: String(r.bezeichnung || ''),
                      size: 'list'
                  })
                : rowIcon
        );
        btn.appendChild(name);
        if (mode === 'tenant' && r.onPremisesSyncEnabled) {
            const adPill = document.createElement('div');
            adPill.className = 'pill warn';
            adPill.title =
                'Aus lokalem Active Directory synchronisiert' +
                (r.onPremisesSamAccountName ? ' · SAM: ' + r.onPremisesSamAccountName : '');
            adPill.textContent = 'AD‑Sync';
            btn.appendChild(adPill);
        }
        if (mode === 'tenant' && r.adFlagged) {
            const flagPill = document.createElement('div');
            flagPill.className = 'pill';
            flagPill.style.borderColor = 'color-mix(in srgb, var(--brand1) 40%, transparent)';
            flagPill.style.background = 'color-mix(in srgb, var(--brand1) 12%, transparent)';
            flagPill.title = r.adFlagNote ? String(r.adFlagNote) : 'Für lokalen Admin markiert';
            flagPill.textContent = 'Markiert';
            btn.appendChild(flagPill);
        }
        btn.appendChild(meta2);
        btn.appendChild(meta);
        if (structureTreeRowShowsAddChildControl(mode, item) && typeof onStructureTreeAdd === 'function') {
            const addB = document.createElement('button');
            addB.type = 'button';
            addB.className = 'ss-tree-add-btn';
            addB.title = 'Unterpunkt hinzufügen';
            addB.setAttribute('aria-label', 'Unterpunkt hinzufügen');
            addB.textContent = '+';
            addB.style.cssText =
                'flex-shrink:0;align-self:center;width:38px;min-width:38px;height:38px;border:1px solid color-mix(in srgb, var(--brand1) 28%, transparent);border-radius:10px;background:#fff;font-weight:1000;cursor:pointer;color:#32325d;line-height:1;padding:0;margin:0 4px 0 0;';
            addB.addEventListener('click', (e) => {
                e.preventDefault();
                e.stopPropagation();
                onStructureTreeAdd(String(r.id || ''), String(r.typ || ''), addB);
            });
            const wrap = document.createElement('div');
            wrap.style.cssText = 'display:flex;flex:1;min-width:0;align-items:center;gap:0;';
            btn.style.flex = '1';
            btn.style.minWidth = '0';
            btn.style.width = 'auto';
            wrap.appendChild(btn);
            wrap.appendChild(addB);
            li.appendChild(wrap);
        } else {
            li.appendChild(btn);
        }
        tree.appendChild(li);
    }

    if (
        mode === 'tenant' &&
        window.ms365GroupPhotoThumb &&
        typeof window.ms365GroupPhotoThumb.hydrate === 'function'
    ) {
        window.ms365GroupPhotoThumb.hydrate(tree);
    }
}

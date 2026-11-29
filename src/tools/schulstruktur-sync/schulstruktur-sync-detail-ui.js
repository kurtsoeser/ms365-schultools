import './structure-rules.js';
import { getEl } from '../../shared/utils/dom.js';
import { compareDe, normStr } from '../../shared/utils/strings.js';
import { defaultStructureTreeRootRow, isStructureTreeRootId, mergeStructureTreeRootRow } from './schulstruktur-sync-tree.js';
import { normRoleKey } from './schulstruktur-sync-anlegen.js';

const structureRules = (typeof window !== 'undefined' && window.ms365StructureRules) ? window.ms365StructureRules : null;
export const canReparentStrict = structureRules && typeof structureRules.canReparent === 'function'
    ? structureRules.canReparent
    : () => false;
export const inferRootForType = structureRules && typeof structureRules.inferRootForType === 'function'
    ? structureRules.inferRootForType
    : () => '';
export function fillParentSelect(rows, currentId, childTyp) {
    const sel = getEl('ssUebergeordnet');
    if (!sel) return;
    const prev = sel.value || '';
    const ct = normStr(childTyp);
    const opts = rows
        .filter((r) => r && r.id && String(r.id) !== String(currentId || ''))
        .filter((r) => (ct ? canReparentStrict(ct, String(r.typ || '')) : true))
        .slice()
        .sort((a, b) => compareDe(a.bezeichnung, b.bezeichnung));

    sel.replaceChildren();
    const none = document.createElement('option');
    none.value = '';
    none.textContent = '(keine)';
    sel.appendChild(none);

    for (const r of opts) {
        const o = document.createElement('option');
        o.value = String(r.id);
        o.textContent = String(r.bezeichnung || '(ohne Bezeichnung)') + ' – ' + String(r.typ || '');
        sel.appendChild(o);
    }
    if (prev && opts.some((r) => String(r.id) === String(prev))) sel.value = prev;
}

export function isValidStructureParentChild(childTyp, parentId, rows) {
    const c = normStr(childTyp);
    if (!c) return false;
    const pid = normStr(parentId);
    if (!pid) {
        const root = inferRootForType(c);
        return canReparentStrict(c, root);
    }
    const pRow = rows.find((r) => String(r.id) === String(pid));
    if (!pRow) return false;
    return canReparentStrict(c, String(pRow.typ || ''));
}

function fillPersonKontaktFields(cur, typEffective, personInfoByRole) {
    const wrap = getEl('ssPersonKontaktWrap');
    const inpN = getEl('ssPersonName');
    const inpE = getEl('ssPersonEmail');
    if (!wrap || !inpN || !inpE) return;
    const t = String(typEffective || '');
    if (t === 'Person' && cur && !cur.isStructureTreeRoot) {
        wrap.style.display = '';
        const labelForRole = normStr(getEl('ssBezeichnung')?.value) || String(cur.bezeichnung || '');
        const fromRole =
            personInfoByRole && typeof personInfoByRole.get === 'function'
                ? personInfoByRole.get(normRoleKey(labelForRole)) || {}
                : {};
        const storedN = normStr(cur.personName);
        const storedE = normStr(cur.personEmail).toLowerCase();
        const active = typeof document !== 'undefined' ? document.activeElement : null;
        if (active !== inpN && active !== inpE) {
            inpN.value = storedN || normStr(fromRole.name) || '';
            inpE.value = storedE || normStr(fromRole.email).toLowerCase() || '';
        }
    } else {
        wrap.style.display = 'none';
        inpN.value = '';
        inpE.value = '';
    }
}

export function refreshStrukturTypDependentUi(ctx) {
    const hintTyp = getEl('ssTypM365Hint');
    const hintOwn = getEl('ssStructOwnerTabHint');
    const hintMem = getEl('ssStructMemberTabHint');
    const besch = getEl('ssBeschreibung');
    const mode = ctx && ctx.mode;
    const selectedId = ctx && ctx.selectedId;
    const rowsStruktur = (ctx && ctx.rowsStruktur) || [];
    const structRootDetails = ctx && ctx.structRootDetails;
    if (mode !== 'struktur' || !selectedId) {
        if (hintTyp) hintTyp.textContent = '';
        const onTabs = ctx && ctx.onPersonDetailTabs;
        if (typeof onTabs === 'function') onTabs('');
        fillPersonKontaktFields(null, '', null);
        return;
    }
    const typFromDom = normStr(getEl('ssTyp')?.value);
    let cur = rowsStruktur.find((r) => String(r.id) === String(selectedId));
    if (!cur && isStructureTreeRootId(selectedId)) {
        cur = mergeStructureTreeRootRow(selectedId, structRootDetails);
    }
    const rowTyp = cur ? String(cur.typ || '') : '';
    const t = typFromDom || rowTyp;

    const typHints = {
        Jahrgang:
            'Organisatorische Jahrgangs‑Einheit unter „Schüler:innen“. Untergeordnet: Klassen. Kein eigenes M365‑Team/Gruppe vorgesehen.',
        Klasse:
            'Klasse unter einem Jahrgang. Darunter: Kursteams (M365‑Teams, oft HiddenMembership) und ggf. Gruppen.',
        Arbeitsgemeinschaft:
            'Lehrer:innen‑Fachgemeinschaft. In M365 oft eine eigene M365‑Gruppe oder ein Team; Besitzer/Mitglieder steuern Zugriff.',
        Kursteam:
            'Kurs‑Team: in M365 typischerweise ein Team mit HiddenMembership; Besitzer/Mitglieder entsprechen Lehrkräften und SuS im Kurs.',
        Gruppe:
            'M365‑Gruppe oder Team (SOLL). Beschreibung wird bei „Im Tenant anlegen“ als Graph‑description genutzt; Besitzer/Mitglieder für das Gruppenobjekt.',
        Person: ''
    };
    if (hintTyp) hintTyp.textContent = typHints[t] || '';

    const defOwn =
        'Besitzer für diese Einheit (lokal gespeichert). Wenn du oben rechts angemeldet bist, kannst du User bequem über Entra suchen.';
    const defMem =
        'Mitglieder für diese Einheit (lokal gespeichert). Wenn du oben rechts angemeldet bist, kannst du User bequem über Entra suchen.';
    if (hintOwn) hintOwn.textContent = t === 'Person' ? '' : defOwn;
    if (hintMem) hintMem.textContent = t === 'Person' ? '' : defMem;

    const ph = {
        Jahrgang: 'Optional: interner Hinweis zur Jahrgangs‑Einheit.',
        Klasse: 'Optional: interner Hinweis zur Klasse.',
        Arbeitsgemeinschaft: 'Optional: interner Hinweis zur ARGE.',
        Kursteam: 'Optional: interner Hinweis zum Kursteam.',
        Gruppe: 'Wird bei „Im Tenant anlegen“ als Beschreibung der Microsoft‑365‑Gruppe (Graph-Feld description) gesetzt.',
        Person: 'Optional: interne Notiz zur Rolle (kein Ersatz für Benutzerprofile in Entra ID).'
    };
    if (besch && cur && !cur.isStructureTreeRoot && ph[t]) {
        besch.setAttribute('placeholder', ph[t]);
    }

    const onTabs = ctx && ctx.onPersonDetailTabs;
    if (typeof onTabs === 'function') onTabs(t);
    const pir = ctx && ctx.personInfoByRole;
    fillPersonKontaktFields(cur, t, pir);
}

function showDetail(isOn) {
    const hint = getEl('ssHint');
    const detail = getEl('ssDetail');
    const tenantDetail = getEl('ssTenantDetail');
    if (hint) hint.style.display = isOn ? 'none' : '';
    if (detail) detail.style.display = isOn ? '' : 'none';
    if (tenantDetail) tenantDetail.style.display = 'none';
}

export function setDetailFromRow(row, rows) {
    if (!row) {
        showDetail(false);
        return;
    }
    showDetail(true);
    fillParentSelect(rows, row.id, String(row.typ || ''));
    getEl('ssBezeichnung').value = String(row.bezeichnung || '');
    const besch = getEl('ssBeschreibung');
    if (besch) besch.value = String(row.beschreibung || '');
    getEl('ssTyp').value = String(row.typ || 'Gruppe');
    getEl('ssSchuljahr').value = String(row.schuljahr || '');
    getEl('ssStatus').value = String(row.status || 'Aktiv');
    getEl('ssUebergeordnet').value = String(row.parentId || '');
    getEl('ssSyncStatus').value = String(row.syncStatus || 'Ausstehend');
    getEl('ssLetzteFehlermeldung').value = String(row.letzteFehlermeldung || '');

    // Schema-spezifische Felder (Anlegen)
    const jgYear = getEl('ssJgYear');
    const jgSuffix = getEl('ssJgSuffix');
    const argeCode = getEl('ssArgeCode');
    const argeName = getEl('ssArgeName');
    const ktKlasse = getEl('ssKtKlasse');
    const ktFach = getEl('ssKtFach');
    const ktGruppe = getEl('ssKtGruppe');
    if (jgYear) jgYear.value = String(row.jgYear || '');
    if (jgSuffix) jgSuffix.value = String(row.jgSuffix || '');
    if (argeCode) argeCode.value = String(row.argeCode || '');
    if (argeName) argeName.value = String(row.argeName || '');
    if (ktKlasse) ktKlasse.value = String(row.ktKlasse || '');
    if (ktFach) ktFach.value = String(row.ktFach || '');
    if (ktGruppe) ktGruppe.value = String(row.ktGruppe || '');

    // Tenant-Create Meta (Anlegen)
    const target = getEl('ssStructTenantTarget');
    const vis = getEl('ssStructTenantVisibility');
    const nick = getEl('ssStructTenantMailNick');
    const created = getEl('ssStructTenantCreatedId');
    if (target) target.value = String(row.tenantTarget || '');
    if (vis) vis.value = String(row.tenantVisibility || '');
    if (nick) nick.value = String(row.tenantMailNickname || '');
    if (created) created.value = String(row.tenantGroupId || '');

    const ue = getEl('ssUebergeordnet');
    const typEl = getEl('ssTyp');
    if (row.isStructureTreeRoot) {
        if (ue) {
            ue.disabled = true;
            ue.value = '';
        }
        if (typEl) typEl.disabled = true;
    } else {
        if (ue) ue.disabled = false;
        if (typEl) typEl.disabled = false;
    }
}

/* Tenant-Detail-UI → schulstruktur-sync-tenant-detail-ui.js */

export function readDetailToRow(row) {
    const next = Object.assign({}, row);
    next.bezeichnung = normStr(getEl('ssBezeichnung')?.value);
    next.beschreibung = normStr(getEl('ssBeschreibung')?.value);
    next.typ = normStr(getEl('ssTyp')?.value) || 'Gruppe';
    next.schuljahr = normStr(getEl('ssSchuljahr')?.value);
    next.status = normStr(getEl('ssStatus')?.value) || 'Aktiv';
    next.parentId = normStr(getEl('ssUebergeordnet')?.value);
    next.syncStatus = normStr(getEl('ssSyncStatus')?.value) || 'Ausstehend';
    next.letzteFehlermeldung = normStr(getEl('ssLetzteFehlermeldung')?.value);
    if (next.typ === 'Person') {
        next.personName = normStr(getEl('ssPersonName')?.value);
        next.personEmail = normStr(getEl('ssPersonEmail')?.value).toLowerCase();
    } else {
        next.personName = '';
        next.personEmail = '';
    }

    // Schema-spezifische Meta (nur für Anlegen; optional)
    next.jgYear = normStr(getEl('ssJgYear')?.value);
    next.jgSuffix = normStr(getEl('ssJgSuffix')?.value);
    next.argeCode = normStr(getEl('ssArgeCode')?.value);
    next.argeName = normStr(getEl('ssArgeName')?.value);
    next.ktKlasse = normStr(getEl('ssKtKlasse')?.value);
    next.ktFach = normStr(getEl('ssKtFach')?.value);
    next.ktGruppe = normStr(getEl('ssKtGruppe')?.value);

    // Tenant-Create Meta (Anlegen)
    next.tenantTarget = normStr(getEl('ssStructTenantTarget')?.value);
    next.tenantVisibility = normStr(getEl('ssStructTenantVisibility')?.value);
    if (row.isStructureTreeRoot) {
        const canon = defaultStructureTreeRootRow(row.id);
        if (canon) {
            next.typ = canon.typ;
            next.parentId = '';
            next.id = String(row.id);
            next.isStructureTreeRoot = true;
        }
    }
    return next;
}

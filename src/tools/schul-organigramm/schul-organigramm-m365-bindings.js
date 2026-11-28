import { normStr } from './schul-organigramm-class-keys.js';

/** @typedef {'unified'|'security'|'mailSecurity'|'distribution'|'groupChat'} SchulOrgGroupKind */
/** @typedef {'unified'|'security'|'mailSecurity'|'distribution'|'groupChat'|'mailbox'} SchulOrgM365ObjectKind */

/** Alle Microsoft-365-Objekttypen, die einem Bereich zugeordnet werden können. */
export const SCHUL_ORG_M365_OBJECT_KINDS = [
    'unified',
    'security',
    'mailSecurity',
    'distribution',
    'groupChat',
    'mailbox'
];

/**
 * @param {unknown} kind
 * @returns {SchulOrgM365ObjectKind|''}
 */
export function normalizeSchulOrgM365ObjectKind(kind) {
    const k = normStr(kind).toLowerCase();
    if (!k) return '';
    if (k === 'mailbox' || k === 'sharedmailbox' || k === 'shared_mailbox' || k === 'postfach') {
        return 'mailbox';
    }
    if (k === 'security' || k === 'sg') return 'security';
    if (k === 'mailsecurity' || k === 'mail_security' || k === 'mesg') return 'mailSecurity';
    if (k === 'distribution' || k === 'dl' || k === 'verteiler') return 'distribution';
    if (
        k === 'groupchat' ||
        k === 'group_chat' ||
        k === 'chat' ||
        k === 'gruppenchat' ||
        k === 'teamschat' ||
        k === 'teams_chat'
    ) {
        return 'groupChat';
    }
    if (
        k === 'unified' ||
        k === 'm365' ||
        k === 'microsoft365' ||
        k === 'gruppe' ||
        k === 'group'
    ) {
        return 'unified';
    }
    return 'unified';
}

/**
 * @param {unknown} kind
 */
export function schulOrgM365ObjectKindLabel(kind) {
    const k = normalizeSchulOrgM365ObjectKind(kind);
    if (k === 'mailbox') return 'Freigegebenes Postfach';
    if (!k) return 'Microsoft 365';
    return schulOrgGroupKindLabel(k);
}

/**
 * @param {unknown} kind
 */
export function schulOrgM365ObjectKindIcon(kind) {
    const k = normalizeSchulOrgM365ObjectKind(kind);
    if (k === 'mailbox') return schulOrgMailboxIcon();
    if (!k) return 'bi-microsoft';
    return schulOrgGroupKindIcon(k);
}

/**
 * @returns {Record<SchulOrgM365ObjectKind, { mode: string, id: string|null, label: string|null, mail: string|null, upn: string|null, webUrl: string|null }>}
 */
export function emptySchulOrgM365Bindings() {
    /** @type {Record<string, { mode: string, id: string|null, label: string|null, mail: string|null, upn: string|null, webUrl: string|null }>} */
    const out = {};
    SCHUL_ORG_M365_OBJECT_KINDS.forEach(function (kind) {
        out[kind] = {
            mode: 'none',
            id: null,
            label: null,
            mail: null,
            upn: null,
            webUrl: null
        };
    });
    return /** @type {any} */ (out);
}

/**
 * Eine Binding-Zeile normalisieren.
 * @param {unknown} raw
 * @param {SchulOrgM365ObjectKind} kind
 */
export function normalizeSchulOrgM365Binding(raw, kind) {
    const k = normalizeSchulOrgM365ObjectKind(kind) || 'unified';
    const b = raw && typeof raw === 'object' ? raw : {};
    const modeRaw = normStr(b.mode || b.groupMode || b.mailboxMode).toLowerCase();
    const mode = modeRaw === 'match' || modeRaw === 'create' ? modeRaw : 'none';
    const id = mode === 'none' ? null : normStr(b.id || b.groupId || b.chatId || b.mailboxId) || null;
    const label =
        mode === 'none' ? null : normStr(b.label || b.groupLabel || b.mailboxLabel) || null;
    const mail =
        mode === 'none'
            ? null
            : normStr(b.mail || b.groupMail).toLowerCase() || null;
    const upn =
        k === 'mailbox' && mode !== 'none'
            ? normStr(b.upn || b.mailboxUpn).toLowerCase() || null
            : null;
    const webUrl = k === 'groupChat' && mode !== 'none' ? normStr(b.webUrl || b.chatWebUrl) || null : null;
    return {
        mode: mode,
        id: id,
        label: label,
        mail: mail,
        upn: upn,
        webUrl: webUrl
    };
}

/**
 * Legacy groupMode/groupKind/mailbox* → bindings und zurück spiegeln.
 * @param {unknown} raw
 */
export function normalizeSchulOrgM365(raw) {
    if (!raw || typeof raw !== 'object') return null;
    const bindings = emptySchulOrgM365Bindings();
    const srcBindings = raw.bindings && typeof raw.bindings === 'object' ? raw.bindings : null;
    if (srcBindings) {
        SCHUL_ORG_M365_OBJECT_KINDS.forEach(function (kind) {
            if (srcBindings[kind] != null) {
                bindings[kind] = normalizeSchulOrgM365Binding(srcBindings[kind], kind);
            }
        });
    } else {
        const gk = normalizeSchulOrgGroupKind(raw.groupKind || 'unified');
        const gm = normStr(raw.groupMode).toLowerCase();
        const groupMode = gm === 'match' || gm === 'create' ? gm : 'none';
        if (groupMode !== 'none') {
            const slot = gk === 'groupChat' ? 'groupChat' : gk;
            bindings[slot] = normalizeSchulOrgM365Binding(
                {
                    mode: groupMode,
                    id: raw.groupId,
                    label: raw.groupLabel,
                    mail: raw.groupMail,
                    webUrl: raw.chatWebUrl || raw.webUrl
                },
                slot
            );
        }
        const mm = normStr(raw.mailboxMode).toLowerCase();
        const mailboxMode = mm === 'match' || mm === 'create' ? mm : 'none';
        if (mailboxMode !== 'none') {
            bindings.mailbox = normalizeSchulOrgM365Binding(
                {
                    mode: mailboxMode,
                    id: raw.mailboxId,
                    label: raw.mailboxLabel,
                    upn: raw.mailboxUpn
                },
                'mailbox'
            );
        }
    }

    const entraOrder = ['unified', 'security', 'mailSecurity', 'distribution'];
    let primaryKind = 'unified';
    let primary = bindings.unified;
    for (let i = 0; i < entraOrder.length; i++) {
        const kind = entraOrder[i];
        const b = bindings[kind];
        if (b && (b.mode === 'match' || b.mode === 'create' || b.id)) {
            primaryKind = kind;
            primary = b;
            break;
        }
    }
    const mb = bindings.mailbox;
    return {
        bindings: bindings,
        groupMode: primary && primary.mode !== 'none' ? primary.mode : 'none',
        groupKind: primaryKind,
        groupId: primary && primary.mode !== 'none' ? primary.id : null,
        groupLabel: primary && primary.mode !== 'none' ? primary.label : null,
        groupMail: primary && primary.mode !== 'none' ? primary.mail : null,
        mailboxMode: mb && mb.mode !== 'none' ? mb.mode : 'none',
        mailboxUpn: mb && mb.mode !== 'none' ? mb.upn : null,
        mailboxLabel: mb && mb.mode !== 'none' ? mb.label : null,
        mailboxId: mb && mb.mode !== 'none' ? mb.id : null
    };
}

/**
 * @param {object|null|undefined} m365
 * @param {SchulOrgM365ObjectKind} kind
 */
export function getSchulOrgM365Binding(m365, kind) {
    const norm = normalizeSchulOrgM365(m365 || {});
    const k = normalizeSchulOrgM365ObjectKind(kind);
    if (!norm || !k) return normalizeSchulOrgM365Binding(null, 'unified');
    return norm.bindings[k] || normalizeSchulOrgM365Binding(null, k);
}

/**
 * @param {object|null|undefined} m365
 * @param {SchulOrgM365ObjectKind} kind
 * @param {object|null} patch
 */
export function setSchulOrgM365Binding(m365, kind, patch) {
    const norm = normalizeSchulOrgM365(m365 || {}) || {
        bindings: emptySchulOrgM365Bindings()
    };
    const k = normalizeSchulOrgM365ObjectKind(kind);
    if (!k) return normalizeSchulOrgM365(norm);
    if (patch == null) {
        norm.bindings[k] = normalizeSchulOrgM365Binding(null, k);
    } else {
        norm.bindings[k] = normalizeSchulOrgM365Binding(
            Object.assign({}, norm.bindings[k] || {}, patch),
            k
        );
    }
    return normalizeSchulOrgM365({ bindings: norm.bindings });
}

/**
 * @param {unknown} kind
 * @returns {SchulOrgGroupKind}
 */
export function normalizeSchulOrgGroupKind(kind) {
    const k = normStr(kind).toLowerCase();
    if (k === 'security' || k === 'sg') return 'security';
    if (k === 'mailsecurity' || k === 'mail_security' || k === 'mesg') return 'mailSecurity';
    if (k === 'distribution' || k === 'dl' || k === 'verteiler') return 'distribution';
    if (
        k === 'groupchat' ||
        k === 'group_chat' ||
        k === 'chat' ||
        k === 'gruppenchat' ||
        k === 'teamschat' ||
        k === 'teams_chat'
    ) {
        return 'groupChat';
    }
    return 'unified';
}

/**
 * @param {unknown} kind
 */
export function schulOrgGroupKindLabel(kind) {
    const k = normalizeSchulOrgGroupKind(kind);
    if (k === 'security') return 'Sicherheitsgruppe';
    if (k === 'mailSecurity') return 'E-Mail-Sicherheitsgruppe';
    if (k === 'distribution') return 'Verteilerliste';
    if (k === 'groupChat') return 'Teams-Gruppenchat';
    return 'Microsoft 365-Gruppe';
}

/**
 * Bootstrap-Icon-Klasse für Entra-/Exchange-/Teams-Objekttypen.
 * @param {unknown} kind
 * @returns {string}
 */
export function schulOrgGroupKindIcon(kind) {
    const k = normalizeSchulOrgGroupKind(kind);
    if (k === 'security') return 'bi-shield-lock';
    if (k === 'mailSecurity') return 'bi-envelope-paper';
    if (k === 'distribution') return 'bi-mailbox';
    if (k === 'groupChat') return 'bi-chat-dots-fill';
    return 'bi-people-fill';
}

/** Icon für freigegebenes Postfach (parallel zu groupKind). */
export function schulOrgMailboxIcon() {
    return 'bi-envelope-at';
}

/**
 * Ob der Objekttyp eine Entra-/Exchange-Gruppe ist (anlegbar via Graph-Gruppen-API).
 * @param {unknown} kind
 */
export function schulOrgGroupKindIsEntraGroup(kind) {
    return normalizeSchulOrgGroupKind(kind) !== 'groupChat';
}

/**
 * @param {object|null|undefined} g Graph-Gruppe
 * @returns {SchulOrgGroupKind}
 */
export function inferSchulOrgGroupKind(g) {
    if (!g || typeof g !== 'object') return 'unified';
    const types = Array.isArray(g.groupTypes) ? g.groupTypes : [];
    if (types.indexOf('Unified') !== -1) return 'unified';
    if (g.securityEnabled && g.mailEnabled) return 'mailSecurity';
    if (g.securityEnabled && !g.mailEnabled) return 'security';
    if (g.mailEnabled) return 'distribution';
    return 'unified';
}

/**
 * Vorschlag für Graph-mailNickname aus Bereichsname.
 * @param {string} displayName
 */
export function suggestSchulOrgMailNickname(displayName) {
    let s = normStr(displayName)
        .toLowerCase()
        .replace(/ä/g, 'ae')
        .replace(/ö/g, 'oe')
        .replace(/ü/g, 'ue')
        .replace(/ß/g, 'ss');
    try {
        s = s.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    } catch {
        /* ignore */
    }
    s = s
        .replace(/[^a-z0-9._-]+/g, '-')
        .replace(/-+/g, '-')
        .replace(/^[-._]+|[-._]+$/g, '');
    if (!s) s = 'bereich';
    return s.slice(0, 60);
}

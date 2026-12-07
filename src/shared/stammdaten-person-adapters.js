/**
 * Adapter: Stammdaten-Personenzeile → Personen-Detail-Drawer.
 */
import { openPersonenDetailDrawer, createPersonOpenButton } from './personen-detail-drawer.js';

function normStr(v) {
    return String(v ?? '').trim();
}

function normEmail(v) {
    return normStr(v).toLowerCase();
}

function graphIdFromMatch(ctx, email) {
    const em = normEmail(email);
    if (!em || typeof ctx.getDirectoryMatchByEmail !== 'function') return '';
    const m = ctx.getDirectoryMatchByEmail(em);
    return normStr(m && (m.graphUserId || m.id));
}

/**
 * @param {Record<string, any>} ctx
 * @param {{ email?: string, name?: string, code?: string }} row
 * @param {{ role?: string, sourceLabel?: string, initialTab?: string }} [opts]
 */
export function openStammdatenPersonDrawer(ctx, row, opts) {
    const o = opts || {};
    const email = normEmail(row && row.email);
    const name = normStr(row && row.name) || email || 'Person';
    const role = normStr(o.role) || 'Person';
    const userId = graphIdFromMatch(ctx, email);
    const source =
        normStr(o.sourceLabel) ||
        'Stammdaten › ' + role + (email ? ' › ' + email : name ? ' › ' + name : '');

    return openPersonenDetailDrawer({
        userId: userId || undefined,
        email: email || undefined,
        title: name,
        sourceLabel: source,
        initialTab: o.initialTab || 'profil',
        onClose: typeof o.onClose === 'function' ? o.onClose : undefined
    });
}

export function openTeacherPersonDrawer(ctx, row, opts) {
    return openStammdatenPersonDrawer(
        ctx,
        row,
        Object.assign({}, opts, {
            role: 'Lehrer',
            sourceLabel: (opts && opts.sourceLabel) || 'Stammdaten › Lehrer › ' + (normStr(row && row.name) || normEmail(row && row.email) || 'Lehrkraft')
        })
    );
}

export function openStudentPersonDrawer(ctx, row, opts) {
    const klasse = normStr(row && row.klasse);
    return openStammdatenPersonDrawer(
        ctx,
        row,
        Object.assign({}, opts, {
            role: 'Schüler',
            sourceLabel:
                (opts && opts.sourceLabel) ||
                'Stammdaten › Schüler' +
                    (klasse ? ' › ' + klasse : '') +
                    ' › ' +
                    (normStr(row && row.name) || normEmail(row && row.email) || 'Schüler:in')
        })
    );
}

/**
 * Deep-Link: ?person=email:x | id:guid | plain-email
 */
export function parsePersonDeepLinkParam(raw) {
    const v = normStr(raw);
    if (!v) return null;
    const m = v.match(/^(email|mail|id|user)\s*[:=]\s*(.+)$/i);
    if (m) {
        const kind = m[1].toLowerCase();
        const val = normStr(m[2]);
        if (kind === 'id' || kind === 'user') return { type: 'id', userId: val };
        return { type: 'email', email: val.toLowerCase() };
    }
    if (v.includes('@')) return { type: 'email', email: v.toLowerCase() };
    if (/^[0-9a-f-]{20,}$/i.test(v)) return { type: 'id', userId: v };
    return { type: 'email', email: v.toLowerCase() };
}

/**
 * @param {Record<string, any>} ctx
 * @param {string} [param]
 */
export async function consumePersonDeepLink(ctx, param) {
    const parsed = parsePersonDeepLinkParam(
        param != null ? param : new URLSearchParams(location.search).get('person')
    );
    if (!parsed) return false;

    if (parsed.type === 'id') {
        await openPersonenDetailDrawer({
            userId: parsed.userId,
            title: 'Person',
            sourceLabel: 'Stammdaten › Person'
        });
        return true;
    }

    const email = parsed.email;
    let row = { email, name: email };
    if (typeof ctx.getTeachersFromTextarea === 'function') {
        const t = (ctx.getTeachersFromTextarea() || []).find(
            (r) => normEmail(r && r.email) === email
        );
        if (t) {
            await openTeacherPersonDrawer(ctx, t);
            return true;
        }
    }
    if (typeof ctx.getStudentsFromTextarea === 'function') {
        const s = (ctx.getStudentsFromTextarea() || []).find(
            (r) => normEmail(r && r.email) === email
        );
        if (s) {
            await openStudentPersonDrawer(ctx, s);
            return true;
        }
    }
    await openStammdatenPersonDrawer(ctx, row, { role: 'Person' });
    return true;
}

export { createPersonOpenButton };

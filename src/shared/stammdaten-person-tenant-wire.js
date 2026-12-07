/**
 * Verdrahtet Personen-Drawer an Tenant-Settings.
 */
import {
    openTeacherPersonDrawer,
    openStudentPersonDrawer,
    openStammdatenPersonDrawer,
    consumePersonDeepLink,
    createPersonOpenButton
} from './stammdaten-person-adapters.js';

/**
 * @param {Record<string, any>} ctx
 */
export function installStammdatenPersonDrawerWire(ctx) {
    if (!ctx || ctx.__sdPersonWired) return;
    ctx.__sdPersonWired = true;

    ctx.openTeacherPersonDrawer = function (row, opts) {
        return openTeacherPersonDrawer(ctx, row, opts);
    };
    ctx.openStudentPersonDrawer = function (row, opts) {
        return openStudentPersonDrawer(ctx, row, opts);
    };
    ctx.openStammdatenPersonDrawer = function (row, opts) {
        return openStammdatenPersonDrawer(ctx, row, opts);
    };
    ctx.createPersonOpenButton = createPersonOpenButton;
    ctx.consumeStammdatenPersonDeepLink = function () {
        return consumePersonDeepLink(ctx);
    };

    window.ms365TenantOpenPersonDrawer = function (row, opts) {
        return openStammdatenPersonDrawer(ctx, row, opts);
    };

    window.setTimeout(function () {
        try {
            const params = new URLSearchParams(location.search);
            if (!params.get('person')) return;
            void consumePersonDeepLink(ctx).then(function (ok) {
                if (!ok) return;
                params.delete('person');
                const q = params.toString();
                const next = location.pathname + (q ? '?' + q : '') + location.hash;
                if (typeof history.replaceState === 'function') {
                    history.replaceState(null, '', next);
                }
            });
        } catch (e) {
            console.warn('[sd-person] deep-link', e);
        }
    }, 450);
}

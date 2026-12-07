/**
 * Verdrahtet Stammdaten-M365-Drawer an Tenant-Settings-Kontext + Deep-Links.
 */
import {
    openArgeM365Drawer,
    openSubjectM365Drawer,
    openClassM365Drawer,
    openSammelgruppeM365Drawer,
    openSchoolWideM365Drawer,
    openAudienceM365Drawer,
    openUnterrichtsteamM365Drawer,
    consumeM365DeepLink,
    createManageButton
} from './stammdaten-m365-adapters.js';
import { BUILTIN_AUDIENCE_SCHULLEITUNG, BUILTIN_AUDIENCE_VERWALTUNG } from './administration-audience-groups.js';

/**
 * @param {Record<string, any>} ctx
 */
export function installStammdatenM365DrawerWire(ctx) {
    if (!ctx || ctx.__sdM365Wired) return;
    ctx.__sdM365Wired = true;

    ctx.openArgeM365Drawer = function (row) {
        return openArgeM365Drawer(ctx, row);
    };
    ctx.openSubjectM365Drawer = function (row) {
        return openSubjectM365Drawer(ctx, row);
    };
    ctx.openClassM365Drawer = function (row) {
        return openClassM365Drawer(ctx, row);
    };
    ctx.openLehrerSammelM365Drawer = function () {
        return openSammelgruppeM365Drawer(ctx, 'lehrer');
    };
    ctx.openSchuelerSammelM365Drawer = function () {
        return openSammelgruppeM365Drawer(ctx, 'schueler');
    };
    ctx.openKvSammelM365Drawer = function () {
        return openSammelgruppeM365Drawer(ctx, 'kv');
    };
    ctx.openUnterrichtsteamM365Drawer = function (row) {
        return openUnterrichtsteamM365Drawer(ctx, row);
    };
    ctx.openSgaM365Drawer = function () {
        return openSchoolWideM365Drawer(ctx, 'sga');
    };
    ctx.openStudentCouncilM365Drawer = function () {
        return openSchoolWideM365Drawer(ctx, 'studentCouncil');
    };
    ctx.openAudienceM365Drawer = function (group, opts) {
        return openAudienceM365Drawer(ctx, group, opts);
    };
    ctx.openSchulleitungM365Drawer = function (opts) {
        return openAudienceM365Drawer(
            ctx,
            { id: BUILTIN_AUDIENCE_SCHULLEITUNG, label: 'Schulleitung' },
            opts
        );
    };
    ctx.openVerwaltungSammelM365Drawer = function (opts) {
        return openAudienceM365Drawer(
            ctx,
            { id: BUILTIN_AUDIENCE_VERWALTUNG, label: 'Verwaltung' },
            opts
        );
    };
    ctx.createM365ManageButton = createManageButton;

    ctx.consumeStammdatenM365DeepLink = function () {
        return consumeM365DeepLink(ctx);
    };

    window.ms365TenantOpenAudienceM365 = function (group, opts) {
        return openAudienceM365Drawer(ctx, group, opts);
    };

    // Deep-Link nach UI-Ready (kurz verzögert, damit Register/Hash greifen)
    window.setTimeout(function () {
        try {
            const params = new URLSearchParams(location.search);
            if (!params.get('m365')) return;
            void consumeM365DeepLink(ctx).then(function (ok) {
                if (!ok) return;
                params.delete('m365');
                const q = params.toString();
                const next = location.pathname + (q ? '?' + q : '') + location.hash;
                if (typeof history.replaceState === 'function') {
                    history.replaceState(null, '', next);
                }
            });
        } catch (e) {
            console.warn('[sd-m365] deep-link', e);
        }
    }, 400);
}

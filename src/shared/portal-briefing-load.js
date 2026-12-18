/**
 * Lädt die Portal-Briefings.
 * Sichtbare Werkzeuge, lokale Daten zuerst, SharePoint mit Timeout.
 * Eine fehlende Quelle blendet nur ihre Kachel aus.
 */
import { resolveSchoolToolSiteUrl } from './school-tool-sites.js';
import { buildAufgabenBriefing } from '../tools/aufgaben/aufgaben-briefing.js';
import { buildElternbriefBriefing } from '../tools/elternbrief/elternbrief-briefing.js';
import { buildFreistellungBriefing } from '../tools/freistellung-planer/freistellung-briefing.js';
import { buildSchularbeitenBriefing } from '../tools/schularbeiten-planer/schularbeiten-briefing.js';
import { buildSchulaktivitaetenBriefing } from '../tools/schulaktivitaeten-planer/schulaktivitaeten-briefing.js';
import { buildTechnikBriefing } from '../tools/technik-meldungen/technik-meldungen-briefing.js';
import { expandPortalWidgets, PORTAL_WIDGET_PENDING } from './portal-widgets.js';
import { identityLegacyView, workEntriesFromItems } from './heute-wichtig.js';

export const PORTAL_BRIEFING_TIMEOUT_MS = 8000;
const CACHE_HIT_MS = 120000;
const CACHE_MISS_MS = 20000;

/** @type {Map<string, { at: number, ttl: number, value: object|null }>} */
const cache = new Map();

export function clearPortalBriefingCache() {
    cache.clear();
}

/**
 * @param {Promise<T>} promise
 * @param {number} ms
 * @returns {Promise<T>}
 * @template T
 */
function withTimeout(promise, ms) {
    return new Promise((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('timeout')), ms);
        Promise.resolve(promise).then(
            (value) => {
                clearTimeout(timer);
                resolve(value);
            },
            (err) => {
                clearTimeout(timer);
                reject(err);
            }
        );
    });
}

/**
 * @param {string} key
 * @param {() => Promise<object|null>} producer
 */
async function cached(key, producer) {
    const hit = cache.get(key);
    if (hit && Date.now() - hit.at < hit.ttl) return hit.value;
    const value = await producer();
    cache.set(key, {
        at: Date.now(),
        ttl: value ? CACHE_HIT_MS : CACHE_MISS_MS,
        value: value || null
    });
    return value;
}

function readTenantSettings() {
    try {
        if (typeof window !== 'undefined' && typeof window.ms365TenantSettingsLoad === 'function') {
            const settings = window.ms365TenantSettingsLoad();
            return settings && typeof settings === 'object' ? settings : {};
        }
    } catch {
        /* ignore */
    }
    return {};
}

/** Identität aus dem Kontext; ohne Identität Legacy-View (Tests/Altaufrufe). */
function identityOf(ctx) {
    return ctx && ctx.identity && typeof ctx.identity === 'object' ? ctx.identity : null;
}
function viewOf(ctx) {
    const identity = identityOf(ctx);
    return identity ? identityLegacyView(identity) : ctx && ctx.view === 'schueler' ? 'schueler' : 'lehrer';
}
function emailOf(ctx) {
    const identity = identityOf(ctx);
    const fromIdentity = identity && identity.user ? identity.user.email : '';
    return String(fromIdentity || (ctx && ctx.email) || '').trim().toLowerCase();
}
function rolesOf(ctx) {
    const identity = identityOf(ctx);
    return identity && Array.isArray(identity.roles) ? identity.roles : [];
}
/** Cache-Schlüssel mit Rolle/Klassen: kein Cross-Role-Leak auf geteilten Geräten. */
function identityKey(ctx) {
    const identity = identityOf(ctx);
    if (!identity) return viewOf(ctx);
    return [
        rolesOf(ctx).join('+') || 'unbekannt',
        (identity.kvClasses || []).join('+'),
        identity.studentClass || ''
    ].join(':');
}
function permsOf(ctx, tool) {
    const identity = identityOf(ctx);
    return identity && identity.toolPermissions ? identity.toolPermissions[tool] : null;
}
/** Karte + Roh-Einträge für „Heute wichtig“/Kalender; ohne Karte nur Einträge. */
function withEntries(card, sources, ctx) {
    const entries = workEntriesFromItems(sources, identityOf(ctx));
    if (card) return { ...card, entries };
    return entries.length ? { entriesOnly: true, entries } : null;
}

/**
 * @param {object} settings
 * @param {string} email
 */
function studentKlasseCode(settings, email) {
    const em = String(email || '')
        .trim()
        .toLowerCase();
    if (!em) return '';
    const students = Array.isArray(settings && settings.students) ? settings.students : [];
    const hit = students.find((s) => String((s && s.email) || '').trim().toLowerCase() === em);
    if (!hit) return '';
    return String(hit.klasse || hit.class || hit.klasseCode || '').trim();
}

/**
 * @param {object} settings
 * @param {string} email
 */
function teacherCodeForEmail(settings, email) {
    const em = String(email || '')
        .trim()
        .toLowerCase();
    if (!em) return '';
    const teachers = Array.isArray(settings && settings.teachers) ? settings.teachers : [];
    const hit = teachers.find((t) => String((t && (t.email || t.upn)) || '').trim().toLowerCase() === em);
    return hit ? String(hit.code || '').trim() : '';
}

/**
 * @param {string} email
 * @param {object} settings
 */
async function resolveAktivitaetenRole(email, settings) {
    const { applyAktRoleFromEntra } = await import(
        '../tools/schulaktivitaeten-planer/schulaktivitaeten-planer-entra-role.js'
    );
    const { kvKlasseCodesForEmail } = await import(
        '../tools/schulaktivitaeten-planer/schulaktivitaeten-planer-state.js'
    );
    const state = {
        accountEmail: email,
        stammdaten: settings,
        role: 'lehrer',
        planerRoles: []
    };
    try {
        await applyAktRoleFromEntra(state, { preferShellDefault: true });
    } catch {
        /* Eigene Anträge bleiben über die E-Mail sichtbar. */
    }
    const roles =
        Array.isArray(state.planerRoles) && state.planerRoles.length
            ? state.planerRoles
            : [state.role || 'lehrer'];
    return {
        roles,
        kvKlassen: kvKlasseCodesForEmail(settings, email)
    };
}

async function loadTermineEvents(ctx) {
    const { loadState } = await import('../tools/termine-hub/termine-hub-store.js');
    const local = loadState().termine || [];
    try {
        const { audienceKeyFromIdentity, ensureSettingsWithSuggestions, resolveEnabledSources, SOURCE_IDS } = await import(
            '../tools/termine-hub/termine-hub-settings.js'
        );
        const { fetchEventsForSources, signedInEmail } = await import('../tools/termine-hub/termine-hub-outlook.js');
        const settings = ensureSettingsWithSuggestions();
        const identity = identityOf(ctx);
        const audience = identity ? audienceKeyFromIdentity(identity) : viewOf(ctx);
        let sources = resolveEnabledSources(settings, { audience }).filter((source) => source.visible !== false);
        if (!sources.some((source) => source.id === SOURCE_IDS.ME)) {
            sources.unshift({
                id: SOURCE_IDS.ME,
                label: 'Mein Kalender',
                kind: 'me',
                upn: '',
                visible: true
            });
        }
        const now = new Date();
        const from = new Date(now);
        from.setHours(0, 0, 0, 0);
        const to = new Date(from);
        to.setDate(to.getDate() + 14);
        to.setHours(23, 59, 59, 999);
        const res = await withTimeout(
            fetchEventsForSources(sources, from, to, { signedInEmail: signedInEmail() }),
            PORTAL_BRIEFING_TIMEOUT_MS
        );
        const live = res && Array.isArray(res.events) ? res.events : [];
        if (live.length) return live;
        if (res && Array.isArray(res.errors) && res.errors.length && local.length) {
            const allowed = new Set(sources.map((x) => x.id));
            return local.filter((t) => allowed.has(String((t && t.sourceId) || 'me')));
        }
        return live;
    } catch {
        return local.filter((t) => String((t && t.sourceId) || 'me') === 'me');
    }
}

async function loadAufgabenCard(ctx) {
    const email = emailOf(ctx);
    if (!email) return null;
    return cached('aufgaben:' + identityKey(ctx) + ':' + email, async () => {
        const { loadState } = await import('../tools/aufgaben/aufgaben-store.js');
        const localItems = loadState().aufgaben || [];
        const local = withEntries(buildAufgabenBriefing(localItems, { email }), { aufgaben: localItems }, ctx);
        try {
            const { pullAufgabenFromSharePoint } = await import('../tools/aufgaben/aufgaben-sync.js');
            const pulled = await withTimeout(
                pullAufgabenFromSharePoint({ forceDemoIfEmpty: false }),
                PORTAL_BRIEFING_TIMEOUT_MS
            );
            if (pulled && pulled.ok) {
                const items = (pulled.state && pulled.state.aufgaben) || [];
                return withEntries(buildAufgabenBriefing(items, { email }), { aufgaben: items }, ctx);
            }
            return local;
        } catch {
            return local;
        }
    });
}

async function loadAktivitaetenCard(ctx) {
    const email = emailOf(ctx);
    const view = viewOf(ctx);
    const identity = identityOf(ctx);
    if (!email) return null;
    if (identity && !(permsOf(ctx, 'schulaktivitaeten') || {}).sehen) return null;
    return cached('aktivitaeten:' + identityKey(ctx) + ':' + email, async () => {
        const siteUrl = resolveSchoolToolSiteUrl('aktivitaeten');
        if (!siteUrl) return null;
        const settings = readTenantSettings();
        try {
            const [{ resolveAktContext, loadAllAktData }, role] = await Promise.all([
                import('../tools/schulaktivitaeten-planer/schulaktivitaeten-planer-graph.js'),
                identity
                    ? Promise.resolve({
                          // Direktion entscheidet; Verwaltung Eingang ohne Genehmigung.
                          roles: rolesOf(ctx).map((r) => (r === 'direktion' ? 'admin' : r)),
                          kvKlassen: identity.kvClasses || []
                      })
                    : resolveAktivitaetenRole(email, settings)
            ]);
            const graphCtx = await withTimeout(resolveAktContext(siteUrl), PORTAL_BRIEFING_TIMEOUT_MS);
            const data = await withTimeout(loadAllAktData(graphCtx), PORTAL_BRIEFING_TIMEOUT_MS);
            const card = buildSchulaktivitaetenBriefing(data.items || [], {
                view,
                email,
                roles: role.roles,
                kvKlassen: role.kvKlassen,
                klasseCode: (identity && identity.studentClass) || studentKlasseCode(settings, email)
            });
            return withEntries(card, { schulaktivitaeten: data.items || [] }, ctx);
        } catch {
            return null;
        }
    });
}

async function loadSchularbeitenCard(ctx) {
    const email = emailOf(ctx);
    const view = viewOf(ctx);
    const identity = identityOf(ctx);
    if (!email) return null;
    if (identity && !(permsOf(ctx, 'schularbeiten') || {}).sehen) return null;
    return cached('schularbeiten:' + identityKey(ctx) + ':' + email, async () => {
        const siteUrl = resolveSchoolToolSiteUrl('schularbeiten');
        if (!siteUrl) return null;
        const settings = readTenantSettings();
        try {
            const { resolvePlanerContext, loadAllPlanerData } = await import(
                '../tools/schularbeiten-planer/schularbeiten-planer-graph.js'
            );
            const { loadSchuljahr } = await import('../tools/schularbeiten-planer/schularbeiten-planer-state.js');
            const graphCtx = await withTimeout(resolvePlanerContext(siteUrl), PORTAL_BRIEFING_TIMEOUT_MS);
            const schuljahr = loadSchuljahr();
            const data = await withTimeout(
                loadAllPlanerData(graphCtx, schuljahr ? { schuljahr } : {}),
                PORTAL_BRIEFING_TIMEOUT_MS
            );
            const card = buildSchularbeitenBriefing(data.items || [], {
                view,
                email,
                klasseCode: (identity && identity.studentClass) || studentKlasseCode(settings, email),
                teacherCode: teacherCodeForEmail(settings, email),
                schuljahr
            });
            return withEntries(card, { schularbeiten: data.items || [] }, ctx);
        } catch {
            return null;
        }
    });
}

async function resolveFreistellungRole(email, settings) {
    const { applyPlanerRoleFromEntra } = await import(
        '../tools/freistellung-planer/freistellung-planer-entra-role.js'
    );
    const { kvKlasseCodesForEmail } = await import(
        '../tools/schulaktivitaeten-planer/schulaktivitaeten-planer-state.js'
    );
    const state = {
        accountEmail: email,
        stammdaten: settings,
        role: 'lehrer',
        planerRoles: []
    };
    try {
        await applyPlanerRoleFromEntra(state, {});
    } catch {
        /* Eigene Anträge bleiben über die E-Mail sichtbar. */
    }
    const roles =
        Array.isArray(state.planerRoles) && state.planerRoles.length
            ? state.planerRoles
            : [state.role || 'lehrer'];
    return {
        roles,
        kvKlassen: kvKlasseCodesForEmail(settings, email)
    };
}

async function loadFreistellungCard(ctx) {
    const email = emailOf(ctx);
    const view = viewOf(ctx);
    const identity = identityOf(ctx);
    if (!email) return null;
    // Verwaltung/IT sehen keine Freistellungen (Matrix), auch nicht aggregiert.
    if (identity && !(permsOf(ctx, 'freistellungen') || {}).sehen) return null;
    return cached('freistellung:' + identityKey(ctx) + ':' + email, async () => {
        const siteUrl = resolveSchoolToolSiteUrl('freistellung');
        if (!siteUrl) return null;
        const settings = readTenantSettings();
        try {
            const [{ resolveFrContext, loadAllFreistellungen }, role] = await Promise.all([
                import('../tools/freistellung-planer/freistellung-planer-graph.js'),
                identity
                    ? Promise.resolve({ roles: rolesOf(ctx), kvKlassen: identity.kvClasses || [] })
                    : resolveFreistellungRole(email, settings)
            ]);
            const graphCtx = await withTimeout(resolveFrContext(siteUrl), PORTAL_BRIEFING_TIMEOUT_MS);
            const items = await withTimeout(loadAllFreistellungen(graphCtx), PORTAL_BRIEFING_TIMEOUT_MS);
            const card = buildFreistellungBriefing(items || [], {
                view,
                email,
                roles: role.roles,
                kvKlassen: role.kvKlassen
            });
            return withEntries(card, { freistellungen: items || [] }, ctx);
        } catch {
            return null;
        }
    });
}

async function loadTechnikCard(ctx) {
    const email = emailOf(ctx);
    if (!email) return null;
    return cached('technik:' + identityKey(ctx) + ':' + email, async () => {
        const { loadState } = await import('../tools/technik-meldungen/technik-meldungen-store.js');
        const localItems = loadState().meldungen || [];
        const local = withEntries(buildTechnikBriefing(localItems, { email }), { technik: localItems }, ctx);
        const siteUrl = resolveSchoolToolSiteUrl('technik');
        if (!siteUrl) return local;
        try {
            const { pullTechnikFromSharePoint } = await import(
                '../tools/technik-meldungen/technik-meldungen-sync.js'
            );
            const pulled = await withTimeout(
                pullTechnikFromSharePoint({ forceDemoIfEmpty: false }),
                PORTAL_BRIEFING_TIMEOUT_MS
            );
            if (pulled && pulled.ok) {
                const items = (pulled.state && pulled.state.meldungen) || [];
                return withEntries(buildTechnikBriefing(items, { email }), { technik: items }, ctx);
            }
            return local;
        } catch {
            return local;
        }
    });
}

async function loadElternbriefCard(ctx) {
    const email = emailOf(ctx);
    const identity = identityOf(ctx);
    if (!email) return null;
    // Schüler:innen: keine Lesestatus-Aggregation; eigene Klasse ohne Status
    // braucht eine eigene Quelle und wird hier nicht erfunden.
    if (identity && viewOf(ctx) === 'schueler') return null;
    if (identity && !(permsOf(ctx, 'elternbrief') || {}).sehen) return null;
    return cached('elternbrief:' + identityKey(ctx) + ':' + email, async () => {
        const { loadState } = await import('../tools/elternbrief/elternbrief-store.js');
        const localState = loadState();
        const local = withEntries(
            buildElternbriefBriefing(localState.briefe || [], localState.empfaenger || [], { email }),
            { elternbriefe: localState.briefe || [] },
            ctx
        );
        const siteUrl = resolveSchoolToolSiteUrl('elternbrief');
        if (!siteUrl) return local;
        try {
            const { pullElternbriefFromSharePoint } = await import('../tools/elternbrief/elternbrief-sync.js');
            const pulled = await withTimeout(
                pullElternbriefFromSharePoint({ forceDemoIfEmpty: false }),
                PORTAL_BRIEFING_TIMEOUT_MS
            );
            if (pulled && pulled.ok) {
                const state = pulled.state || {};
                return withEntries(
                    buildElternbriefBriefing(state.briefe || [], state.empfaenger || [], { email }),
                    { elternbriefe: state.briefe || [] },
                    ctx
                );
            }
            return local;
        } catch {
            return local;
        }
    });
}


/** Krankmeldungen nur als Eingang/Anzahl in „Heute wichtig“, keine Kachel. */
async function loadKrankmeldungEntries(ctx) {
    const identity = identityOf(ctx);
    if (!identity || !(permsOf(ctx, 'krankmeldungen') || {}).sehen) return null;
    return cached('krankmeldung:' + identityKey(ctx) + ':' + emailOf(ctx), async () => {
        const { loadState } = await import('../tools/krankmeldung/krankmeldung-store.js');
        const local = withEntries(null, { krankmeldungen: loadState().meldungen || [] }, ctx);
        try {
            const { pullKrankmeldungFromSharePoint } = await import(
                '../tools/krankmeldung/krankmeldung-sync.js'
            );
            const pulled = await withTimeout(
                pullKrankmeldungFromSharePoint({ forceDemoIfEmpty: false }),
                PORTAL_BRIEFING_TIMEOUT_MS
            );
            if (pulled && pulled.ok) {
                return withEntries(null, { krankmeldungen: (pulled.state && pulled.state.meldungen) || [] }, ctx);
            }
            return local;
        } catch {
            return local;
        }
    });
}

/** Einsammler-Fristen nur in „Heute wichtig“/Kalender, keine Kachel. */
async function loadEinsammlerEntries(ctx) {
    const identity = identityOf(ctx);
    if (!identity || !(permsOf(ctx, 'einsammler') || {}).sehen) return null;
    return cached('einsammler:' + identityKey(ctx) + ':' + emailOf(ctx), async () => {
        const { loadState } = await import('../tools/einsammler/einsammler-store.js');
        const local = withEntries(null, { einsammler: loadState().einsammler || [] }, ctx);
        try {
            const { pullEinsammlerFromSharePoint } = await import(
                '../tools/einsammler/einsammler-sync.js'
            );
            const pulled = await withTimeout(
                pullEinsammlerFromSharePoint({ forceDemoIfEmpty: false }),
                PORTAL_BRIEFING_TIMEOUT_MS
            );
            if (pulled && pulled.ok) {
                return withEntries(null, { einsammler: (pulled.state && pulled.state.einsammler) || [] }, ctx);
            }
            return local;
        } catch {
            return local;
        }
    });
}

/** Matura-Fristen aus der sRDP-Wizard-Konfiguration (keine Demo-Fristen). */
async function loadMaturaEntries(ctx) {
    const identity = identityOf(ctx);
    if (!identity || !(permsOf(ctx, 'matura') || {}).sehen) return null;
    return cached('matura:' + identityKey(ctx) + ':' + emailOf(ctx), async () => {
        try {
            const { loadWizardConfig, looksLikeDemoKlassen } = await import(
                '../tools/srdp-anmeldung/srdp-anmeldung-state.js'
            );
            const wiz = loadWizardConfig() || {};
            if (looksLikeDemoKlassen(wiz.klassen)) return null;
            return withEntries(null, {
                matura: { anmeldeFrist: wiz.anmeldeFrist, haupttermin: wiz.haupttermin, klassen: wiz.klassen }
            }, ctx);
        } catch {
            return null;
        }
    });
}

/** Elternsprechtag aus Bookings-Setup; eigene Slots aus dem Spiegel, wenn vorhanden. */
async function loadElternsprechtagEntries(ctx) {
    const identity = identityOf(ctx);
    if (!identity || !(permsOf(ctx, 'elternsprechtag') || {}).sehen) return null;
    return cached('elternsprechtag:' + identityKey(ctx) + ':' + emailOf(ctx), async () => {
        try {
            const { readSetupFromStorage } = await import(
                '../tools/elternsprechtag/elternsprechtag-logic.js'
            );
            const setup = readSetupFromStorage(typeof localStorage !== 'undefined' ? localStorage : null);
            if (!setup.eventDate) return null;
            let slots = [];
            const roles = rolesOf(ctx);
            if (setup.siteUrl && (roles.includes('lehrer') || roles.includes('kv'))) {
                try {
                    const { loadSpiegelSlots } = await import(
                        '../tools/elternsprechtag/elternsprechtag-spiegel.js'
                    );
                    const loaded = await withTimeout(
                        loadSpiegelSlots(setup.siteUrl, setup.eventDate, emailOf(ctx)),
                        PORTAL_BRIEFING_TIMEOUT_MS
                    );
                    slots = (loaded && loaded.slots) || [];
                } catch {
                    slots = [];
                }
            }
            return withEntries(null, { elternsprechtag: { ...setup, slots } }, ctx);
        } catch {
            return null;
        }
    });
}


/** Projekttage aus PW-Aktionen/PW-Angeboten; Bookings-Teilnehmer nur als Stand, nie Namen in Aggregation. */
async function loadProjekttageEntries(ctx) {
    const identity = identityOf(ctx);
    if (!identity || !(permsOf(ctx, 'projekttage') || {}).sehen) return null;
    return cached('projekttage:' + identityKey(ctx) + ':' + emailOf(ctx), async () => {
        const siteUrl = resolveSchoolToolSiteUrl('projektwochen');
        if (!siteUrl) return null;
        try {
            const { resolvePwContext, loadAllPwData } = await import(
                '../tools/projektwochen/projektwochen-graph.js'
            );
            const graphCtx = await withTimeout(resolvePwContext(siteUrl), PORTAL_BRIEFING_TIMEOUT_MS);
            const data = await withTimeout(loadAllPwData(graphCtx), PORTAL_BRIEFING_TIMEOUT_MS);
            const aktionen = data.aktionen || [];
            const angebote = data.angebote || [];
            let attendees = null;
            const businessIds = [...new Set(aktionen.map((a) => String(a.bookingsBusinessId || '').trim()).filter(Boolean))];
            if (businessIds.length) {
                try {
                    const { loadBookingsAttendees } = await import(
                        '../tools/projektwochen/projektwochen-bookings.js'
                    );
                    const students = readTenantSettings().students || [];
                    const rows = [];
                    for (const aktion of aktionen) {
                        if (!aktion.bookingsBusinessId) continue;
                        const loaded = await withTimeout(
                            loadBookingsAttendees(aktion.bookingsBusinessId, aktion, angebote, students),
                            PORTAL_BRIEFING_TIMEOUT_MS
                        );
                        rows.push(...((loaded && loaded.rows) || []));
                    }
                    attendees = rows;
                } catch {
                    attendees = null;
                }
            }
            return withEntries(null, {
                projekttage: { aktionen, angebote, attendees, students: readTenantSettings().students || [] }
            }, ctx);
        } catch {
            return null;
        }
    });
}

/**
 * @param {{ view?: string, email?: string, identity?: object, isVisible?: (id: string) => boolean }} ctx
 * @param {(cards: object[]) => void} [onUpdate]
 */
export async function loadPortalBriefings(ctx, onUpdate) {
    const c = ctx || {};
    const visible = typeof c.isVisible === 'function' ? c.isVisible : () => false;
    const view = viewOf(c);
    const identity = identityOf(c);
    /** @type {Record<string, object|object[]|string|undefined>} */
    const bag = {
        view,
        identity,
        entries: [],
        termine: undefined,
        aktivitaeten: undefined,
        freistellung: undefined,
        aufgaben: undefined,
        schularbeiten: undefined,
        technik: undefined,
        elternbrief: undefined
    };
    const emit = () => {
        if (typeof onUpdate === 'function') onUpdate(expandPortalWidgets(bag));
    };

    /** @type {Promise<void>[]} */
    const jobs = [];
    const addCardJob = (key, promise) => {
        bag[key] = PORTAL_WIDGET_PENDING;
        jobs.push(
            promise.then((card) => {
                if (card && Array.isArray(card.entries)) bag.entries.push(...card.entries);
                bag[key] = card && card.entriesOnly ? null : card;
                emit();
            })
        );
    };
    if (visible('termine-hub')) {
        bag.termine = PORTAL_WIDGET_PENDING;
        jobs.push(
            loadTermineEvents(c).then((events) => {
                bag.termine = events || [];
                emit();
            })
        );
    }
    if (visible('schulaktivitaeten-planer')) addCardJob('aktivitaeten', loadAktivitaetenCard(c));
    if (visible('freistellung-planer')) addCardJob('freistellung', loadFreistellungCard(c));
    if (visible('aufgaben')) addCardJob('aufgaben', loadAufgabenCard(c));
    if (visible('schularbeiten-planer')) addCardJob('schularbeiten', loadSchularbeitenCard(c));
    if (visible('technik-meldungen')) addCardJob('technik', loadTechnikCard(c));
    if (visible('elternbrief')) addCardJob('elternbrief', loadElternbriefCard(c));
    if (identity && visible('krankmeldung')) addCardJob('krankmeldung', loadKrankmeldungEntries(c));
    if (identity && visible('einsammler')) addCardJob('einsammler', loadEinsammlerEntries(c));
    if (identity && visible('srdp-anmeldung')) addCardJob('matura', loadMaturaEntries(c));
    if (identity && visible('elternsprechtag')) addCardJob('elternsprechtag', loadElternsprechtagEntries(c));
    if (identity && visible('projektwochen')) addCardJob('projekttage', loadProjekttageEntries(c));
    await Promise.all(jobs);
    const cards = expandPortalWidgets(bag);
    emit();
    return cards;
}

import { describe, it, expect } from 'vitest';
import {
    validateAntrag,
    normalizeStatus,
    countTeilnehmende,
    filledTermine,
    resolveInvitees,
    canTransition,
    endFromStartAndDauer,
    buildTitle,
    filterItems,
    evaluateDualPathAction,
    resolveKalenderStatusForTransition,
    normalizeKalenderStatus,
    targetStatusForAction,
    normalizeTermine,
    syncTermineFields,
    toggleTerminAt,
    serializeTermineJson
} from '../src/tools/foerderkurse-planer/foerderkurse-planer-logic.js';
import {
    MIN_TEILNEHMENDE,
    MAX_TERMINE,
    resolveMinTeilnehmende
} from '../src/tools/foerderkurse-planer/foerderkurse-planer-schema.js';

describe('foerderkurse logic', () => {
    it('normalizes status aliases', () => {
        expect(normalizeStatus('Ausstehend')).toBe('beantragt');
        expect(normalizeStatus('genehmigt')).toBe('genehmigt');
    });

    it('counts teilnehmende from emails', () => {
        const n = countTeilnehmende({
            teilnehmendeEmails: 'a@x.at;b@x.at;c@x.at;d@x.at;e@x.at;f@x.at;g@x.at;h@x.at'
        });
        expect(n).toBe(8);
        expect(n).toBe(MIN_TEILNEHMENDE);
    });

    it('resolveMinTeilnehmende ist fest 8, Override optional', () => {
        expect(resolveMinTeilnehmende()).toBe(8);
        expect(resolveMinTeilnehmende({})).toBe(8);
        expect(resolveMinTeilnehmende({ minTeilnehmende: 10 })).toBe(10);
        expect(resolveMinTeilnehmende({ minTeilnehmende: 0 })).toBe(8);
    });

    it('validateAntrag respektiert minTeilnehmende-Override', () => {
        const emails = Array.from({ length: 8 }, (_, i) => `s${i}@schule.at`).join(';');
        const draft = {
            fach: 'BWL',
            klasse: '5AK',
            fachlehrerEmail: 'fl@schule.at',
            antragstellerEmail: 's@schule.at',
            teilnehmendeEmails: emails
        };
        expect(validateAntrag(draft, { forSubmit: true }).ok).toBe(true);
        const strict = validateAntrag(draft, { forSubmit: true, minTeilnehmende: 10 });
        expect(strict.ok).toBe(false);
        expect(strict.errors.some((e) => /Mindestens 10/.test(e))).toBe(true);
    });

    it('blocks submit under min participants', () => {
        const v = validateAntrag(
            {
                fach: 'BWL',
                klasse: '5AK',
                fachlehrerEmail: 'fl@schule.at',
                antragstellerEmail: 's@schule.at',
                teilnehmendeEmails: 'a@x.at;b@x.at'
            },
            { forSubmit: true }
        );
        expect(v.ok).toBe(false);
        expect(v.errors.some((e) => e.includes('Mindestens'))).toBe(true);
    });

    it('accepts valid submit draft', () => {
        const emails = Array.from({ length: 8 }, (_, i) => `s${i}@schule.at`).join(';');
        const v = validateAntrag(
            {
                fach: 'BWL',
                klasse: '5AK',
                fachlehrerEmail: 'fl@schule.at',
                antragstellerEmail: 's@schule.at',
                teilnehmendeEmails: emails,
                termin1Start: '2026-12-15T14:00',
                termin1Ende: '2026-12-15T14:50'
            },
            { forSubmit: true }
        );
        expect(v.ok).toBe(true);
        expect(v.anzahl).toBe(8);
    });

    it('skips empty termine', () => {
        const t = filledTermine({
            termin1Start: '2026-12-15T14:00',
            termin1Ende: '2026-12-15T14:50',
            termin2Start: '',
            termin2Ende: ''
        });
        expect(t).toHaveLength(1);
        expect(t[0].index).toBe(1);
    });

    it('normalizes 1–n termine and mirrors first 3 for PA', () => {
        const item = {
            termine: [
                { start: '2026-12-15T14:00', ende: '2026-12-15T14:50' },
                { start: '2026-12-16T14:00', ende: '2026-12-16T14:50' },
                { start: '2026-12-17T14:00', ende: '2026-12-17T14:50' },
                { start: '2026-12-18T14:00', ende: '2026-12-18T14:50' }
            ]
        };
        syncTermineFields(item);
        expect(normalizeTermine(item)).toHaveLength(4);
        expect(item.termin1Start).toBe('2026-12-15T14:00');
        expect(item.termin3Start).toBe('2026-12-17T14:00');
        expect(JSON.parse(item.termineJson)).toHaveLength(4);
        expect(MAX_TERMINE).toBeGreaterThanOrEqual(4);
    });

    it('toggles calendar slots and respects occupancy', () => {
        const item = { termine: [] };
        const added = toggleTerminAt(item, '2026-12-15T14:00', { dauerMinuten: 50 });
        expect(added.ok).toBe(true);
        expect(normalizeTermine(item)).toHaveLength(1);
        const blocked = toggleTerminAt(item, '2026-12-16T10:00', {
            dauerMinuten: 50,
            occupied: [{ start: '2026-12-16T10:00', ende: '2026-12-16T10:50' }]
        });
        expect(blocked.ok).toBe(false);
        const removed = toggleTerminAt(item, '2026-12-15T14:00', { dauerMinuten: 50 });
        expect(removed.ok).toBe(true);
        expect(removed.removed).toBe(true);
        expect(serializeTermineJson([])).toBe('[]');
    });

    it('resolves invitees without duplicates', () => {
        const inv = resolveInvitees({
            trainingslehrerEmail: 'tl@schule.at',
            fachlehrerEmail: 'fl@schule.at',
            antragstellerEmail: 'tl@schule.at',
            teilnehmendeEmails: 'a@schule.at;fl@schule.at;b@schule.at'
        });
        const emails = inv.map((x) => x.email);
        expect(new Set(emails).size).toBe(emails.length);
        expect(emails).toContain('a@schule.at');
        expect(emails).toContain('tl@schule.at');
    });

    it('allows coordinator transitions', () => {
        expect(canTransition('beantragt', 'koordinator_ok', 'koordinator')).toBe(true);
        expect(canTransition('beantragt', 'nachforderung', 'koordinator')).toBe(true);
        expect(canTransition('koordinator_ok', 'genehmigt', 'trainingslehrer')).toBe(true);
        expect(canTransition('genehmigt', 'abgesagt', 'koordinator')).toBe(true);
        expect(canTransition('beantragt', 'genehmigt', 'einreicher')).toBe(false);
        expect(canTransition('nachforderung', 'koordinator_ok', 'koordinator')).toBe(true);
    });

    it('maps detail actions to target status', () => {
        expect(targetStatusForAction('koord-ok')).toBe('koordinator_ok');
        expect(targetStatusForAction('tl-ok')).toBe('genehmigt');
        expect(targetStatusForAction('ics')).toBe('');
    });

    it('treats dual-path noop when PA already decided', () => {
        const noop = evaluateDualPathAction(
            { status: 'koordinator_ok' },
            'koord-ok',
            'koordinator'
        );
        expect(noop.ok).toBe(true);
        expect(noop.noop).toBe(true);

        const stale = evaluateDualPathAction(
            { status: 'genehmigt' },
            'koord-ok',
            'koordinator'
        );
        expect(stale.ok).toBe(false);
        expect(String(stale.message || '')).toMatch(/Approvals|Status/i);

        const fresh = evaluateDualPathAction(
            { status: 'beantragt' },
            'koord-ok',
            'koordinator'
        );
        expect(fresh.ok).toBe(true);
        expect(fresh.noop).toBeFalsy();
        expect(fresh.targetStatus).toBe('koordinator_ok');
    });

    it('keeps kalenderStatus gesendet idempotent on TL confirm', () => {
        expect(normalizeKalenderStatus('Gesendet')).toBe('gesendet');
        expect(
            resolveKalenderStatusForTransition(
                { kalenderStatus: 'gesendet' },
                'genehmigt'
            )
        ).toBe('gesendet');
        expect(
            resolveKalenderStatusForTransition({ kalenderStatus: 'offen' }, 'genehmigt')
        ).toBe('offen');
        expect(
            resolveKalenderStatusForTransition(
                { kalenderStatus: 'gesendet' },
                'abgesagt'
            )
        ).toBe('storniert');
    });

    it('computes end from dauer', () => {
        expect(endFromStartAndDauer('2026-12-15T14:00', 50)).toBe('2026-12-15T14:50');
    });

    it('builds title', () => {
        expect(buildTitle({ klasse: '5AK', fach: 'BWL' })).toBe('5AK – BWL');
    });

    it('counts teilnehmende from structured array', () => {
        const n = countTeilnehmende({
            teilnehmende: [
                { name: 'A', email: 'a@x.at' },
                { name: 'B', email: 'b@x.at' },
                { name: 'A2', email: 'a@x.at' }
            ]
        });
        expect(n).toBe(2);
    });

    it('requires catalog values when stammdaten provided', () => {
        const stam = {
            subjects: [{ code: 'BWL', name: 'BWL' }],
            classes: [{ code: '5AK', name: '5AK' }],
            teachers: [{ name: 'Mag. B', email: 'fl@schule.at' }]
        };
        const emails = Array.from({ length: 8 }, (_, i) => `s${i}@schule.at`).join(';');
        const bad = validateAntrag(
            {
                fach: 'Frei erfunden',
                klasse: '5AK',
                fachlehrerEmail: 'fl@schule.at',
                antragstellerEmail: 's@schule.at',
                teilnehmendeEmails: emails
            },
            { forSubmit: true, stammdaten: stam }
        );
        expect(bad.ok).toBe(false);
        expect(bad.errors.some((e) => /Fächerliste/i.test(e))).toBe(true);

        const ok = validateAntrag(
            {
                fach: 'BWL',
                klasse: '5AK',
                fachlehrerEmail: 'fl@schule.at',
                antragstellerEmail: 's@schule.at',
                teilnehmendeEmails: emails
            },
            { forSubmit: true, stammdaten: stam }
        );
        expect(ok.ok).toBe(true);
    });

    it('blocks step 0 when stammdaten empty', () => {
        const v = validateAntrag(
            {
                fach: 'BWL',
                klasse: '5AK',
                fachlehrerEmail: 'fl@schule.at'
            },
            {
                forSubmit: false,
                step: 0,
                requireMinTeilnehmende: false,
                stammdaten: { subjects: [], classes: [], teachers: [] }
            }
        );
        expect(v.ok).toBe(false);
        expect(v.errors.some((e) => /Stammdaten/i.test(e))).toBe(true);
    });

    it('splits mine_owned vs mine_participant scopes', () => {
        const items = [
            {
                itemId: '1',
                antragstellerEmail: 'me@schule.at',
                teilnehmendeEmails: 'a@schule.at;me@schule.at',
                status: 'beantragt',
                fach: 'BWL',
                klasse: '5AK'
            },
            {
                itemId: '2',
                antragstellerEmail: 'other@schule.at',
                teilnehmendeEmails: 'me@schule.at;b@schule.at',
                status: 'genehmigt',
                fach: 'E',
                klasse: '3BK'
            }
        ];
        const owned = filterItems(items, {}, { scope: 'mine_owned', accountEmail: 'me@schule.at' });
        const part = filterItems(items, {}, {
            scope: 'mine_participant',
            accountEmail: 'me@schule.at'
        });
        expect(owned.map((i) => i.itemId)).toEqual(['1']);
        expect(part.map((i) => i.itemId)).toEqual(['2']);
    });

    it('mine_lehrer scope keeps TL and Fachlehrer courses', () => {
        const items = [
            {
                itemId: 'tl',
                trainingslehrerEmail: 'me@schule.at',
                fachlehrerEmail: 'other@schule.at',
                status: 'genehmigt'
            },
            {
                itemId: 'fach',
                trainingslehrerEmail: 'x@schule.at',
                fachlehrerEmail: 'me@schule.at',
                status: 'beantragt'
            },
            {
                itemId: 'other',
                trainingslehrerEmail: 'a@schule.at',
                fachlehrerEmail: 'b@schule.at',
                antragstellerEmail: 'me@schule.at',
                status: 'genehmigt'
            }
        ];
        const mine = filterItems(items, {}, {
            scope: 'mine_lehrer',
            accountEmail: 'me@schule.at'
        });
        expect(mine.map((i) => i.itemId).sort()).toEqual(['fach', 'tl']);
    });
});

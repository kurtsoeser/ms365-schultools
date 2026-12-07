/*
 * Bildungsportal Stammdaten – Demo-Import mit Preview und Handoff in die Stammdaten.
 */
import { fetchBipImportBundle, probeBipConnection } from '../shared/bip-stammdaten-client.js';
import {
    bipBundleToHandoffPayload,
    buildBipSyncState,
    BIP_SYNC_SETTINGS_KEY
} from '../shared/bip-stammdaten-map.js';
import { stashWebuntisImportPayload } from '../shared/webuntis-stammdaten-import-handoff.js';

function $(id) {
    return document.getElementById(id);
}

function notify(msg, kind) {
    if (typeof window.ms365ShowToast === 'function') {
        window.ms365ShowToast(msg, { kind: kind || 'info', title: 'Bildungsportal' });
    } else if (typeof window.ms365ToastOrAlert === 'function') {
        window.ms365ToastOrAlert(msg, { kind: kind || 'info' });
    } else {
        console.info('[BIP]', msg);
    }
}

function selectedMode() {
    const el = document.querySelector('input[name="bpMode"]:checked');
    return el && el.value === 'proxy' ? 'proxy' : 'demo';
}

function orgIdValue() {
    const el = $('bpSchoolId');
    return String((el && el.value) || '900001').trim() || '900001';
}

function setStatus(text, tone) {
    const el = $('bpSyncStatus');
    if (!el) return;
    el.hidden = !text;
    el.textContent = text || '';
    el.dataset.tone = tone || 'info';
}

function renderPreview(bundle) {
    const box = $('bpPreview');
    const countsEl = $('bpPreviewCounts');
    const sampleEl = $('bpPreviewSample');
    if (!box || !countsEl || !sampleEl) return;
    const c = (bundle && bundle.counts) || {};
    countsEl.textContent =
        (c.classes || 0) +
        ' Klassen · ' +
        (c.teachers || 0) +
        ' Lehrkräfte · ' +
        (c.students || 0) +
        ' Schüler:innen' +
        (bundle && bundle.meta && bundle.meta.skippedDeleted
            ? ' · ' + bundle.meta.skippedDeleted + ' übersprungen (gelöscht/gesperrt)'
            : '');
    const lines = [];
    if (bundle && bundle.meta && bundle.meta.schoolName) {
        lines.push('Schule: ' + bundle.meta.schoolName);
    }
    (bundle.classes || []).slice(0, 5).forEach(function (cl) {
        lines.push('Klasse ' + cl.code);
    });
    (bundle.teachers || []).slice(0, 3).forEach(function (t) {
        lines.push('Lehrkraft ' + t.code + ' · ' + t.name);
    });
    (bundle.students || []).slice(0, 3).forEach(function (s) {
        lines.push('Schüler:in ' + (s.klasse || '?') + ' · ' + s.name);
    });
    sampleEl.textContent = lines.join('\n');
    box.hidden = false;
}

function persistBipSyncMeta(bundle, mode) {
    try {
        const raw = localStorage.getItem('ms365-tenant-settings-v1');
        const settings = raw ? JSON.parse(raw) : {};
        if (!settings || typeof settings !== 'object') return;
        settings.setup = settings.setup && typeof settings.setup === 'object' ? settings.setup : {};
        settings.setup[BIP_SYNC_SETTINGS_KEY] = buildBipSyncState(settings.setup[BIP_SYNC_SETTINGS_KEY], {
            orgId: orgIdValue(),
            lastTimechanged: bundle && bundle.meta ? bundle.meta.maxTimechanged : 0,
            lastSyncAt: new Date().toISOString(),
            lastMode: mode,
            lastCounts: bundle && bundle.counts ? bundle.counts : null
        });
        localStorage.setItem('ms365-tenant-settings-v1', JSON.stringify(settings));
    } catch {
        /* ignore */
    }
}

let lastBundle = null;

async function onConnect() {
    const mode = selectedMode();
    setStatus('Prüfe Verbindung …', 'info');
    try {
        const probe = await probeBipConnection({ mode: mode, orgId: orgIdValue() });
        if (!probe.ok) {
            setStatus(probe.message || 'Verbindung fehlgeschlagen', 'error');
            notify(probe.message || 'Verbindung fehlgeschlagen', 'error');
            return;
        }
        setStatus(probe.message, 'ok');
        notify(probe.message, 'success');
    } catch (e) {
        const msg = (e && e.message) || String(e);
        setStatus(msg, 'error');
        notify(msg, 'error');
    }
}

async function onSync() {
    const mode = selectedMode();
    const btn = $('bpBtnSync');
    if (btn) btn.disabled = true;
    setStatus('Lade Stammdaten (' + (mode === 'demo' ? 'Demo' : 'Proxy') + ') …', 'info');
    try {
        const bundle = await fetchBipImportBundle({ mode: mode, orgId: orgIdValue() });
        lastBundle = bundle;
        renderPreview(bundle);
        persistBipSyncMeta(bundle, mode);
        setStatus(
            'Vorschau bereit. Mit „In Stammdaten übernehmen“ gelangen Sie zur Review in den Stammdaten.',
            'ok'
        );
        notify(
            'Vorschau: ' +
                (bundle.counts.classes || 0) +
                ' Klassen, ' +
                (bundle.counts.teachers || 0) +
                ' Lehrkräfte, ' +
                (bundle.counts.students || 0) +
                ' Schüler:innen',
            'success'
        );
        const applyBtn = $('bpBtnApply');
        if (applyBtn) applyBtn.disabled = false;
    } catch (e) {
        const msg = (e && e.message) || String(e);
        setStatus(msg, 'error');
        notify(msg, 'error');
    } finally {
        if (btn) btn.disabled = false;
    }
}

function onApply() {
    if (!lastBundle) {
        notify('Bitte zuerst synchronisieren (Vorschau).', 'info');
        return;
    }
    const handoff = bipBundleToHandoffPayload(lastBundle, { skipTenantReview: false });
    stashWebuntisImportPayload(handoff, '../tools/bildungsportal-stammdaten.html');
    notify('Übergabe an Stammdaten – Review öffnet sich.', 'success');
    window.location.href = '../tenant.html#schueler';
}

function boot() {
    const school = $('bpSchoolId');
    if (school) {
        school.disabled = false;
        if (!school.value) school.value = '900001';
    }
    const note = $('bpPartnerNote');
    if (note) {
        note.disabled = false;
        if (!note.value) {
            note.value =
                'Demo-Modus nutzt Fixture-Daten. Live-BIP erst nach BMB-Freigabe über den Proxy (feste IP + Key).';
        }
    }
    const connect = $('bpBtnConnect');
    const sync = $('bpBtnSync');
    const apply = $('bpBtnApply');
    if (connect) connect.addEventListener('click', function () {
        void onConnect();
    });
    if (sync) sync.addEventListener('click', function () {
        void onSync();
    });
    if (apply) {
        apply.disabled = true;
        apply.addEventListener('click', onApply);
    }
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', boot);
} else {
    boot();
}

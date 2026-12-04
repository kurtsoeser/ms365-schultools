/**
 * Render / DOM-Helpers Förderkurse.
 */
import {
    navSectionsForRole,
    filteredItems,
    emptyForm,
    normalizeRole,
    stammdatenHealth,
    teilnehmendeFromForm
} from './foerderkurse-planer-state.js';
import {
    statusLabel,
    normalizeStatus,
    normalizeKalenderStatus,
    countTeilnehmende,
    buildTimeline,
    filledTermine,
    filterItems,
    syncTermineFields
} from './foerderkurse-planer-logic.js';
import {
    resolveMinTeilnehmende,
    STATUS_CHOICES,
    STATUS_LABELS
} from './foerderkurse-planer-schema.js';
import {
    isFkDemoRoleUiEnabled,
    fkRoleLabel,
    fkRoleSourceLabel
} from './foerderkurse-planer-entra-role.js';
import { renderFkTerminPicker } from './foerderkurse-planer-calendar.js';
import {
    normalizeSystemTab,
    renderSystemTabBar,
    systemPanelHiddenAttr
} from '../../shared/system-admin-shell.js';
import { renderToolViewNavigation } from '../../shared/tool-view-navigation.js';

function viewTitle(state) {
    const view = String((state && state.view) || '');
    if (view === 'antrag') return 'Kurs beantragen';
    if (view === 'meine') return 'Meine Anträge';
    if (view === 'meine_kurse') return 'Meine Kurse';
    if (view === 'mitwirkung') return 'Ich mache mit';
    if (view === 'liste') return 'Alle Kurse';
    if (view === 'inbox_koord') return 'Prüfung Koordination';
    if (view === 'inbox_tl') return 'Bestätigung Trainingslehrer:in';
    if (view === 'einrichtung') return 'Systemadministration';
    return 'Übersicht';
}

function viewLead(state) {
    const view = String((state && state.view) || '');
    if (view === 'antrag') return 'Antrag in vier Schritten – Stammdaten aus den Schul-Listen.';
    if (view === 'meine') return 'Anträge, die Sie selbst eingereicht haben.';
    if (view === 'meine_kurse')
        return 'Kurse, in denen Sie als Trainings- oder Fachlehrer:in eingetragen sind.';
    if (view === 'mitwirkung') return 'Kurse, in denen Sie als Teilnehmer:in eingetragen sind.';
    if (view === 'liste') return 'Gesamtliste nach Rolle und Filtern.';
    if (view === 'inbox_koord') return 'Offene Anträge für die Koordination.';
    if (view === 'inbox_tl') return 'Offene Bestätigungen für Trainingslehrer:innen.';
    if (view === 'einrichtung') return 'Site, Liste, Stammdaten und Demo.';
    return 'Förder- und Trainingskurse – Status, Anträge und Mitwirkung.';
}

function renderWorkspaceHead(state) {
    const role = normalizeRole(state.role);
    const roleLabel = fkRoleLabel(role);
    const sourceKey =
        (state.planerRoleSources && state.planerRoleSources[role]) || state.roleSource || '';
    const sourceLabel = fkRoleSourceLabel(sourceKey);
    const chipTitle = sourceLabel ? `App-Rolle · ${roleLabel} · ${sourceLabel}` : `App-Rolle · ${roleLabel}`;
    const canCreate = navSectionsForRole(role).some((sec) =>
        (sec.items || []).some((it) => it.id === 'antrag')
    );
    return `
      <header class="tool-workspace-head">
        <div class="tool-workspace-head__copy">
          <p class="tool-workspace-head__eyebrow">Förderkurse</p>
          <h2 class="tool-workspace-head__title">${esc(viewTitle(state))}</h2>
          <p class="tool-workspace-head__lead">${esc(viewLead(state))}</p>
        </div>
        <div class="tool-workspace-head__actions">
          <span class="fk-chip" title="${esc(chipTitle)}">App-Rolle · ${esc(roleLabel)}${
              sourceLabel ? ` · ${esc(sourceLabel)}` : ''
          }</span>
          <button type="button" class="fb-btn fb-btn--ghost" data-fk-action="reload" title="Aktualisieren">
            <i class="bi bi-arrow-repeat" aria-hidden="true"></i>Aktualisieren
          </button>
          ${
              canCreate && state.view !== 'antrag'
                  ? `<button type="button" class="fb-btn" data-fk-view-jump="antrag"><i class="bi bi-plus-circle" aria-hidden="true"></i>Kurs beantragen</button>`
                  : ''
          }
        </div>
      </header>`;
}

function esc(s) {
    return String(s == null ? '' : s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function chip(status) {
    const n = normalizeStatus(status);
    return `<span class="fk-chip fk-chip--${esc(n)}">${esc(statusLabel(n))}</span>`;
}

function renderNav(state) {
    return renderToolViewNavigation({
        sections: navSectionsForRole(state.role),
        activeView: state.view,
        dataViewAttribute: 'data-fk-nav',
        label: 'Förderkurse-Ansichten',
        prefix: 'fk',
        primaryActionIds: ['antrag'],
        overflowViewIds: ['meine', 'mitwirkung']
    });
}

/** Lesbare Ortszeit ohne ISO-Z und ohne rohe Offset-Reste. */
function formatTerminSlot(start, ende) {
    const fmt = (raw) => {
        const s = String(raw || '').trim();
        if (!s) return '';
        const d = new Date(s);
        if (!Number.isNaN(d.getTime())) {
            try {
                return new Intl.DateTimeFormat('de-AT', {
                    day: '2-digit',
                    month: '2-digit',
                    year: 'numeric',
                    hour: '2-digit',
                    minute: '2-digit'
                }).format(d);
            } catch {
                /* fall through */
            }
        }
        return s.replace('T', ' ').replace(/Z$/i, '').replace(/\.\d{3}/, '').slice(0, 16);
    };
    const a = fmt(start);
    if (!a) return '';
    const b = fmt(ende);
    if (!b) return a;
    const timeOnly = b.includes(',') ? b.split(',').pop().trim() : b.slice(-5);
    return a + ' – ' + timeOnly;
}

function subjectLabels(state) {
    const subs = state.stammdaten && state.stammdaten.subjects;
    if (Array.isArray(subs) && subs.length) {
        return subs.map((s) => String((s && (s.name || s.code)) || '').trim()).filter(Boolean);
    }
    return state.stammdaten.faecher || [];
}

function classLabels(state) {
    const cls = state.stammdaten && state.stammdaten.classes;
    if (Array.isArray(cls) && cls.length) {
        return cls.map((c) => String((c && (c.name || c.code)) || '').trim()).filter(Boolean);
    }
    return state.stammdaten.klassen || [];
}

function statusPillMod(status) {
    const n = normalizeStatus(status);
    if (n === 'genehmigt') return 'ok';
    if (n === 'abgelehnt' || n === 'abgesagt') return 'bad';
    if (n === 'beantragt' || n === 'nachforderung' || n === 'koordinator_ok') return 'warn';
    return '';
}

function formatTerminKurz(item) {
    const slots = filledTermine(item);
    if (!slots.length) return 'Termine offen';
    const first = formatTerminSlot(slots[0].start, slots[0].ende) || 'Termin';
    if (slots.length === 1) return first;
    return first + ' · +' + (slots.length - 1);
}

function renderFilters(state) {
    const faecher = subjectLabels(state);
    const klassen = classLabels(state);
    return `<div class="fk-filters fb-filterbar" role="search">
      <input type="search" name="q" placeholder="Suche…" value="${esc(state.filters.q || '')}" data-fk-filter aria-label="Suche">
      <select name="status" data-fk-filter aria-label="Status">
        <option value="">Status</option>
        ${STATUS_CHOICES.map((s) => `<option value="${esc(s)}" ${state.filters.status === s ? 'selected' : ''}>${esc(STATUS_LABELS[s] || s)}</option>`).join('')}
      </select>
      <select name="fach" data-fk-filter aria-label="Fach">
        <option value="">Fach</option>
        ${faecher.map((f) => `<option value="${esc(f)}" ${state.filters.fach === f ? 'selected' : ''}>${esc(f)}</option>`).join('')}
      </select>
      <select name="klasse" data-fk-filter aria-label="Klasse">
        <option value="">Klasse</option>
        ${klassen.map((k) => `<option value="${esc(k)}" ${state.filters.klasse === k ? 'selected' : ''}>${esc(k)}</option>`).join('')}
      </select>
    </div>`;
}

function renderFkRow(it) {
    const id = it.itemId || it.antragId;
    const title = it.titel || [it.klasse, it.fach].filter(Boolean).join(' – ') || 'Förderkurs';
    const meta = [
        it.klasse,
        it.fach,
        (it.anzahlTeilnehmende || countTeilnehmende(it)) + ' TN',
        it.trainingslehrerName || it.trainingslehrerEmail
            ? 'TL: ' + (it.trainingslehrerName || it.trainingslehrerEmail)
            : ''
    ]
        .filter(Boolean)
        .join(' · ');
    const mod = statusPillMod(it.status);
    return `<button type="button" class="fb-rowbtn" data-fk-open="${esc(id)}">
      <div class="fb-rowbtn__main">
        <div class="fb-rowbtn__title">${esc(title)}</div>
        <div class="fb-rowbtn__meta">${esc(meta)}</div>
      </div>
      <div class="fb-rowbtn__date">${esc(formatTerminKurz(it))}</div>
      <span class="fb-pill${mod ? ' fb-pill--' + mod : ''}">${esc(statusLabel(it.status))}</span>
    </button>`;
}

function renderQuietEmpty(message, ctaHtml) {
    return `<p class="fk-quiet-status" role="status">
      <i class="bi bi-check-circle" aria-hidden="true"></i>
      <span>${esc(message)}</span>
    </p>${ctaHtml || ''}`;
}

function renderRowList(items) {
    if (!items.length) return '';
    return `<div class="fb-rowlist">${items.map(renderFkRow).join('')}</div>`;
}

function greetCount(n, one, many) {
    if (n === 1) return `<span class="fb-num">1</span> ${one}`;
    return `<span class="fb-num">${n}</span> ${many}`;
}

function teacherOptions(state, selectedEmail) {
    const list = state.stammdaten.teachers || [];
    if (!list.length) return '<option value="">Keine Lehrerliste geladen</option>';
    return (
        '<option value="">Bitte wählen…</option>' +
        list
            .filter((t) => t.email)
            .map(
                (t) =>
                    `<option value="${esc(t.email)}" data-fk-teacher-name="${esc(t.name || '')}" ${
                        String(t.email).toLowerCase() === String(selectedEmail || '').toLowerCase()
                            ? 'selected'
                            : ''
                    }>${esc(t.name || t.email)} (${esc(t.email)})</option>`
            )
            .join('')
    );
}

function shortStammdatenError(err, health) {
    const raw = String(err || '').trim();
    const h = health || {};
    // Lehrer geladen, Fach/Klasse nicht → typisch Leserecht, nicht „Liste fehlt“
    if (
        (h.teacherCount || 0) > 0 &&
        ((h.missing || []).includes('Fächer') || (h.missing || []).includes('Klassen'))
    ) {
        return 'Lehrerliste ist lesbar, Fach/Klasse nicht. Meist fehlt Leserecht auf „Klassen“/„Fächer“ für Schüler:innen – IT: Setup Schritt 3 „Rechte nachziehen“ (setzt Stammdaten-Lesen für Antragsteller:innen).';
    }
    if (!raw) return '';
    if (/403|accessdenied|forbidden|kein Leserecht/i.test(raw)) {
        return 'Kein Leserecht auf Stammdaten-Listen. IT: Setup → Rechte nachziehen (Klassen/Fächer für Antragsteller:innen).';
    }
    if (/404|Liste .+ ist|not found|nicht gefunden|fehlt/i.test(raw)) {
        return 'Stammdaten-Listen auf dieser Site nicht gefunden oder nicht sichtbar (Rechte). IT: Setup Schritt 3 Listen prüfen + Rechte nachziehen.';
    }
    if (raw.length > 180) return raw.slice(0, 177) + '…';
    return raw;
}

function renderStammdatenBanner(state) {
    const health = stammdatenHealth(state.stammdaten);
    const live = state.stammdatenLive || {};
    if (health.ok) {
        return `<div class="fk-stamm-banner fk-stamm-banner--ok" role="status">
      <i class="bi bi-check2-circle" aria-hidden="true"></i>
      <span>Stammdaten bereit · ${health.subjectCount} Fächer · ${health.classCount} Klassen · ${health.teacherCount} Lehrer:innen${
          live.siteUrl ? ` · ${esc(live.siteUrl)}` : ''
      }</span>
    </div>`;
    }
    const softErr = shortStammdatenError(live.error, health);
    const siteHint = live.siteUrl
        ? `<p class="hint">Geprüft auf: <code>${esc(live.siteUrl)}</code></p>`
        : '';
    return `<div class="fk-stamm-banner fk-stamm-banner--warn" role="status">
      <i class="bi bi-exclamation-triangle" aria-hidden="true"></i>
      <div>
        <strong>Stammdaten fehlen: ${esc((health.missing || []).join(', ') || 'unbekannt')}</strong>
        <p class="hint">Fach, Klasse und Lehrer:innen kommen aus den Schul-Listen (SharePoint) – nicht als Freitext.
          <a href="foerderkurse-setup.html" data-ms365-open-it-setup="1">IT-Setup · Rechte nachziehen</a>
          · <button type="button" class="fk-linkish" data-fk-action="hydrate-stammdaten">Erneut laden</button>
        </p>
        ${siteHint}
        ${softErr ? `<p class="fk-stamm-banner__err">${esc(softErr)}</p>` : ''}
      </div>
    </div>`;
}

function renderTeilnehmendeChips(form) {
    const list = teilnehmendeFromForm(form);
    if (!list.length) {
        return '<p class="hint fk-tn-empty">Noch keine Teilnehmenden – Personen oder Klassen/Gruppen in Microsoft 365 suchen und übernehmen.</p>';
    }
    return `<ul class="fk-tn-list" aria-label="Ausgewählte Teilnehmende">${list
        .map(
            (p) => `<li class="fk-tn-chip">
        <span>${esc(p.name || p.email)} <span class="muted">${esc(p.email)}</span></span>
        <button type="button" class="fk-tn-remove" data-fk-tn-remove="${esc(p.email)}" aria-label="Entfernen">&times;</button>
      </li>`
        )
        .join('')}</ul>`;
}

function formatTerminSummary(form) {
    const slots = filledTermine(form);
    if (!slots.length) return 'noch keine (optional beim Antrag)';
    return slots
        .map((t, i) => {
            const label = formatTerminSlot(t.start, t.ende) || '—';
            return (i + 1) + '. ' + label;
        })
        .join('; ');
}

function renderTermineBlock(item) {
    const slots = filledTermine(item);
    if (!slots.length) {
        return `<div class="fk-termine-block" role="status">
      <h3 class="fk-termine-block__title">Termine</h3>
      <p class="hint">Noch keine Termine hinterlegt (SharePoint / App).</p>
    </div>`;
    }
    return `<div class="fk-termine-block">
      <h3 class="fk-termine-block__title">Termine (${slots.length})</h3>
      <ol class="fk-termine-list">
        ${slots
            .map(
                (t) =>
                    `<li><strong>Termin ${esc(String(t.index || ''))}</strong>
            <span>${esc(formatTerminSlot(t.start, t.ende) || '—')}</span></li>`
            )
            .join('')}
      </ol>
    </div>`;
}

function renderWizard(state) {
    const f = state.form || emptyForm();
    const step = Number(state.wizardStep) || 0;
    const n = countTeilnehmende(f);
    const minTn = resolveMinTeilnehmende();
    const countClass = n >= minTn ? 'is-ok' : 'is-bad';
    const health = stammdatenHealth(state.stammdaten);
    const steps = ['Stammdaten', 'Teilnehmende', 'Termine', 'Absenden'];
    const stepNav = `<ol class="fk-wizard__steps" aria-label="Antrags-Schritte">${steps
        .map(
            (lab, i) =>
                `<li class="fk-wizard__step${i === step ? ' is-active' : ''}${
                    i < step ? ' is-done' : ''
                }"><span class="fk-wizard__step-num">${i + 1}</span><span class="fk-wizard__step-label">${esc(
                    lab
                )}</span></li>`
        )
        .join('')}</ol>`;

    let body = '';
    if (step === 0) {
        const fachOpts = subjectLabels(state)
            .map(
                (x) =>
                    `<option value="${esc(x)}" ${f.fach === x ? 'selected' : ''}>${esc(x)}</option>`
            )
            .join('');
        const klasseOpts = classLabels(state)
            .map(
                (x) =>
                    `<option value="${esc(x)}" ${f.klasse === x ? 'selected' : ''}>${esc(x)}</option>`
            )
            .join('');
        body = `
      ${renderStammdatenBanner(state)}
      <header class="fk-wizard__head">
        <h2>Stammdaten</h2>
        <p>Fach, Klasse und Lehrkräfte aus den Schul-Listen – verbunden mit den Stammdaten.</p>
      </header>
      <div class="fk-form-grid">
        <div class="fk-field">
          <label for="fkFach">Fach *</label>
          <select id="fkFach" class="fk-control" name="fach" required ${health.subjectCount ? '' : 'disabled'}>
            <option value="">Bitte aus Fächerliste wählen…</option>
            ${fachOpts}
          </select>
        </div>
        <div class="fk-field">
          <label for="fkKlasse">Klasse *</label>
          <select id="fkKlasse" class="fk-control" name="klasse" required ${health.classCount ? '' : 'disabled'}>
            <option value="">Bitte aus Klassenliste wählen…</option>
            ${klasseOpts}
          </select>
        </div>
        <div class="fk-field fk-field--wide">
          <label for="fkFachlehrer">Fachlehrer:in *</label>
          <select id="fkFachlehrer" class="fk-control" name="fachlehrerEmail" data-fk-teacher-select="fachlehrer" required ${
              health.teacherCount ? '' : 'disabled'
          }>
            ${teacherOptions(state, f.fachlehrerEmail)}
          </select>
          <input type="hidden" name="fachlehrerName" value="${esc(f.fachlehrerName)}">
        </div>
        <div class="fk-field fk-field--wide">
          <label for="fkTrainingslehrer">Trainingslehrer:in <span class="fk-optional">(optional)</span></label>
          <select id="fkTrainingslehrer" class="fk-control" name="trainingslehrerEmail" data-fk-teacher-select="trainingslehrer" ${
              health.teacherCount ? '' : 'disabled'
          }>
            ${teacherOptions(state, f.trainingslehrerEmail)}
          </select>
          <input type="hidden" name="trainingslehrerName" value="${esc(f.trainingslehrerName)}">
          <p class="fk-field-hint">Kann die Koordination später setzen.</p>
        </div>
        <div class="fk-field fk-field--wide">
          <label for="fkBemerkungen">Bemerkungen</label>
          <textarea id="fkBemerkungen" class="fk-control" name="bemerkungen" rows="3" placeholder="Stoff, SA-Termin, …">${esc(f.bemerkungen)}</textarea>
        </div>
      </div>`;
    } else if (step === 1) {
        body = `
      <header class="fk-wizard__head">
        <h2>Teilnehmende</h2>
        <p>Personen oder ganze Klassen/Gruppen in Microsoft 365 suchen – Gruppen werden als einzelne Teilnehmende übernommen.</p>
      </header>
      <div class="fk-field fk-field--wide">
        <div class="fk-tn-head">
          <label>Ausgewählte Teilnehmende *</label>
          <span class="fk-count ${countClass}" data-fk-count>${n} / min. ${minTn}</span>
        </div>
        ${renderTeilnehmendeChips(f)}
        <div class="fk-actions fk-actions--inline">
          <button type="button" class="fb-btn" data-fk-tn-search><i class="bi bi-people" aria-hidden="true"></i>In Microsoft 365 suchen</button>
        </div>
        <div id="fkTnPickerHost" class="fk-tn-picker-host" hidden></div>
      </div>`;
    } else if (step === 2) {
        syncTermineFields(f, { dauerMinuten: state.defaultDauerMinuten });
        body = `
      <header class="fk-wizard__head">
        <h2>Termine</h2>
        <p>Wunschtermine per Klick im Kalender (1–n). Optional beim Antrag – vor der TL-Freigabe mind. einer nötig.</p>
      </header>
      ${renderFkTerminPicker(f, state, { prefix: 'fk-cal', requiredHint: false })}`;
    } else {
        const tn = teilnehmendeFromForm(f);
        body = `
      <header class="fk-wizard__head">
        <h2>Zusammenschau</h2>
        <p>Bitte prüfen – danach Entwurf speichern oder absenden.</p>
      </header>
      <div class="fk-summary" aria-label="Zusammenschau vor Absenden">
        <dl class="fk-summary__dl">
          <div><dt>Fach / Klasse</dt><dd><strong>${esc(f.fach || '—')}</strong> · ${esc(f.klasse || '—')}</dd></div>
          <div><dt>Fachlehrer:in</dt><dd>${esc(f.fachlehrerName || '—')} &lt;${esc(f.fachlehrerEmail || '—')}&gt;</dd></div>
          <div><dt>Trainingslehrer:in</dt><dd>${
              f.trainingslehrerEmail
                  ? esc(f.trainingslehrerName || '') + ' &lt;' + esc(f.trainingslehrerEmail) + '&gt;'
                  : 'noch offen (Koordination)'
          }</dd></div>
          <div><dt>Teilnehmende</dt><dd><span class="fk-count ${countClass}">${n}</span> / min. ${minTn}
            <ul class="fk-summary__tn">${tn
                .map((p) => `<li>${esc(p.name || p.email)} <span class="muted">${esc(p.email)}</span></li>`)
                .join('')}</ul>
          </dd></div>
          <div><dt>Termine</dt><dd>${esc(formatTerminSummary(f))}</dd></div>
          <div><dt>Bemerkungen</dt><dd>${esc(f.bemerkungen || '—')}</dd></div>
        </dl>
        <p class="fk-summary__next">Weiterer Weg: Approvals in Teams/Mail (oder Freigabe hier in der App) → Trainingslehrer:in → Kalender. Überblick immer in dieser App.</p>
      </div>`;
    }

    return `<form class="fk-wizard fk-panel fk-panel--calm" data-fk-wizard>
      ${stepNav}
      ${body}
      <div class="fk-wizard__footer">
        ${step > 0 ? '<button type="button" class="fb-btn fb-btn--ghost" data-fk-wiz-prev>Zurück</button>' : '<span></span>'}
        <div class="fk-wizard__footer-primary">
          ${
              step < 3
                  ? '<button type="button" class="fb-btn" data-fk-wiz-next>Weiter</button>'
                  : '<button type="button" class="fb-btn fb-btn--ghost" data-fk-save-draft>Als Entwurf</button><button type="button" class="fb-btn" data-fk-submit>Absenden</button>'
          }
        </div>
      </div>
    </form>`;
}

function renderDrawer(state) {
    if (!state.detailId) return '';
    const item = (state.items || []).find((x) => String(x.itemId) === String(state.detailId));
    if (!item) return '';
    const role = normalizeRole(state.role);
    const st = normalizeStatus(item.status);
    const timeline = buildTimeline(item)
        .map((s) => {
            const cls = s.failed ? 'is-failed' : s.done ? 'is-done' : '';
            return `<li class="${cls}"><strong>${esc(s.label)}</strong> ${esc(s.meta || '')}</li>`;
        })
        .join('');

    let actions = '';
    if ((role === 'koordinator' || role === 'admin') && (st === 'beantragt' || st === 'nachforderung')) {
        actions += `
      <div class="fk-field"><label>Trainingslehrer:in Name</label><input data-fk-detail-field="trainingslehrerName" value="${esc(item.trainingslehrerName || '')}"></div>
      <div class="fk-field"><label>Trainingslehrer:in E-Mail *</label><input data-fk-detail-field="trainingslehrerEmail" value="${esc(item.trainingslehrerEmail || '')}"></div>
      <div class="fk-field"><label>Bemerkung Koordination</label><textarea data-fk-detail-field="bemerkungKoordinator" rows="2">${esc(item.bemerkungKoordinator || '')}</textarea></div>
      <div class="fk-field"><label>Nachforderung / Ablehnungsgrund</label><textarea data-fk-detail-field="ablehnungsgrund" rows="2">${esc(item.ablehnungsgrund || item.nachforderungsText || '')}</textarea></div>
      <div class="fk-actions">
        <button type="button" class="btn btn-primary" data-fk-action="koord-ok">Freigeben</button>
        <button type="button" class="btn" data-fk-action="nachforderung">Nachfordern</button>
        <button type="button" class="btn" data-fk-action="ablehnen">Ablehnen</button>
      </div>`;
    }
    if (
        (role === 'trainingslehrer' || role === 'koordinator' || role === 'admin') &&
        st === 'koordinator_ok'
    ) {
        syncTermineFields(item, { dauerMinuten: state.defaultDauerMinuten });
        actions += `
      <div class="fk-field fk-field--wide"><label>Finale Termine</label>
        ${renderFkTerminPicker(item, state, {
            prefix: 'fk-cal',
            requiredHint: true,
            excludeItemId: item.itemId
        })}
      </div>
      <div class="fk-field"><label>Bemerkung TL</label><textarea data-fk-detail-field="bemerkungTL" rows="2">${esc(item.bemerkungTL || '')}</textarea></div>
      <div class="fk-field"><label>Ablehnungsgrund</label><textarea data-fk-detail-field="ablehnungsgrund" rows="2">${esc(item.ablehnungsgrund || '')}</textarea></div>
      <div class="fk-actions">
        <button type="button" class="btn btn-primary" data-fk-action="tl-ok">Termine bestätigen</button>
        <button type="button" class="btn" data-fk-action="ablehnen">Ablehnen</button>
      </div>`;
    }
    if ((role === 'koordinator' || role === 'admin') && st === 'genehmigt') {
        actions += `<div class="fk-actions"><button type="button" class="btn" data-fk-action="absagen">Absagen</button></div>`;
    }
    if (st === 'genehmigt' || filledTermine(item).length) {
        actions += `<div class="fk-actions">
        <button type="button" class="btn btn-primary" data-fk-action="outlook-cal" title="Termine in Ihren Outlook-Kalender schreiben">
          <i class="bi bi-calendar-plus" aria-hidden="true"></i> In meinen Kalender
        </button>
        <button type="button" class="btn" data-fk-action="ics">ICS herunterladen</button>
      </div>`;
    }
    if ((role === 'einreicher' || role === 'admin') && (st === 'entwurf' || st === 'nachforderung')) {
        actions += `<div class="fk-actions"><button type="button" class="btn btn-primary" data-fk-action="resubmit">Erneut absenden</button></div>`;
    }

    const kal = normalizeKalenderStatus(item.kalenderStatus);
    const showDecideHint =
        !!actions &&
        (st === 'beantragt' || st === 'nachforderung' || st === 'koordinator_ok');
    const dualPath = showDecideHint
        ? `<p class="fk-dualpath" role="note">Freigabe hier in der App <strong>oder</strong> in Teams/Approvals – SharePoint gewinnt. Vor dem Speichern wird der aktuelle Status neu gelesen.</p>`
        : '';
    const kalHint =
        kal === 'gesendet'
            ? `<p class="fk-dualpath fk-dualpath--ok" role="status">Kalender bereits an Teilnehmende gesendet (Flow). „In meinen Kalender“ trägt nur bei Ihnen ein – ohne erneute Einladungen.</p>`
            : `<p class="hint">„In meinen Kalender“ schreibt die Termine in Ihren Outlook-Kalender. Offizielle Einladungen an die Gruppe laufen über den Genehmigungs-Flow.</p>`;

    return `
    <div class="fk-drawer-backdrop" data-fk-close-detail></div>
    <aside class="fk-drawer" role="dialog" aria-label="Kursdetails">
      <div class="fk-toolbar">
        <strong>${esc(item.titel || item.fach)}</strong>
        <button type="button" class="btn" data-fk-close-detail>Schließen</button>
      </div>
      ${chip(item.status)}
      ${
          kal !== 'offen'
              ? `<span class="fk-chip fk-chip--kalender">${esc(kal === 'gesendet' ? 'Kalender gesendet' : 'Kalender storniert')}</span>`
              : ''
      }
      ${dualPath}
      ${kalHint}
      <p class="fk-card__meta">${esc(item.klasse)} · ${esc(item.fach)} · ${esc(String(item.anzahlTeilnehmende || 0))} TN</p>
      ${item.bemerkungen ? `<p>${esc(item.bemerkungen)}</p>` : ''}
      <dl class="fk-detail-meta">
        <div><dt>Antragsteller:in</dt><dd>${esc(item.antragstellerName || item.antragstellerEmail || '—')}</dd></div>
        <div><dt>Koordination</dt><dd>${esc(item.genehmigtVonKoordinator || item.bemerkungKoordinator || '—')}</dd></div>
        <div><dt>Trainingslehrer:in</dt><dd>${esc(
            item.trainingslehrerName || item.trainingslehrerEmail || '—'
        )}${
            item.trainingslehrerName && item.trainingslehrerEmail
                ? ` <span class="muted">&lt;${esc(item.trainingslehrerEmail)}&gt;</span>`
                : ''
        }</dd></div>
        <div><dt>Kalender</dt><dd>${esc(
            kal === 'gesendet' ? 'gesendet' : kal === 'storniert' ? 'storniert' : 'offen'
        )}</dd></div>
      </dl>
      ${renderTermineBlock(item)}
      <ul class="fk-timeline">${timeline}</ul>
      <p class="hint">Teilnehmende:<br>${esc(item.teilnehmendeText || item.teilnehmendeEmails || '—')}</p>
      ${actions}
    </aside>`;
}

function renderSetup(state) {
    const tab = normalizeSystemTab(state.systemTab, ['site', 'wartung', 'danger']);
    const noSite = !String(state.siteUrl || '').trim();
    const liveOk = !!(state.siteUrl && state.listId && !state.localDemoOnly);
    const itemCount = (state.items || []).length;
    const health = stammdatenHealth(state.stammdaten);
    const live = state.stammdatenLive || {};
    return `<div class="ms-sys">
      ${renderSystemTabBar({
          prefix: 'fk',
          activeTab: tab,
          dataAttr: 'data-fk-sys-tab',
          ariaLabel: 'Systemadministration Förderkurse',
          tabs: [
              { id: 'site', label: '1 · Datenquelle' },
              { id: 'wartung', label: '2 · IT-Setup' },
              { id: 'danger', label: 'Danger Zone', danger: true }
          ]
      })}

      <section class="ms-sys-card" id="fkSysPanel-site" role="tabpanel"${systemPanelHiddenAttr(tab, 'site')}>
        <header class="ms-sys-card__head">
          <span class="ms-sys-card__step">1</span>
          <div>
            <h3>Datenquelle</h3>
            <p>SharePoint-Liste für Förderkurse – Verbindung in diesem Browser.</p>
          </div>
        </header>
        ${
            noSite
                ? `<div class="ms-sys-inline-warn" role="status">
          <strong>Keine SharePoint-URL in diesem Browser.</strong>
          <p class="muted" style="margin:6px 0 0">Site hier eintragen oder im IT-Setup hinterlegen.</p>
        </div>`
                : ''
        }
        <div class="ms-sys-health" role="status">
          <span class="ms-sys-status ms-sys-status--${liveOk ? 'ok' : 'warn'}"><span class="ms-sys-status__dot" aria-hidden="true"></span>${
              liveOk ? 'SharePoint verbunden' : state.localDemoOnly ? 'Demo / lokal' : 'Nicht verbunden'
          }</span>
          <span class="ms-sys-status ms-sys-status--${itemCount ? 'ok' : 'warn'}"><span class="ms-sys-status__dot" aria-hidden="true"></span>${itemCount} Kurse geladen</span>
          <span class="ms-sys-status ms-sys-status--${health.ok ? 'ok' : 'warn'}"><span class="ms-sys-status__dot" aria-hidden="true"></span>Stammdaten ${
              health.ok ? 'OK' : 'fehlen: ' + (health.missing || []).join(', ')
          }</span>
        </div>
        <div class="ms-sys-callout" role="note">
          <strong>Antrag braucht Schul-Listen</strong>
          <p class="muted" style="margin:6px 0 0">Fächer (Tenant/Stammdaten), Klassen und Lehrer:innen – keine Freitext-Doppelwelt.
            Quelle: ${esc(live.source || 'local')}${live.error ? ' · ' + esc(live.error) : ''}.</p>
          <div class="ms-sys-actions" style="margin-top:8px">
            <button type="button" class="btn ms-sys-btn-secondary" data-fk-action="hydrate-stammdaten"><i class="bi bi-arrow-repeat"></i>Stammdaten aktualisieren</button>
            <a class="btn ms-sys-btn-ghost" href="../tenant.html"><i class="bi bi-journal-bookmark"></i>Tenant / Stammdaten</a>
          </div>
        </div>
        <div class="ms-sys-field">
          <label for="fkSetupSite">SharePoint-URL</label>
          <input type="url" id="fkSetupSite" class="ms-sys-input" data-fk-setup="siteUrl" value="${esc(state.siteUrl || '')}" placeholder="https://…sharepoint.com/sites/…" spellcheck="false" autocomplete="off">
        </div>
        <div class="ms-sys-field__grid">
          <div class="ms-sys-field">
            <label for="fkSetupListName">Listentitel</label>
            <input type="text" id="fkSetupListName" class="ms-sys-input" data-fk-setup="listName" value="${esc(state.listName || 'Foerderkurse')}">
          </div>
          <div class="ms-sys-field">
            <label for="fkSetupListId">Listen-ID (optional)</label>
            <input type="text" id="fkSetupListId" class="ms-sys-input" data-fk-setup="listId" value="${esc(state.listId || '')}">
          </div>
        </div>
        <div class="ms-sys-actions">
          <button type="button" class="btn ms-sys-btn-primary" data-fk-action="save-setup"><i class="bi bi-save"></i>Speichern</button>
          <button type="button" class="btn ms-sys-btn-secondary" data-fk-action="ensure-list"><i class="bi bi-list-plus"></i>Liste anlegen / prüfen</button>
          <button type="button" class="btn ms-sys-btn-secondary" data-fk-action="reload"><i class="bi bi-plug"></i>Verbindung prüfen</button>
        </div>
        ${state.error ? `<p class="error" style="margin-top:10px">${esc(state.error)}</p>` : ''}
        ${state.softError ? `<p class="muted" style="margin-top:8px">${esc(state.softError)}</p>` : ''}
      </section>

      <section class="ms-sys-card" id="fkSysPanel-wartung" role="tabpanel"${systemPanelHiddenAttr(tab, 'wartung')}>
        <header class="ms-sys-card__head">
          <span class="ms-sys-card__step">2</span>
          <div>
            <h3>IT-Einrichtung</h3>
            <p>Vollständiger Assistent: Konten → Liste → Flow-Paket (IT-Arbeitsfläche).</p>
          </div>
        </header>
        <div class="ms-sys-callout" role="note">
          <strong>Hybrid für die Schule</strong>
          <p class="muted" style="margin:6px 0 0">Stammdaten → Gruppen &amp; Rechte (wer ausfüllt / wer die Gesamtliste sieht) → Liste → Antrag in der App → Approvals in Teams. IT-Assistent: 4 Schritte inkl. Rechte wie sRDP.</p>
        </div>
        <div class="ms-sys-actions">
          <a class="btn ms-sys-btn-primary" href="foerderkurse-setup.html" data-ms365-open-it-setup="1"><i class="bi bi-wrench"></i>Förderkurse Setup öffnen</a>
          <a class="btn ms-sys-btn-ghost" href="../tenant.html"><i class="bi bi-journal-bookmark"></i>Stammdaten</a>
          <a class="btn ms-sys-btn-ghost" href="../hilfe.html"><i class="bi bi-life-preserver"></i>Hilfe</a>
        </div>
      </section>

      <section class="ms-sys-card ms-sys-card--danger" id="fkSysPanel-danger" role="tabpanel"${systemPanelHiddenAttr(tab, 'danger')}>
        <header class="ms-sys-card__head">
          <span class="ms-sys-card__step ms-sys-card__step--danger" aria-hidden="true"><i class="bi bi-exclamation-triangle"></i></span>
          <div>
            <h3>Danger Zone</h3>
            <p>Lokale Demo-Daten – SharePoint bleibt unberührt.</p>
          </div>
        </header>
        <div class="ms-sys-actions">
          <button type="button" class="btn ms-sys-btn-secondary" data-fk-action="demo"><i class="bi bi-magic"></i>Demo laden</button>
          <button type="button" class="btn ms-sys-btn-danger" data-fk-action="demo-reset"><i class="bi bi-trash"></i>Lokale Demo zurücksetzen</button>
        </div>
      </section>
    </div>`;
}

function renderDashboard(state) {
    const role = normalizeRole(state.role);
    const email = state.accountEmail;
    const all = state.items || [];
    const scoped = filteredItems(state);

    if (role === 'koordinator' || role === 'admin') {
        const offen = all.filter((i) => {
            const s = normalizeStatus(i.status);
            return s === 'beantragt' || s === 'nachforderung';
        });
        const tl = all.filter((i) => normalizeStatus(i.status) === 'koordinator_ok');
        const genehmigt = all.filter((i) => normalizeStatus(i.status) === 'genehmigt');
        const abgelehnt = all.filter((i) => normalizeStatus(i.status) === 'abgelehnt');
        const isAdmin = role === 'admin';
        const headline = isAdmin
            ? greetCount(all.length, 'Förderkurs in der Schule.', 'Förderkurse in der Schule.')
            : offen.length
              ? greetCount(
                    offen.length,
                    'Kurs ohne Koordinations-Entscheidung.',
                    'ohne Koordinations-Entscheidung.'
                )
              : greetCount(
                    genehmigt.length,
                    'genehmigter Förderkurs im Überblick.',
                    'genehmigte Förderkurse im Überblick.'
                );
        const sub = isAdmin
            ? `Überblick für Direktion/Leitung: ${offen.length} offen, ${tl.length} bei TL, ${genehmigt.length} genehmigt, ${abgelehnt.length} abgelehnt.`
            : offen.length
              ? 'Zeile öffnet das Detail. Freigabe hier oder in Teams/Approvals – SharePoint gewinnt.'
              : 'Aktuell wartet nichts auf die Koordination. Genehmigte Kurse siehst du unten.';
        return `<section class="fk-panel fk-panel--calm">
      <h1 class="fb-greet">${headline}</h1>
      <p class="fb-sub">${esc(sub)}</p>
      ${
          offen.length
              ? `<div class="fb-sec-label">${isAdmin ? 'Offen / Nachforderung' : 'Zur Prüfung'}</div>${renderRowList(offen.slice(0, 8))}`
              : ''
      }
      ${
          tl.length
              ? `<div class="fb-sec-label">Wartet auf Trainingslehrer:in</div>${renderRowList(tl.slice(0, 6))}`
              : ''
      }
      <div class="fb-sec-label">Zuletzt genehmigt</div>
      ${
          genehmigt.length
              ? renderRowList(genehmigt.slice(0, 5))
              : renderQuietEmpty('Noch keine genehmigten Förderkurse.')
      }
      ${
          isAdmin && abgelehnt.length
              ? `<div class="fb-sec-label">Abgelehnt</div>${renderRowList(abgelehnt.slice(0, 4))}`
              : ''
      }
      <div class="fb-actions-row">
        <button type="button" class="fb-btn" data-fk-view-jump="liste">Alle Kurse</button>
        <button type="button" class="fb-btn fb-btn--ghost" data-fk-view-jump="inbox_koord">Prüfung öffnen</button>
        <button type="button" class="fb-btn fb-btn--ghost" data-fk-view-jump="antrag">Kurs beantragen</button>
      </div>
    </section>`;
    }

    if (role === 'trainingslehrer') {
        const inbox = filterItems(all, {}, {
            scope: 'inbox_tl',
            role,
            accountEmail: email,
            koordinatorEmails: state.koordinatorEmails || []
        });
        const mine = scoped;
        const headline = inbox.length
            ? greetCount(inbox.length, 'Kurs wartet auf Ihre Bestätigung.', 'warten auf Ihre Bestätigung.')
            : greetCount(mine.length, 'Kurs in Ihrer Verantwortung.', 'Kurse in Ihrer Verantwortung.');
        return `<section class="fk-panel fk-panel--calm">
      <h1 class="fb-greet">${headline}</h1>
      <p class="fb-sub">${
          inbox.length
              ? 'Termine prüfen und in der App oder über Approvals bestätigen.'
              : 'Aktuell keine offene Bestätigung.'
      }</p>
      ${
          inbox.length
              ? `<div class="fb-sec-label">Offen für Sie</div>${renderRowList(inbox)}`
              : ''
      }
      <div class="fb-sec-label">Ihre Kurse</div>
      ${
          mine.length
              ? renderRowList(mine.slice(0, 8))
              : renderQuietEmpty('Noch keine Kurse als Trainingslehrer:in.')
      }
      <div class="fb-actions-row">
        <button type="button" class="fb-btn" data-fk-view-jump="inbox_tl">Bestätigung TL</button>
        <button type="button" class="fb-btn fb-btn--ghost" data-fk-view-jump="meine_kurse">Meine Kurse</button>
      </div>
    </section>`;
    }

    // Einreicher / Schüler
    const owned = filterItems(all, {}, {
        scope: 'mine_owned',
        role,
        accountEmail: email
    });
    const participating = filterItems(all, {}, {
        scope: 'mine_participant',
        role,
        accountEmail: email
    });
    const openOwned = owned.filter((i) => {
        const s = normalizeStatus(i.status);
        return s === 'beantragt' || s === 'nachforderung' || s === 'koordinator_ok' || s === 'entwurf';
    });
    const headline = openOwned.length
        ? greetCount(openOwned.length, 'Antrag noch in Bearbeitung.', 'Anträge noch in Bearbeitung.')
        : greetCount(owned.length + participating.length, 'Kurs in Ihrem Blick.', 'Kurse in Ihrem Blick.');
    return `<section class="fk-panel fk-panel--calm">
      <h1 class="fb-greet">${headline}</h1>
      <p class="fb-sub">Eigene Anträge und Kurse, an denen Sie teilnehmen – Status auf einen Blick.</p>
      <div class="fb-sec-label">Meine Anträge</div>
      ${
          owned.length
              ? renderRowList(owned.slice(0, 6))
              : renderQuietEmpty('Noch keine eigenen Anträge.')
      }
      <div class="fb-sec-label">Ich mache mit</div>
      ${
          participating.length
              ? renderRowList(participating.slice(0, 6))
              : renderQuietEmpty('Keine Kurse, in denen Sie als Teilnehmer:in eingetragen sind.')
      }
      <div class="fb-actions-row">
        <button type="button" class="fb-btn fb-btn--ghost" data-fk-view-jump="meine">Alle meine Anträge</button>
        <button type="button" class="fb-btn fb-btn--ghost" data-fk-view-jump="mitwirkung">Mitwirkung</button>
      </div>
    </section>`;
}

function renderMeine(state) {
    const items = filteredItems(state);
    const headline = greetCount(items.length, 'eigener Antrag.', 'eigene Anträge.');
    return `<section class="fk-panel fk-panel--calm fk-panel--list">
      <h1 class="fb-greet">${headline}</h1>
      <p class="fb-sub">Anträge, die Sie selbst eingereicht haben. Zeile öffnet das Detail.</p>
      ${renderFilters(state)}
      ${
          items.length
              ? renderRowList(items)
              : renderQuietEmpty(
                    'Noch keine eigenen Anträge.',
                    `<div class="fb-actions-row"><button type="button" class="fb-btn" data-fk-view-jump="antrag">Kurs beantragen</button></div>`
                )
      }
    </section>`;
}

function renderMitwirkung(state) {
    const items = filteredItems(state);
    const headline = greetCount(items.length, 'Kurs mit Ihrer Teilnahme.', 'Kurse mit Ihrer Teilnahme.');
    return `<section class="fk-panel fk-panel--calm fk-panel--list">
      <h1 class="fb-greet">${headline}</h1>
      <p class="fb-sub">Förderkurse, in denen Ihre E-Mail bei den Teilnehmenden steht – auch wenn jemand anderes den Antrag gestellt hat.</p>
      ${renderFilters(state)}
      ${
          items.length
              ? renderRowList(items)
              : renderQuietEmpty('Aktuell keine Mitwirkung an einem Förderkurs.')
      }
    </section>`;
}

function renderMeineKurse(state) {
    const items = filteredItems(state);
    const headline = greetCount(
        items.length,
        'Kurs betrifft Sie als Lehrkraft.',
        'Kurse betreffen Sie als Lehrkraft.'
    );
    return `<section class="fk-panel fk-panel--calm fk-panel--list">
      <h1 class="fb-greet">${headline}</h1>
      <p class="fb-sub">Als Trainingslehrer:in oder Fachlehrer:in zugeordnet – Termine und Status auf einen Blick.</p>
      ${renderFilters(state)}
      ${
          items.length
              ? renderRowList(items)
              : renderQuietEmpty('Aktuell keine Kurse, in denen Sie als Lehrkraft eingetragen sind.')
      }
      <div class="fb-actions-row">
        <button type="button" class="fb-btn fb-btn--ghost" data-fk-view-jump="inbox_tl">Bestätigung TL</button>
        <button type="button" class="fb-btn fb-btn--ghost" data-fk-view-jump="mitwirkung">Ich mache mit</button>
      </div>
    </section>`;
}

function renderStatusPresets(state) {
    const active = String(state.filters.status || '');
    const presets = [
        { value: '', label: 'Alle' },
        { value: 'beantragt', label: 'Beantragt' },
        { value: 'koordinator_ok', label: 'Koordination OK' },
        { value: 'genehmigt', label: 'Genehmigt' },
        { value: 'abgelehnt', label: 'Abgelehnt' },
        { value: 'nachforderung', label: 'Nachforderung' }
    ];
    return `<div class="fk-status-presets" role="group" aria-label="Status-Schnellfilter">
      ${presets
          .map(
              (p) =>
                  `<button type="button" class="fk-status-preset${
                      active === p.value ? ' is-active' : ''
                  }" data-fk-status-preset="${esc(p.value)}">${esc(p.label)}</button>`
          )
          .join('')}
    </div>`;
}

function renderListe(state) {
    const items = filteredItems(state);
    const headline = greetCount(items.length, 'Kurs im Überblick.', 'Kurse im Überblick.');
    const all = state.items || [];
    const genehmigt = all.filter((i) => normalizeStatus(i.status) === 'genehmigt').length;
    const offen = all.filter((i) => {
        const s = normalizeStatus(i.status);
        return s === 'beantragt' || s === 'nachforderung' || s === 'koordinator_ok';
    }).length;
    const abgelehnt = all.filter((i) => normalizeStatus(i.status) === 'abgelehnt').length;
    return `<section class="fk-panel fk-panel--calm fk-panel--list">
      <h1 class="fb-greet">${headline}</h1>
      <p class="fb-sub">${genehmigt} genehmigt · ${offen} offen · ${abgelehnt} abgelehnt · Zeile öffnet das Detail.</p>
      ${renderStatusPresets(state)}
      ${renderFilters(state)}
      ${
          items.length
              ? renderRowList(items)
              : renderQuietEmpty('Keine Kurse für die aktuellen Filter.')
      }
    </section>`;
}

function renderInbox(state, kind) {
    const items = filteredItems(state);
    const isKoord = kind === 'koord';
    const headline = isKoord
        ? greetCount(items.length, 'Kurs zur Prüfung.', 'zur Prüfung.')
        : greetCount(items.length, 'Kurs zur TL-Bestätigung.', 'zur TL-Bestätigung.');
    const sub = isKoord
        ? 'Koordination: freigeben, nachfordern oder ablehnen – in der App oder über Approvals.'
        : 'Trainingslehrer:in: Termine prüfen und bestätigen.';
    return `<section class="fk-panel fk-panel--calm fk-panel--list">
      <h1 class="fb-greet">${headline}</h1>
      <p class="fb-sub">${esc(sub)}</p>
      ${
          items.length
              ? renderRowList(items)
              : renderQuietEmpty(isKoord ? 'Keine offenen Anträge für die Koordination.' : 'Keine offenen Bestätigungen.')
      }
    </section>`;
}

/**
 * @param {object} state
 * @param {HTMLElement} root
 */
export function renderApp(state, root) {
    if (!root) return;
    const role = normalizeRole(state.role);
    const demoBar = isFkDemoRoleUiEnabled()
        ? `<div class="fk-role-bar">
        <span class="hint">Demo-Rolle:</span>
        ${['einreicher', 'koordinator', 'trainingslehrer', 'admin']
            .map(
                (r) =>
                    `<button type="button" class="btn ${role === r ? 'btn-primary' : ''}" data-fk-role="${r}">${r}</button>`
            )
            .join('')}
      </div>`
        : state.roleHint
          ? `<div class="fk-role-bar"><span class="hint">${esc(state.roleHint)}</span></div>`
          : '';

    let main = '';
    if (state.view === 'antrag') main = renderWizard(state);
    else if (state.view === 'einrichtung') main = renderSetup(state);
    else if (state.view === 'dashboard') main = renderDashboard(state);
    else if (state.view === 'meine') main = renderMeine(state);
    else if (state.view === 'meine_kurse') main = renderMeineKurse(state);
    else if (state.view === 'mitwirkung') main = renderMitwirkung(state);
    else if (state.view === 'liste') main = renderListe(state);
    else if (state.view === 'inbox_koord') main = renderInbox(state, 'koord');
    else if (state.view === 'inbox_tl') main = renderInbox(state, 'tl');
    else main = renderMeine(state);

    root.innerHTML = `
    <div class="fk-shell tool-shell-single">
      <div class="fk-main">
        ${renderWorkspaceHead(state)}
        ${renderNav(state)}
        ${demoBar}
        ${
            state.loading
                ? '<p class="fk-loading-hint" role="status"><i class="bi bi-arrow-repeat" aria-hidden="true"></i> Aktualisiere…</p>'
                : ''
        }
        ${state.error && state.view !== 'einrichtung' ? `<p class="error">${esc(state.error)}</p>` : ''}
        ${main}
      </div>
    </div>
    ${renderDrawer(state)}`;
}

export function readWizardFromDom(root) {
    const form = root && root.querySelector('[data-fk-wizard]');
    if (!form) return {};
    /** Nur Felder lesen, die im aktuellen Wizard-Schritt wirklich im DOM stehen. */
    const has = (name) => !!form.querySelector(`[name="${name}"]`);
    const get = (name) => {
        const el = form.querySelector(`[name="${name}"]`);
        return el ? String(el.value || '') : '';
    };
    const teacherNameFromSelect = (selectName, hiddenName) => {
        const sel = form.querySelector(`select[name="${selectName}"]`);
        if (sel && sel.selectedOptions && sel.selectedOptions[0]) {
            const opt = sel.selectedOptions[0];
            const fromData = opt.getAttribute('data-fk-teacher-name');
            if (fromData) return String(fromData);
        }
        return get(hiddenName);
    };
    const patch = {};
    // Stammdaten-Schritt: fehlende Felder dürfen State nicht mit "" überschreiben
    if (has('fach')) patch.fach = get('fach');
    if (has('klasse')) patch.klasse = get('klasse');
    if (has('fachlehrerEmail')) {
        patch.fachlehrerEmail = get('fachlehrerEmail');
        patch.fachlehrerName = teacherNameFromSelect('fachlehrerEmail', 'fachlehrerName');
    }
    if (has('trainingslehrerEmail')) {
        patch.trainingslehrerEmail = get('trainingslehrerEmail');
        patch.trainingslehrerName = teacherNameFromSelect(
            'trainingslehrerEmail',
            'trainingslehrerName'
        );
    }
    if (has('bemerkungen')) patch.bemerkungen = get('bemerkungen');
    // Teilnehmende bleiben im State (Chips); Textareas nur falls noch vorhanden
    if (has('teilnehmendeEmails')) {
        patch.teilnehmendeText = get('teilnehmendeText');
        patch.teilnehmendeEmails = get('teilnehmendeEmails');
    }
    return patch;
}

export function readDetailFieldsFromDom(root) {
    const out = {};
    (root.querySelectorAll('[data-fk-detail-field]') || []).forEach((el) => {
        const key = el.getAttribute('data-fk-detail-field');
        if (key) out[key] = String(el.value || '');
    });
    return out;
}

export function readFiltersFromDom(root) {
    const out = { status: '', fach: '', klasse: '', q: '' };
    (root.querySelectorAll('[data-fk-filter]') || []).forEach((el) => {
        const name = el.getAttribute('name');
        if (name && name in out) out[name] = String(el.value || '');
    });
    return out;
}

export function readSetupFromDom(root) {
    const out = {};
    (root.querySelectorAll('[data-fk-setup]') || []).forEach((el) => {
        out[el.getAttribute('data-fk-setup')] = String(el.value || '').trim();
    });
    return out;
}

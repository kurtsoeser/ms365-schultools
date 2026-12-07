/**
 * Stammdaten: E-Mail-Muster getrennt für Lehrkräfte und Schüler:innen (Presets + Bausteine).
 */
import {
    EMAIL_PATTERN_PRESETS,
    defaultEmailBuilderPattern,
    emailPatternTokenLabel,
    isBuilderPatternId,
    localPartFromEmailPatternId,
    normalizeEmailBuilderPattern,
    parseEmailPatternId,
    serializeEmailBuilderPattern
} from './person-email-pattern-logic.js';

const STORAGE_KEY = 'ms365-tenant-school-email-pattern-v1';
const STORAGE_KEY_LEGACY_TEACHERS = 'ms365-tenant-teachers-email-pattern-v1';

const ROLE_IDS = ['teachers', 'students'];

const DEFAULT_ROLE_PATTERN = Object.freeze({
    patternId: 'vorname.nachname',
    firstNameMode: 'first'
});

function normStr(v) {
    return String(v ?? '').trim();
}

/** @returns {'first'|'all'} */
function resolveFirstNameMode(raw) {
    const api = typeof window !== 'undefined' ? window.ms365PersonEmailFromName : null;
    if (api && typeof api.resolveFirstNameMode === 'function') {
        return api.resolveFirstNameMode(raw);
    }
    const s = String(raw || '').trim().toLowerCase();
    return s === 'all' || s === 'alle' ? 'all' : 'first';
}

/**
 * @param {unknown} raw
 * @returns {{ patternId: string, firstNameMode: 'first'|'all' }}
 */
function normalizeRolePattern(raw) {
    if (raw == null || raw === '') {
        return { patternId: DEFAULT_ROLE_PATTERN.patternId, firstNameMode: DEFAULT_ROLE_PATTERN.firstNameMode };
    }
    if (typeof raw === 'string') {
        const s = raw.trim();
        if (!s) return { ...DEFAULT_ROLE_PATTERN };
        try {
            const obj = JSON.parse(s);
            if (obj && typeof obj === 'object' && !Array.isArray(obj)) {
                return normalizeRolePattern(obj);
            }
        } catch {
            /* Legacy: reiner Pattern-String */
        }
        return { patternId: s, firstNameMode: 'first' };
    }
    if (typeof raw === 'object' && !Array.isArray(raw)) {
        return {
            patternId: String(raw.patternId || raw.pattern || DEFAULT_ROLE_PATTERN.patternId),
            firstNameMode: resolveFirstNameMode(raw.firstNameMode)
        };
    }
    return { ...DEFAULT_ROLE_PATTERN };
}

/**
 * Legacy v1: { patternId, firstNameMode } oder String.
 * Neu v2: { teachers: {…}, students: {…} }.
 * @returns {{ teachers: { patternId: string, firstNameMode: 'first'|'all' }, students: { patternId: string, firstNameMode: 'first'|'all' } }}
 */
function readStoredEmailPatterns() {
    let raw = '';
    try {
        raw = localStorage.getItem(STORAGE_KEY) || localStorage.getItem(STORAGE_KEY_LEGACY_TEACHERS) || '';
    } catch {
        raw = '';
    }
    if (!raw) {
        return {
            teachers: { ...DEFAULT_ROLE_PATTERN },
            students: { ...DEFAULT_ROLE_PATTERN }
        };
    }
    try {
        const obj = JSON.parse(raw);
        if (obj && typeof obj === 'object' && !Array.isArray(obj)) {
            if (obj.teachers || obj.students) {
                return {
                    teachers: normalizeRolePattern(obj.teachers || obj.patternId || obj),
                    students: normalizeRolePattern(obj.students || obj.patternId || obj)
                };
            }
            // Legacy schulweit → beide Rollen übernehmen denselben Stand
            const shared = normalizeRolePattern(obj);
            return { teachers: { ...shared }, students: { ...shared } };
        }
    } catch {
        /* Legacy-String */
    }
    const shared = normalizeRolePattern(raw);
    return { teachers: { ...shared }, students: { ...shared } };
}

/**
 * @param {'teachers'|'students'} role
 * @returns {{ patternId: string, firstNameMode: 'first'|'all' }}
 */
function readStoredEmailPatternForRole(role) {
    const all = readStoredEmailPatterns();
    const key = role === 'students' ? 'students' : 'teachers';
    return all[key];
}

/** @deprecated Alias – liefert Lehrkräfte-Muster (früher schulweit). */
function readStoredEmailPattern() {
    return readStoredEmailPatternForRole('teachers');
}

/**
 * @param {{ teachers?: object, students?: object } | string} teachersOrBundle
 * @param {object} [studentsOrMode]
 * @param {'teachers'|'students'} [roleWhenFlat]
 */
function writeStoredEmailPatterns(teachersOrBundle, studentsOrMode, roleWhenFlat) {
    const current = readStoredEmailPatterns();
    let next = {
        teachers: { ...current.teachers },
        students: { ...current.students }
    };

    if (
        teachersOrBundle &&
        typeof teachersOrBundle === 'object' &&
        !Array.isArray(teachersOrBundle) &&
        (teachersOrBundle.teachers || teachersOrBundle.students) &&
        studentsOrMode == null
    ) {
        if (teachersOrBundle.teachers) next.teachers = normalizeRolePattern(teachersOrBundle.teachers);
        if (teachersOrBundle.students) next.students = normalizeRolePattern(teachersOrBundle.students);
    } else if (roleWhenFlat === 'teachers' || roleWhenFlat === 'students') {
        next[roleWhenFlat] = normalizeRolePattern({
            patternId: teachersOrBundle,
            firstNameMode: studentsOrMode
        });
    } else {
        // Legacy: writeStoredEmailPattern(patternId, firstNameMode) → beide Rollen
        const shared = normalizeRolePattern({
            patternId: teachersOrBundle,
            firstNameMode: studentsOrMode
        });
        next = { teachers: { ...shared }, students: { ...shared } };
    }

    try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
    } catch {
        /* ignore */
    }
    return next;
}

/**
 * @param {string} patternId
 * @param {string} [firstNameMode]
 * @param {'teachers'|'students'} [role]
 */
function writeStoredEmailPattern(patternId, firstNameMode, role) {
    if (role === 'teachers' || role === 'students') {
        return writeStoredEmailPatterns(patternId, firstNameMode, role);
    }
    return writeStoredEmailPatterns(patternId, firstNameMode);
}

function getDomainSample() {
    if (typeof window.ms365GetSchoolDomainNoAt === 'function') {
        return normStr(window.ms365GetSchoolDomainNoAt()).replace(/^@+/, '');
    }
    const dom = document.getElementById('schoolEmailDomain');
    return normStr(dom && dom.value) || 'schule.de';
}

function notifyEmailPatternChanged(detail) {
    try {
        localStorage.setItem('ms365-onboarding-source-v1', 'email-pattern');
        window.dispatchEvent(
            new CustomEvent('ms365-app-local-data-changed', {
                detail: Object.assign({ source: 'onboarding-email-pattern' }, detail || {})
            })
        );
        window.dispatchEvent(
            new CustomEvent('ms365-email-pattern-changed', {
                detail: detail || {}
            })
        );
    } catch {
        /* ignore */
    }
}

function syncLegacyHiddenInputs(patterns) {
    const teachers = patterns.teachers || DEFAULT_ROLE_PATTERN;
    const students = patterns.students || DEFAULT_ROLE_PATTERN;
    const school = document.getElementById('tenantSchoolEmailPattern');
    const teachersEl = document.getElementById('tenantTeachersEmailPattern');
    const studentsEl = document.getElementById('tenantStudentsEmailPattern');
    if (school) school.value = teachers.patternId;
    if (teachersEl) teachersEl.value = teachers.patternId;
    if (studentsEl) studentsEl.value = students.patternId;
    const schoolGiven = document.getElementById('tenantSchoolEmailGivenNames');
    const teachersGiven = document.getElementById('tenantTeachersEmailGivenNames');
    const studentsGiven = document.getElementById('tenantStudentsEmailGivenNames');
    if (schoolGiven && schoolGiven.tagName === 'SELECT') {
        /* Schulprofil hat getrennte Selects – nicht überschreiben */
    } else if (schoolGiven) {
        schoolGiven.value = teachers.firstNameMode === 'all' ? 'all' : 'first';
    }
    if (teachersGiven) teachersGiven.value = teachers.firstNameMode === 'all' ? 'all' : 'first';
    if (studentsGiven) studentsGiven.value = students.firstNameMode === 'all' ? 'all' : 'first';
}

/**
 * @param {{
 *   role: 'teachers'|'students',
 *   cardId: string,
 *   patternInputId: string,
 *   givenNamesSelectId: string,
 *   builderZoneId: string,
 *   previewId?: string,
 *   modeHintId?: string,
 *   customPanelId?: string,
 *   presetLabelId?: string,
 *   samplePrefer?: 'teachers'|'students'
 * }} cfg
 */
function mountRoleEmailPatternPanel(cfg) {
    const role = cfg.role === 'students' ? 'students' : 'teachers';
    const card = document.getElementById(cfg.cardId);
    const patternInput = document.getElementById(cfg.patternInputId);
    const givenSel = document.getElementById(cfg.givenNamesSelectId);
    const zone = document.getElementById(cfg.builderZoneId);
    const previewEl = cfg.previewId ? document.getElementById(cfg.previewId) : null;
    const presetLabelEl = cfg.presetLabelId ? document.getElementById(cfg.presetLabelId) : null;
    const modeHint = cfg.modeHintId ? document.getElementById(cfg.modeHintId) : null;
    const customPanel = cfg.customPanelId ? document.getElementById(cfg.customPanelId) : null;
    if (!patternInput || !zone || !card) return null;

    let builderTokens = defaultEmailBuilderPattern();

    function firstNameMode() {
        const raw = givenSel ? String(givenSel.value || 'first') : 'first';
        return resolveFirstNameMode(raw);
    }

    function persistPatternState() {
        const all = writeStoredEmailPattern(patternInput.value, firstNameMode(), role);
        syncLegacyHiddenInputs(all);
        notifyEmailPatternChanged({ role: role, patterns: all });
        return all;
    }

    function setPatternId(id) {
        patternInput.value = String(id || 'vorname.nachname');
        persistPatternState();
        syncUiFromPatternId();
        updatePreview();
    }

    function getPatternId() {
        return String(patternInput.value || 'vorname.nachname');
    }

    function readBuilderFromDom() {
        const tokens = [];
        zone.querySelectorAll('[data-email-token-type]').forEach(function (el) {
            const type = String(el.getAttribute('data-email-token-type') || '');
            if (type === 'sep') {
                tokens.push({ type: 'sep', value: String(el.getAttribute('data-email-token-value') || '') });
            } else {
                tokens.push({ type });
            }
        });
        return normalizeEmailBuilderPattern(tokens);
    }

    function addChip(token) {
        const chip = document.createElement('span');
        chip.className = 'ts-email-pattern-chip';
        chip.setAttribute('data-email-token-type', token.type);
        if (token.type === 'sep') chip.setAttribute('data-email-token-value', String(token.value ?? ''));
        chip.draggable = true;
        const label = document.createElement('span');
        label.textContent = emailPatternTokenLabel(token);
        const x = document.createElement('button');
        x.type = 'button';
        x.className = 'ts-email-pattern-chip__remove';
        x.setAttribute('aria-label', 'Baustein entfernen');
        x.innerHTML = '<i class="bi bi-x" aria-hidden="true"></i>';
        x.addEventListener('click', function () {
            chip.remove();
            builderTokens = readBuilderFromDom();
            setPatternId(serializeEmailBuilderPattern(builderTokens));
        });
        chip.appendChild(label);
        chip.appendChild(x);
        zone.appendChild(chip);
    }

    function renderBuilder(tokens) {
        zone.replaceChildren();
        (tokens || []).forEach(addChip);
        builderTokens = normalizeEmailBuilderPattern(tokens);
    }

    function syncUiFromPatternId() {
        const id = getPatternId();
        const parsed = parseEmailPatternId(id);
        card.querySelectorAll('[data-email-preset]').forEach(function (btn) {
            const p = btn.getAttribute('data-email-preset');
            btn.classList.toggle('is-active', parsed.kind === 'preset' && parsed.id === p);
        });
        const customBtn = card.querySelector('[data-email-preset="custom"]');
        if (customBtn) customBtn.classList.toggle('is-active', parsed.kind === 'build');
        const presetText =
            parsed.kind === 'build'
                ? 'Eigene Bausteine'
                : EMAIL_PATTERN_PRESETS.find(function (x) {
                      return x.id === parsed.id;
                  })?.label || parsed.id;
        if (parsed.kind === 'build') {
            renderBuilder(parsed.tokens);
        } else if (modeHint) {
            modeHint.textContent = 'Preset: ' + presetText;
        }
        if (presetLabelEl) presetLabelEl.textContent = presetText;
        if (customPanel) customPanel.hidden = parsed.kind !== 'build';
    }

    function personFromSemicolonLine(line, codeFirst) {
        const parts = normStr(line).split(';').map(function (p) {
            return normStr(p);
        });
        if (!parts.length) return null;
        let kuerzel = '';
        let name = '';
        if (codeFirst) {
            kuerzel = parts[0] || '';
            name = parts[1] || '';
        } else {
            name = parts[1] || parts[0] || '';
        }
        const nameBits = name.split(/\s+/).filter(Boolean);
        return {
            kuerzel: kuerzel || 'MU',
            vorname: nameBits[0] || 'Max',
            nachname: nameBits.slice(1).join(' ') || 'Mustermann'
        };
    }

    function samplePerson() {
        const preferStudents = cfg.samplePrefer === 'students' || role === 'students';
        const sources = preferStudents
            ? [
                  { id: 'tenantStudentsLines', codeFirst: false },
                  { id: 'tenantTeachersLines', codeFirst: true },
                  { id: 'tenantSgaLines', codeFirst: false },
                  { id: 'tenantAdminBundleLines', codeFirst: true }
              ]
            : [
                  { id: 'tenantTeachersLines', codeFirst: true },
                  { id: 'tenantAdminBundleLines', codeFirst: true },
                  { id: 'tenantStudentsLines', codeFirst: false },
                  { id: 'tenantSgaLines', codeFirst: false }
              ];
        for (let i = 0; i < sources.length; i++) {
            const ta = document.getElementById(sources[i].id);
            if (!ta || !normStr(ta.value)) continue;
            const line = normStr(ta.value)
                .split(/\r\n|\n|\r/)
                .find(Boolean);
            const person = personFromSemicolonLine(line, sources[i].codeFirst);
            if (person) return person;
        }
        return preferStudents
            ? { kuerzel: '', vorname: 'Lisa', nachname: 'Huber' }
            : { kuerzel: 'MU', vorname: 'Max', nachname: 'Mustermann' };
    }

    function updatePreview() {
        if (!previewEl) return;
        const person = samplePerson();
        const local = localPartFromEmailPatternId(getPatternId(), {
            vorname: person.vorname,
            nachname: person.nachname,
            kuerzel: person.kuerzel,
            firstNameMode: firstNameMode()
        });
        const dom = getDomainSample();
        previewEl.textContent = local ? local + '@' + dom : '— (Muster unvollständig)';
    }

    function wireDnD() {
        let dragEl = null;
        zone.addEventListener('dragstart', function (e) {
            const t = e.target && e.target.closest ? e.target.closest('.ts-email-pattern-chip') : null;
            if (!t) return;
            dragEl = t;
            t.classList.add('is-dragging');
            e.dataTransfer.effectAllowed = 'move';
        });
        zone.addEventListener('dragend', function () {
            if (dragEl) dragEl.classList.remove('is-dragging');
            dragEl = null;
            builderTokens = readBuilderFromDom();
            setPatternId(serializeEmailBuilderPattern(builderTokens));
        });
        zone.addEventListener('dragover', function (e) {
            e.preventDefault();
            const over = e.target && e.target.closest ? e.target.closest('.ts-email-pattern-chip') : null;
            if (!dragEl || !over || over === dragEl) return;
            const rect = over.getBoundingClientRect();
            if (e.clientX > rect.left + rect.width / 2) over.after(dragEl);
            else over.before(dragEl);
        });
    }

    const stored = readStoredEmailPatternForRole(role);
    patternInput.value = stored.patternId;
    if (givenSel) givenSel.value = stored.firstNameMode === 'all' ? 'all' : 'first';

    EMAIL_PATTERN_PRESETS.forEach(function (p) {
        const btn = card.querySelector('[data-email-preset="' + p.id + '"]');
        if (!btn || btn.dataset.bound) return;
        btn.dataset.bound = '1';
        btn.addEventListener('click', function () {
            setPatternId(p.id);
        });
    });

    const customBtn = card.querySelector('[data-email-preset="custom"]');
    if (customBtn && !customBtn.dataset.bound) {
        customBtn.dataset.bound = '1';
        customBtn.addEventListener('click', function () {
            if (!isBuilderPatternId(getPatternId())) {
                setPatternId(serializeEmailBuilderPattern(builderTokens));
            } else {
                syncUiFromPatternId();
            }
        });
    }

    card.querySelectorAll('[data-email-add-token]').forEach(function (btn) {
        if (btn.dataset.bound) return;
        btn.dataset.bound = '1';
        btn.addEventListener('click', function () {
            const type = btn.getAttribute('data-email-add-token');
            const val = btn.getAttribute('data-email-sep-value');
            let token;
            if (type === 'sep') token = { type: 'sep', value: val != null ? val : '.' };
            else token = { type: type };
            builderTokens = readBuilderFromDom();
            builderTokens.push(token);
            renderBuilder(builderTokens);
            setPatternId(serializeEmailBuilderPattern(builderTokens));
        });
    });

    if (givenSel) {
        givenSel.addEventListener('change', function () {
            persistPatternState();
            updatePreview();
        });
    }

    wireDnD();
    syncUiFromPatternId();
    if (!isBuilderPatternId(getPatternId())) {
        renderBuilder(defaultEmailBuilderPattern());
    }
    updatePreview();

    return {
        role,
        setPatternId,
        getPatternId,
        updatePreview,
        firstNameMode,
        persistPatternState,
        reloadFromStorage: function () {
            const s = readStoredEmailPatternForRole(role);
            patternInput.value = s.patternId;
            if (givenSel) givenSel.value = s.firstNameMode === 'all' ? 'all' : 'first';
            syncUiFromPatternId();
            if (!isBuilderPatternId(getPatternId())) {
                renderBuilder(defaultEmailBuilderPattern());
            }
            updatePreview();
        }
    };
}

const QUICK_PRESETS = [
    'vorname.nachname',
    'nachname.vorname',
    'v.nachname',
    'vorname.n',
    'nachname.v3',
    'kuerzel',
    'kuerzel.nachname'
];

/**
 * Kompakte Muster-Auswahl in Lehrer-/Schüler-Toolbar.
 * @param {{ role: 'teachers'|'students', hostId: string, setupHash?: string }} opts
 */
function mountRoleEmailPatternQuickSelect(opts) {
    const role = opts.role === 'students' ? 'students' : 'teachers';
    const host = document.getElementById(opts.hostId);
    if (!host || host.dataset.emailPatternQuickBound) return null;
    host.dataset.emailPatternQuickBound = '1';

    const setupHash = opts.setupHash || '#email';
    const embed =
        !!opts.embed ||
        host.getAttribute('data-email-pattern-embed') === '1' ||
        host.hasAttribute('data-email-pattern-embed');

    function patternLabel(id) {
        if (isBuilderPatternId(id)) return 'Eigene Bausteine';
        const hit = EMAIL_PATTERN_PRESETS.find(function (p) {
            return p.id === id;
        });
        return hit ? hit.label : id || 'vorname.nachname';
    }

    function renderPresetButtons(panel, stored, onPick) {
        QUICK_PRESETS.forEach(function (id) {
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'ts-register-save-link';
            btn.setAttribute('role', 'menuitem');
            btn.textContent = patternLabel(id);
            if (stored.patternId === id) btn.classList.add('is-active');
            btn.addEventListener('click', function () {
                const prevId = String(stored.patternId || '');
                writeStoredEmailPattern(id, stored.firstNameMode, role);
                const all = readStoredEmailPatterns();
                syncLegacyHiddenInputs(all);
                notifyEmailPatternChanged({
                    role: role,
                    patterns: all,
                    source: 'quick-select',
                    previousPatternId: prevId,
                    patternId: id
                });
                if (typeof onPick === 'function') onPick();
                render();
                window.dispatchEvent(
                    new CustomEvent('ms365-email-pattern-ui-refresh', { detail: { role: role } })
                );
            });
            panel.appendChild(btn);
        });

        const customNote = document.createElement('p');
        customNote.className = 'ts-list-import-drop__hint';
        customNote.innerHTML =
            'Feinabstimmung und Bausteine im <a href="tenant.html' +
            setupHash +
            '">Schulprofil → E-Mail-Muster</a>.';
        panel.appendChild(customNote);
    }

    function render() {
        const stored = readStoredEmailPatternForRole(role);
        const label = patternLabel(stored.patternId);
        host.replaceChildren();
        host.classList.add('ts-email-pattern-quick');

        if (embed) {
            host.classList.add('ts-email-pattern-quick--embed');
            const current = document.createElement('p');
            current.className = 'ts-email-pattern-quick__current';
            current.innerHTML = 'Aktuell: <strong></strong>';
            const strong = current.querySelector('strong');
            if (strong) strong.textContent = label;
            host.appendChild(current);
            renderPresetButtons(host, stored, function () {
                const menu = host.closest('details.ts-act-menu');
                if (menu) menu.open = false;
            });
            return;
        }

        const details = document.createElement('details');
        details.className = 'ts-list-import-drop ts-email-pattern-quick__drop';
        const summary = document.createElement('summary');
        summary.className = 'btn fb-btn fb-btn--ghost ts-register-save-drop__trigger';
        summary.title =
            role === 'students'
                ? 'E-Mail-Muster für Schüler:innen (Importe & Vorschläge)'
                : 'E-Mail-Muster für Lehrkräfte (Importe & Vorschläge)';
        summary.innerHTML =
            '<i class="bi bi-envelope-at" aria-hidden="true"></i> Muster: <strong class="ts-email-pattern-quick__label"></strong><i class="bi bi-chevron-down ts-register-save-drop__chev" aria-hidden="true"></i>';
        const labelEl = summary.querySelector('.ts-email-pattern-quick__label');
        if (labelEl) labelEl.textContent = label;

        const panel = document.createElement('div');
        panel.className = 'ts-list-import-drop__panel';
        panel.setAttribute('role', 'menu');

        const title = document.createElement('p');
        title.className = 'ts-group-pop__title';
        title.textContent = role === 'students' ? 'Muster Schüler:innen' : 'Muster Lehrkräfte';
        panel.appendChild(title);

        renderPresetButtons(panel, stored, function () {
            details.open = false;
        });

        details.appendChild(summary);
        details.appendChild(panel);
        host.appendChild(details);
    }

    render();
    window.addEventListener('ms365-email-pattern-changed', function () {
        render();
    });
    return { refresh: render, role: role };
}

/**
 * @param {object} [opts] Legacy-Opts werden ignoriert; UI kommt aus tenant.html (zwei Rollen-Panels).
 */
export function mountTenantSchoolEmailPatternUi(opts) {
    void opts;
    const teachers = mountRoleEmailPatternPanel({
        role: 'teachers',
        cardId: 'tenantTeachersEmailPatternCard',
        patternInputId: 'tenantTeachersEmailPattern',
        givenNamesSelectId: 'tenantTeachersEmailGivenNames',
        builderZoneId: 'tenantTeachersEmailPatternBuilder',
        previewId: 'tenantTeachersEmailPatternPreview',
        modeHintId: 'tenantTeachersEmailPatternModeHint',
        customPanelId: 'tenantTeachersEmailPatternCustom',
        presetLabelId: 'tenantTeachersEmailPatternPresetLabel',
        samplePrefer: 'teachers'
    });
    const students = mountRoleEmailPatternPanel({
        role: 'students',
        cardId: 'tenantStudentsEmailPatternCard',
        patternInputId: 'tenantStudentsEmailPattern',
        givenNamesSelectId: 'tenantStudentsEmailGivenNames',
        builderZoneId: 'tenantStudentsEmailPatternBuilder',
        previewId: 'tenantStudentsEmailPatternPreview',
        modeHintId: 'tenantStudentsEmailPatternModeHint',
        customPanelId: 'tenantStudentsEmailPatternCustom',
        presetLabelId: 'tenantStudentsEmailPatternPresetLabel',
        samplePrefer: 'students'
    });

    // Fallback: alte einteilige Karte (falls Markup noch nicht migriert)
    if (!teachers && !students) {
        return mountRoleEmailPatternPanel({
            role: 'teachers',
            cardId: 'tenantSchoolEmailPatternCard',
            patternInputId: 'tenantSchoolEmailPattern',
            givenNamesSelectId: 'tenantSchoolEmailGivenNames',
            builderZoneId: 'tenantSchoolEmailPatternBuilder',
            previewId: 'tenantSchoolEmailPatternPreview',
            modeHintId: 'tenantSchoolEmailPatternModeHint',
            customPanelId: 'tenantSchoolEmailPatternCustom',
            presetLabelId: 'tenantSchoolEmailPatternPresetLabel',
            samplePrefer: 'teachers'
        });
    }

    const all = readStoredEmailPatterns();
    syncLegacyHiddenInputs(all);

    ['tenantTeachersLines', 'tenantStudentsLines', 'tenantAdminBundleLines', 'tenantSgaLines'].forEach(function (id) {
        const ta = document.getElementById(id);
        if (!ta) return;
        ta.addEventListener('input', function () {
            if (teachers) teachers.updatePreview();
            if (students) students.updatePreview();
        });
    });
    const domInput = document.getElementById('schoolEmailDomain');
    if (domInput) {
        domInput.addEventListener('input', function () {
            if (teachers) teachers.updatePreview();
            if (students) students.updatePreview();
        });
    }

    window.addEventListener('ms365-email-pattern-ui-refresh', function (ev) {
        const r = ev && ev.detail && ev.detail.role;
        if ((!r || r === 'teachers') && teachers) teachers.reloadFromStorage();
        if ((!r || r === 'students') && students) students.reloadFromStorage();
    });

    mountRoleEmailPatternQuickSelect({
        role: 'teachers',
        hostId: 'tenantTeachersEmailPatternQuick',
        setupHash: '#email'
    });
    mountRoleEmailPatternQuickSelect({
        role: 'students',
        hostId: 'tenantStudentsEmailPatternQuick',
        setupHash: '#email'
    });

    return { teachers, students, updatePreview: function () {
        if (teachers) teachers.updatePreview();
        if (students) students.updatePreview();
    } };
}

export {
    STORAGE_KEY as SCHOOL_EMAIL_PATTERN_STORAGE_KEY,
    ROLE_IDS as SCHOOL_EMAIL_PATTERN_ROLES,
    readStoredEmailPatterns,
    readStoredEmailPatternForRole,
    readStoredEmailPattern,
    writeStoredEmailPatterns,
    writeStoredEmailPattern,
    resolveFirstNameMode as resolveEmailPatternFirstNameMode,
    mountRoleEmailPatternQuickSelect,
    normalizeRolePattern
};

/** @deprecated Alias – bitte mountTenantSchoolEmailPatternUi verwenden */
export function mountTenantTeacherEmailPatternUi(opts) {
    return mountTenantSchoolEmailPatternUi(opts);
}

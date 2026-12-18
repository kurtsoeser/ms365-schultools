/**
 * Kompakter Rollen-Button im Header („IT ▾“): zeigt die erkannte Rolle,
 * das Sheet erklärt Rolle + Quelle („Warum sehe ich das?“).
 */
import { identityDiagnosis, resolveIdentity } from './identity-resolver.js';

function esc(s) {
    return String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

export function identityChipLabel(identity) {
    const diag = identityDiagnosis(identity);
    if (!diag.loggedIn) return 'Anmelden';
    if (!diag.roles.length) return 'Rolle?';
    return diag.roles[0].label;
}

export function identitySheetHtml(identity) {
    const diag = identityDiagnosis(identity);
    if (!diag.loggedIn) {
        return '<p>Sie sind nicht angemeldet. Nach der Anmeldung mit dem ' +
            'Microsoft-365-Konto erkennt die App Ihre Rolle automatisch.</p>';
    }
    const rows = diag.roles.length
        ? diag.roles
              .map(
                  (r) =>
                      '<li><strong>' + esc(r.label) + '</strong>' +
                      (r.sources.length ? '<br><span>' + esc(r.sources.join(', ')) + '</span>' : '') +
                      '</li>'
              )
              .join('')
        : '<li>Noch keine Rolle erkannt. IT wird als Globaler Administrator, ' +
          'eingetragener IT-Kontakt, Betreiber oder über die IT-Gruppe erkannt.</li>';
    return (
        '<p>Angemeldet als <strong>' + esc(diag.email || 'Microsoft-365-Konto') + '</strong></p>' +
        '<p>Erkannte Rolle(n) und Quelle:</p><ul>' + rows + '</ul>' +
        '<p>Sie sehen nur die Werkzeuge und Einträge Ihrer Rolle.</p>'
    );
}

export function bootHeaderIdentityChip() {
    if (typeof document === 'undefined') return false;
    const actions = document.getElementById('adminAppTopActions');
    if (!actions || document.getElementById('ms365HeaderIdentityChip')) return false;
    const wrap = document.createElement('div');
    wrap.className = 'ms365-header-identity';
    wrap.innerHTML =
        '<button type="button" id="ms365HeaderIdentityChip" class="ms365-header-identity__btn" ' +
        'aria-haspopup="true" aria-expanded="false" title="Meine Rolle und Quelle">' +
        '<span data-identity-label>Rolle?</span><span aria-hidden="true">▾</span></button>' +
        '<div class="ms365-header-identity__sheet" hidden role="dialog" ' +
        'aria-label="Meine Rolle und Quelle"></div>';
    const auth = document.getElementById('ms365AuthWidget');
    if (auth && auth.parentElement === actions) actions.insertBefore(wrap, auth);
    else actions.appendChild(wrap);
    const btn = wrap.querySelector('button');
    const sheet = wrap.querySelector('.ms365-header-identity__sheet');
    let identity = null;
    function render() {
        btn.querySelector('[data-identity-label]').textContent = identityChipLabel(identity);
        sheet.innerHTML = identitySheetHtml(identity);
    }
    btn.addEventListener('click', () => {
        const open = sheet.hidden;
        sheet.hidden = !open;
        btn.setAttribute('aria-expanded', open ? 'true' : 'false');
        if (open) resolveIdentity().then((id) => { identity = id; render(); }).catch(() => {});
    });
    document.addEventListener('click', (ev) => {
        if (!wrap.contains(ev.target)) {
            sheet.hidden = true;
            btn.setAttribute('aria-expanded', 'false');
        }
    });
    window.addEventListener('ms365-identity-updated', (ev) => {
        identity = ev && ev.detail ? ev.detail.identity : identity;
        render();
    });
    resolveIdentity().then((id) => { identity = id; render(); }).catch(() => render());
    render();
    return true;
}

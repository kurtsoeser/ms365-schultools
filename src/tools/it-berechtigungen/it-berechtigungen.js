/**
 * Lesende Übersicht der Schul-App-Berechtigungen in diesem Browser.
 * Mobil Karten statt Tabelle: kein horizontaler Overflow, Klartext statt
 * Roh-Schlüsseln (list/flow/email), Details einklappbar.
 */
import { readAppRoleInventory } from '../../shared/app-role-inventory.js';
import { announceAppRole } from '../../shared/app-role-chrome.js';
import {
    clearIdentityCache,
    identityDiagnosis,
    resolveIdentity
} from '../../shared/identity-resolver.js';
import { mountToolSettings } from '../../shared/tool-settings.js';

function esc(value) {
    return String(value || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

export function renderAppCardsHtml(apps) {
    return (apps || [])
        .map((app) => {
            const lines = app.lines || [];
            const preview = lines.slice(0, 3);
            const rest = lines.slice(3);
            const body = lines.length
                ? '<ul class="it-perm-card__lines">' +
                  preview.map((line) => `<li>${esc(line)}</li>`).join('') +
                  '</ul>' +
                  (rest.length
                      ? '<details class="it-perm-card__details"><summary>Alle Angaben (' +
                        lines.length +
                        ')</summary><ul class="it-perm-card__lines">' +
                        rest.map((line) => `<li>${esc(line)}</li>`).join('') +
                        '</ul></details>'
                      : '')
                : '<p class="muted">Noch nichts in diesem Browser eingerichtet.</p>';
            const note = app.note ? `<p class="muted">${esc(app.note)}</p>` : '';
            return `<article class="it-perm-card">
                <header class="it-perm-card__head">
                    <div>
                        <span class="it-perm-card__family">${esc(app.family)}</span>
                        <h3><a href="${esc(app.href)}">${esc(app.title)}</a></h3>
                    </div>
                    <span class="it-perm-card__status">${lines.length ? 'Eingerichtet' : 'Offen'}</span>
                </header>
                ${body}${note}
            </article>`;
        })
        .join('');
}

function render() {
    const root = document.getElementById('itPermApp');
    if (!root) return;
    const data = readAppRoleInventory(localStorage);
    const principals = data.principals.length
        ? data.principals.map((line) => `<li>${esc(line)}</li>`).join('')
        : '<li>In diesem Browser sind noch keine Sammelgruppen gespeichert.</li>';
    root.innerHTML = `
        <section class="fr-panel" style="margin-bottom:1rem">
            <h2>Schul-Prinzipale</h2>
            <p>Lehrkräfte- und Schüler-Sammelgruppe aus der lokalen Einrichtung. Schulleitung und Verwaltung stehen bei den Apps, sobald sie dort gesetzt sind.</p>
            <ul>${principals}</ul>
        </section>
        <section class="fr-panel">
            <h2>Schul-Apps</h2>
            <p>Das ist die Einrichtung, nicht die gerade berechnete App-Rolle. Ihre erkannte Rolle steht oben bei den Tool-Einstellungen.</p>
            <div class="it-perm-cards">${renderAppCardsHtml(data.apps)}</div>
        </section>`;
    let email = '';
    try {
        if (typeof window.ms365AuthGetAccountInfo === 'function') {
            const account = window.ms365AuthGetAccountInfo();
            email = String((account && (account.username || account.upn)) || '');
        }
    } catch {
        /* ignore */
    }
    announceAppRole({ appId: 'it-berechtigungen', role: 'it', source: 'school-it', email });
}

async function renderToolSettings() {
    const root = document.getElementById('itToolSettings');
    if (!root) return;
    const identity = await resolveIdentity().catch(() => null);
    const diag = identityDiagnosis(identity);
    const roleLine = diag.roles.length
        ? diag.roles
              .map((r) => r.label + (r.sources.length ? ' (' + r.sources.join(', ') + ')' : ''))
              .join(' · ')
        : 'noch keine Rolle erkannt';
    root.innerHTML =
        '<p class="it-perm-identity" role="status">Erkannte Rolle: <strong>' +
        esc(roleLine) +
        '</strong></p><div data-it-tool-settings></div>';
    mountToolSettings(root.querySelector('[data-it-tool-settings]'), {
        identity,
        onSave: () => clearIdentityCache(),
        onRetry: async () => {
            clearIdentityCache();
            const next = await resolveIdentity({ force: true }).catch(() => null);
            renderToolSettings();
            return next;
        }
    });
}

if (typeof document !== 'undefined') {
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', () => {
            render();
            renderToolSettings();
        });
    } else {
        render();
        renderToolSettings();
    }
    window.addEventListener('ms365-auth-state-changed', () => {
        render();
        renderToolSettings();
    });
}

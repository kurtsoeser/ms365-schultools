/**
 * Rollenbasierte mobile Bottom-Navigation (Transfer aus der öffentlichen Demo).
 * Sichtbar nur auf schmalen Bildschirmen (CSS). Maßgeblich ist die zentrale
 * Identität (`identity-resolver.js`, Event `ms365-identity-updated`);
 * das alte Event `ms365-app-role-updated` ist nur noch Fallback, solange
 * die Identität lädt. Ohne bekannte Rolle nur neutrale Ziele – niemals
 * Entscheidungs- oder fremde Listen. Berechtigungen bleiben Aufgabe der
 * Zielseiten und des Tenants.
 */
import { resolveAppRootHref } from './app-header-chrome.js';
import { getCachedIdentity, resolveIdentity } from './identity-resolver.js';

const ITEMS = {
    start: { id: 'start', label: 'Start', file: 'index.html', icon: 'bi-house' },
    kalender: { id: 'kalender', label: 'Kalender', file: 'tools/termine-hub.html', icon: 'bi-calendar3' },
    mehr: { id: 'mehr', label: 'Mehr', file: 'index.html', icon: 'bi-grid' },
    meineFreistellung: { id: 'freistellung', label: 'Antrag', file: 'tools/freistellung-planer.html', icon: 'bi-file-earmark-text' },
    entscheidungen: { id: 'freistellung', label: 'Entscheiden', file: 'tools/freistellung-planer.html', icon: 'bi-check2-square' },
    lehrerAntrag: { id: 'lehrer-freistellung', label: 'Antrag', file: 'tools/lehrer-freistellung-planer.html', icon: 'bi-file-earmark-text' },
    matura: { id: 'srdp', label: 'Matura', file: 'tools/srdp-anmeldung.html', icon: 'bi-mortarboard' },
    aktivitaeten: { id: 'schulaktivitaeten', label: 'Aktivitäten', file: 'tools/schulaktivitaeten-planer.html', icon: 'bi-stars' },
    krankmeldung: { id: 'krankmeldung', label: 'Krankmeldung', file: 'tools/krankmeldung.html', icon: 'bi-heart-pulse' },
    einsammler: { id: 'einsammler', label: 'Eingang', file: 'tools/einsammler.html', icon: 'bi-inbox' },
    aufgaben: { id: 'aufgaben', label: 'Aufgaben', file: 'tools/aufgaben.html', icon: 'bi-list-task' },
    berechtigungen: { id: 'it-berechtigungen', label: 'Rechte', file: 'tools/it-berechtigungen.html', icon: 'bi-shield-check' }
};

/**
 * @param {string} role Rolle aus app-role-chrome (schueler, lehrer, kv,
 *   direktion, leitung, admin, it, …)
 * @returns {Array<{id:string,label:string,file:string,icon:string}>}
 */
export function mobileNavItemsForRole(role) {
    const r = String(role || '').toLowerCase();
    if (r === 'schueler' || r === 'schuelerin' || r === 'student') {
        return [ITEMS.start, ITEMS.kalender, ITEMS.meineFreistellung, ITEMS.matura, ITEMS.mehr];
    }
    if (r === 'kv') {
        return [ITEMS.start, ITEMS.kalender, ITEMS.entscheidungen, ITEMS.aktivitaeten, ITEMS.mehr];
    }
    if (r === 'lehrer' || r === 'lehrkraft') {
        // Lehrkraft ohne KV-Funktion entscheidet keine Freistellungen.
        return [ITEMS.start, ITEMS.kalender, ITEMS.lehrerAntrag, ITEMS.aktivitaeten, ITEMS.mehr];
    }
    if (r === 'direktion' || r === 'leitung') {
        return [ITEMS.start, ITEMS.kalender, ITEMS.entscheidungen, ITEMS.aufgaben, ITEMS.mehr];
    }
    if (r === 'verwaltung' || r === 'sekretariat') {
        return [ITEMS.start, ITEMS.kalender, ITEMS.krankmeldung, ITEMS.einsammler, ITEMS.mehr];
    }
    if (r === 'it') {
        return [ITEMS.start, ITEMS.kalender, ITEMS.berechtigungen, ITEMS.aufgaben, ITEMS.mehr];
    }
    return [ITEMS.start, ITEMS.kalender, ITEMS.mehr];
}

/**
 * Navigation aus der zentralen Identität (Mehrfachrollen: stärkste
 * Aufgabe gewinnt, Schüler-Sicht nur ohne Personalrolle).
 * @param {{roles?: string[], unknown?: boolean}|null} identity
 */
export function mobileNavItemsForIdentity(identity) {
    const roles = identity && Array.isArray(identity.roles) ? identity.roles : [];
    if (!roles.length || (identity && identity.unknown)) {
        return [ITEMS.start, ITEMS.kalender, ITEMS.mehr];
    }
    if (roles.includes('it')) return mobileNavItemsForRole('it');
    if (roles.includes('direktion')) return mobileNavItemsForRole('direktion');
    if (roles.includes('kv')) return mobileNavItemsForRole('kv');
    if (roles.includes('verwaltung')) return mobileNavItemsForRole('verwaltung');
    if (roles.includes('lehrer')) return mobileNavItemsForRole('lehrer');
    if (roles.includes('schueler')) return mobileNavItemsForRole('schueler');
    return [ITEMS.start, ITEMS.kalender, ITEMS.mehr];
}

function currentFile() {
    try {
        const p = String(window.location.pathname || '').replace(/\\/g, '/');
        const i = p.toLowerCase().indexOf('/tools/');
        if (i !== -1) return 'tools/' + p.slice(i + 7);
        return p.split('/').pop() || 'index.html';
    } catch {
        return 'index.html';
    }
}

export function renderAppMobileNav(roleOrIdentity) {
    if (typeof document === 'undefined' || !document.body) return false;
    let nav = document.getElementById('ms365MobileNav');
    if (!nav) {
        nav = document.createElement('nav');
        nav.id = 'ms365MobileNav';
        nav.className = 'ms365-mobile-nav';
        nav.setAttribute('aria-label', 'Hauptnavigation');
        document.body.appendChild(nav);
        document.body.classList.add('has-mobile-nav');
    }
    const here = currentFile();
    const items =
        roleOrIdentity && typeof roleOrIdentity === 'object'
            ? mobileNavItemsForIdentity(roleOrIdentity)
            : mobileNavItemsForRole(roleOrIdentity);
    nav.innerHTML = items.map(function (item) {
        const active = item.file === here && item.id !== 'mehr';
        return '<a class="ms365-mobile-nav__item' + (active ? ' is-active' : '') + '" href="' +
            resolveAppRootHref(item.file) + '" title="' + item.label + '"' + (active ? ' aria-current="page"' : '') +
            '><i class="bi ' + item.icon + '" aria-hidden="true"></i><span>' + item.label + '</span></a>';
    }).join('');
    return true;
}

export function bootAppMobileNav() {
    if (typeof document === 'undefined' || !document.body) return false;
    const cached = getCachedIdentity();
    if (cached) {
        renderAppMobileNav(cached);
    } else {
        const last = typeof window !== 'undefined' ? window.__ms365AppRoleLast : null;
        renderAppMobileNav(last && last.role ? last.role : '');
        resolveIdentity()
            .then((identity) => renderAppMobileNav(identity))
            .catch(() => renderAppMobileNav(''));
    }
    if (!bootAppMobileNav._wired && typeof window !== 'undefined') {
        bootAppMobileNav._wired = true;
        window.addEventListener('ms365-identity-updated', function (ev) {
            renderAppMobileNav(ev && ev.detail ? ev.detail.identity : '');
        });
        window.addEventListener('ms365-app-role-updated', function (ev) {
            // Nur Fallback, solange keine zentrale Identität vorliegt.
            if (!getCachedIdentity()) {
                renderAppMobileNav(ev && ev.detail ? ev.detail.role : '');
            }
        });
    }
    return true;
}

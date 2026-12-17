import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { mobileNavItemsForRole } from '../src/shared/app-mobile-nav.js';

const labels = (role) => mobileNavItemsForRole(role).map((i) => i.label);
const files = (role) => mobileNavItemsForRole(role).map((i) => i.file);

describe('mobile Bottom-Navigation (Transfer aus der Demo)', () => {
    it('Schüler:in sieht kein Entscheiden und keine Lehrkräfte-Freistellungen', () => {
        expect(labels('schueler')).toEqual(['Start', 'Kalender', 'Antrag', 'Matura', 'Mehr']);
        expect(files('schueler')).not.toContain('tools/lehrer-freistellung-planer.html');
        expect(labels('schueler')).not.toContain('Entscheiden');
    });

    it('Lehrkraft/KV und Direktion bekommen Entscheiden, Verwaltung Eingang', () => {
        expect(labels('kv')).toContain('Entscheiden');
        expect(labels('direktion')).toContain('Entscheiden');
        expect(labels('verwaltung')).toEqual(['Start', 'Kalender', 'Krankmeldung', 'Eingang', 'Mehr']);
        expect(files('verwaltung')).not.toContain('tools/freistellung-planer.html');
        expect(labels('it')).toContain('Rechte');
    });

    it('ohne bekannte Rolle nur neutrale Ziele', () => {
        expect(labels('')).toEqual(['Start', 'Kalender', 'Mehr']);
        expect(labels('unbekannt')).toEqual(['Start', 'Kalender', 'Mehr']);
    });

    it('ist in Header-Shell und Stylesheets eingehängt, nur mobil sichtbar', () => {
        const header = readFileSync('src/shared/app-global-header.js', 'utf8');
        const chrome = readFileSync('src/shared/app-header-chrome.js', 'utf8');
        const css = readFileSync('src/shared/app-mobile-nav.css', 'utf8');
        expect(header).toContain("import('./app-mobile-nav.js')");
        expect(chrome).toContain('app-mobile-nav.css');
        expect(css).toContain('@media (max-width: 767px)');
        expect(css).toContain('env(safe-area-inset-bottom');
        // Sichtprüfung: lange Labels sprengen schmale Geräte nicht.
        expect(css).toContain('min-width: 0');
        expect(css).toContain('@media (max-width: 380px)');
    });
});

/*
 * Alte Lehrerlisten-Seite: Weiterleitung zu Stammdaten-Listen.
 * Sync-Engine bleibt in src/tools/sharepoint/sharepoint-liste-lehrer.js.
 */
try {
    window.location.replace('sharepoint-liste-stammdaten.html');
} catch {
    /* ignore */
}

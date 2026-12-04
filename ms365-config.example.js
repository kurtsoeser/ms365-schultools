/**
 * Diese Datei ist die Vorlage; tragen Sie die Client-ID in ms365-config.js ein (siehe gleicher Inhalt).
 *
 * === Entra ID: App-Registrierung (einmalig in IHREM Mandanten) ===
 *
 * 1) https://entra.microsoft.com → Identität → Anwendungen → App-Registrierungen → „Neue Registrierung“
 * 2) Name: z. B. „MS365 Schul-Tool ARGE“
 *    „Unterstützte Kontotypen“: „Konten in einem beliebigen Organisationsverzeichnis (beliebiger Microsoft Entra ID-Mandant – Multimandanten)“
 * 3) „Weiterleitungs-URI“: Plattform „Einzelseitenanwendung (SPA)“
 *    URI exakt so eintragen wie Ihre Seite im Browser, z. B.:
 *    https://IHRE-DOMAIN.tld/ms365-schooltool.html
 *    (lokal testen: http://localhost:PORT/ms365-schooltool.html – dieselbe URI auch in Entra eintragen)
 * 4) Registrieren → auf der Übersichtsseite „Anwendungs-ID (Client)“ kopieren → unten bei clientId einfügen
 * 5) API-Berechtigungen → Berechtigung hinzufügen → Microsoft Graph → Delegierte Berechtigungen:
 *    - Group.ReadWrite.All
 *    - Directory.ReadWrite.All (Modus „Gruppenerstellung“: Verzeichniseinstellung Group.Unified setzen/entfernen)
 *    - Team.Create (Kursteams: POST /teams mit Template educationClass)
 *    - Chat.Create / Chat.ReadWrite (KlassenChats: Teams-Gruppenchats pro Klasse anlegen und syncen)
 *    - EduRoster.ReadWrite (wird für POST /education/classes mitangefordert; laut Microsoft oft nur App-Only – dann scheitert Kursteam im Browser, siehe Kursteam-Anlage.cmd)
 *    - User.Read.All
 *    - Place.Read.All (optional, Werkzeug „Freigegebene Postfächer“: Räume aus Places erkennen und von Shared trennen)
 *    - User.Read.All (auch Werkzeug „Kalender-Postfächer“: Shared-Mailbox-Kandidaten listen; Anlegen/Rechte/Publish nur per Exchange-PowerShell)
 *    - Reports.Read.All (optional, Werkzeug „Freigegebene Postfächer“: Mailbox-Usage-Report mit Recipient Type = Shared; angemeldete Person braucht zusätzlich eine Berichts-/Admin-Rolle)
 *    - User.ReadWrite.All (Schulstruktur-Sync: Benutzer per Graph aus Typ „Person“ anlegen)
 *    - Bookings.Read.All / Bookings.ReadWrite.All / Bookings.Manage.All (Werkzeug „Elternsprechtag (Bookings)“; Liste oft nur mit Suche/ID zuverlässig)
 *    - User.Read (Profil des angemeldeten Benutzers / für GET /me)
 *    - Group.Read.All (optional, lesende Reports: „Leere Gruppen“, „Gast-Zugänge“-Teamliste; sonst deckt Group.ReadWrite.All)
 *    - AuditLog.Read.All (optional, Werkzeug „Gast-Zugänge“: B2B-Einladungen aus Verzeichnis-Audit; GET /invitations existiert in Graph nicht)
 *    - TeamSettings.ReadWrite.All („Teams archivieren“, Team-Bild mit Gruppenfoto synchronisieren, Schulstruktur-Sync → Tenant-Details → Team-Archiv per Update: POST …/teams/{id}/archive|unarchive)
 *    - SharePointTenantSettings.Read.All / SharePointTenantSettings.ReadWrite.All (Werkzeuge „SharePoint – Websiteerstellung“ und „SharePoint – Mandanten-Freigaben“)
 *    - Sites.Read.All, Sites.Create.All (Sites.Read.All u. a. für „Hostname per Graph“ in „Intranet & Hub“ und „Mandanten-Freigaben“; Create nur Intranet)
 *    - Sites.ReadWrite.All (SharePoint-Listen „Lehrerliste“ / „Schultermine“: Site auflösen, Liste anlegen, Zeilen schreiben)
 *    - Sites.Manage.All (Lizenz-Setup / Spalten anlegen per Graph POST …/columns)
 *    - Files.ReadWrite.All (Kursteam-Vorlagen: Material-Test – Dateien aus dem zentralen Katalog in Team-Kanäle kopieren)
 *    - Files.ReadWrite.AppFolder (optionaler Geräte-Sync des persönlichen Portal-Canvas; nur der App-Ordner im eigenen OneDrive)
 *    - Notes.ReadWrite.All, Sites.Read.All (OneNote-Inhalte verteilen: zentrale Vorlagen, OneDrive, Team-/Kursnotizbücher, SharePoint-Sites als Quelle; Kopieren in Team-Kursnotizbücher)
 *    - Office 365 SharePoint Online → Sites.FullControl.All (delegiert, optional): Hub-Registrierung per SharePoint-REST aus dem Browser; sonst PowerShell-Fallback im Tool
 *    → „Administratorzustimmung für [Organisation] erteilen“ (Global Admin o. ä.)
 *      In der App: Blaupause → „App für die ganze Schule freigeben“ (Admin-Consent Portal + IT).
 * 6) Unter „Authentifizierung“ prüfen: implizite Genehmigung ist NICHT nötig; SPA + Redirect-URI reicht
 *    (stabile URI: ms365-schooltool.html – dieselbe wie MSAL).
 *
 * Schul-Admins legen KEINE eigene App an – sie öffnen nur Ihre URL und nutzen den Freigabe-Button in der Blaupause.
 */
window.MS365_MSAL_CONFIG = {
    /** Anwendungs-ID (Client) der Portal-App */
    clientId: '',
    /**
     * Zweite App ms365-schultools-it (Schreib- und Admin-Aufrufe).
     * Leer lassen nur in dieser Vorlage. Produktiv: itClientId in ms365-config.js.
     * Bekannte öffentliche Client-ID: a1f27f94-78c2-4503-9603-192c86924842
     */
    itClientId: '',
    /** Multimandanten: alle Organisationskonten */
    authority: 'https://login.microsoftonline.com/organizations',
    /**
     * Muss EXAKT einer „Weiterleitungs-URI“ in der App-Registrierung entsprechen.
     * Standard: aktuelle Seiten-URL ohne Hash (Anker).
     */
    redirectUri: typeof window !== 'undefined' ? window.location.href.split('#')[0] : ''
};

/**
 * Kursteams Azure-Backend (Schritt 6 – Online-Anlage).
 * Lokal: -dev-URL ok. Produktion: leere baseUrl in ms365-config.js + Secret
 * KURSTEAMS_API_BASE_URL (ohne -dev), kein Function Key.
 */
window.MS365_KURSTEAMS_API = {
    baseUrl: 'https://func-ms365-kursteams-dev-cmatbeawgqf8daaq.westeurope-01.azurewebsites.net/api/kursteams',
    scope: 'api://c7e6f467-e6f3-4221-a9ee-574b35120029/Kursteams.Create'
};

/**
 * Lizenz-API – Tenant-Freischaltung.
 * Lokal: -dev. Produktion: LICENSE_API_BASE_URL ohne -dev, ohne Function Key.
 */
window.MS365_LICENSE_API = {
    baseUrl: 'https://func-ms365-license-dev.azurewebsites.net/api/license',
    scope: 'api://12e0cfe2-8337-4b35-93e8-542faf658eb3/License.Access',
    functionKey: ''
};

/**
 * Schulsprecherwahl-API (Azure Tables, anonym).
 * Lokal: -dev. Produktion: ELECTION_API_BASE_URL ohne -dev.
 */
window.MS365_ELECTION_API = {
    baseUrl: 'https://func-ms365-election-dev.azurewebsites.net/api/election',
    scope: 'api://12e0cfe2-8337-4b35-93e8-542faf658eb3/Election.Access',
    fallbackScope: 'api://12e0cfe2-8337-4b35-93e8-542faf658eb3/License.Access',
    functionKey: ''
};

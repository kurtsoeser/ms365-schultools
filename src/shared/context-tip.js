(function () {
    'use strict';

    /** @type {Record<string, string>} */
    var TIPS = {
        'task-setup':
            'Einmaliger Assistent: Domain, Listen und Übersicht anlegen. Danach nutzen alle Werkzeuge dieselben Stammdaten in diesem Browser.',
        'task-unterricht':
            'Wann? Zu Schuljahresbeginn oder bei neuen Klassen/Kursen. Klassengruppen = eine Microsoft-365-Gruppe pro Klasse. Unterrichtsteams = Teams pro Fach/Kurs aus dem Stundenplan. Fehlt etwas? „Einzelne Unterrichtsteams hinzufügen“.',
        'task-gruppen':
            'Wann? Wenn Schülerinnen, Lehrkräfte, Schulleitung, Verwaltung (Personal) oder Klassenvorstände in großen Gruppen sein sollen (E-Mail, Berechtigungen). Fünf Sammelgruppen im Dashboard – Verwaltung getrennt in Schulleitung (z. B. Direktion) und Personal (Sekretariat, IT …). Zielgruppe pro Rolle in den Stammdaten.',
        'task-intranet':
            'Wann? Schul-Website (Hub) und Stammdaten-Listen auf der Intranet-Site einrichten – Lehrkräfte/Schülerinnen/Fächer, Termine, Vertretung. Geführte Reihenfolge: Playbook Intranet.',
        'task-schulapps':
            'Wann? Schul-Apps einrichten und Listen, Automationen, Berechtigungen und Playbooks vorbereiten. Die laufenden Apps verwalten Endnutzer im Portal.',
        'task-personen':
            'Wann? Einzelne Konten suchen, ein neues Konto anlegen oder externe Personen (Gäste) einladen – z. B. Eltern oder Projektpartner.',
        'task-schuljahr':
            'Wann? Einmal pro Jahr beim Wechsel (z. B. im Sommer). Die Checkliste führt durch Schuljahr, Anzeigenamen, Abschlussjahrgang und Teams.',
        'task-ordnung':
            'Wann? Regelmäßig aufräumen: Cleanup-Playbook, leere Gruppen, fehlende Besitzer und Überblick über alle Gruppen.',

        'prog-unterricht':
            '„Verknüpft“ heißt: Die App kennt die passende Microsoft-365-Gruppe für diese Klasse. Noch nicht verknüpft? Im Werkzeug Klassengruppen die bestehende Gruppe zuordnen oder neu anlegen.',
        'prog-gruppen':
            'Zeigt, wie viele der fünf Sammelgruppen (Schüler, Lehrkräfte, Schulleitung, Verwaltung Personal, Klassenvorstände) und Fach-/ARGE-Gruppen mit Microsoft 365 verbunden sind.',
        'prog-schuljahr':
            'Fortschritt der Checkliste „Schuljahr wechseln“. Erscheint, sobald Stammdaten in den Stammdaten vorhanden sind.',

        stammdaten:
            'Listen, die alle Werkzeuge nutzen: Domain, Fächer, Lehrkräfte, Klassen und Schülerinnen. Die Daten bleiben in diesem Browser – nichts wird auf einen Schul-Server geschickt.',
        datenhygiene:
            'Abgleich mit Microsoft 365: Vergleicht Stammlisten mit Gruppen und das Klassenfeld (department/office) mit Entra.',

        jahrgang:
            'Microsoft-365-Gruppe pro Klasse anlegen oder eine bestehende zuordnen. Brauchen Sie das? Fast immer – Basis für Klassen-E-Mail und Teams.',
        'klassen-merge':
            'Mehrere Klassen zu einer zusammenführen: Survivor behält Alias/Gruppe, Quellen werden lokal entfernt und optional archiviert.',
        kursteams:
            'Teams für Unterrichtsfächer aus dem Stundenplan (z. B. WebUntis-Export). Sinnvoll, wenn Lehrkräfte pro Fach/Kurs ein eigenes Team nutzen.',
        'unterrichtsteams-katalog':
            'Übersicht aller Unterrichtsteams aus der Unterrichtsbelegung: filtern, Anzeigenamen und Mail-Nicknames bearbeiten, optional Anzeigenamen in M365 aktualisieren.',
        'arge-fachgruppen':
            'Eine Gruppe pro Fach oder Arbeitsgemeinschaft (ARGE). Voraussetzung: Fächer und ARGEs in den Stammdaten gepflegt.',
        diplomarbeiten:
            'Abschlussarbeiten: Dach-Team pro Maturajahrgang + private Kanäle (Standard) oder Legacy eigene Teams (dipl-/vwa-).',
        'teams-antrag':
            'Team beantragen (Lehrkraft/Schüler) – IT genehmigt mit Nomenklatur und legt per Graph an.',
        'kursteam-templates':
            'Kanal-Vorlagen für Unterrichtsteams pflegen und anwenden – getrennt von OneNote-Inhalten.',
        'onenote-verteilung':
            'Zentrale OneNote-Vorlagen (MS365-Katalog/notebooks) oder eigenes OneDrive in Kursnotizbücher mehrerer Teams kopieren.',
        spielwiesen:
            'Schilf-/Demo-Teams ohne Live-Schüler; Notebook und Aufgaben erst nach Fortbildung freigeben.',
        'personen-verwaltung':
            'Personen der Schule im Microsoft-Tenant suchen, Lizenzen prüfen und sehen, in welchen Gruppen sie sind.',
        lizenzverwaltung:
            'Sicherheitsgruppen für A1/A3 (Group-based Licensing) anlegen, Lizenzen zuweisen und Mitglieder aus Sammelgruppen übernehmen.',
        'namenskonvention-audit':
            'DisplayName und UPN gegen eine Schulregel prüfen – Cloud korrigieren, AD-sync als CSV an die IT geben.',
        'gaeste-verwalten':
            'Externe Personen einladen (Gast-Konten) und festlegen, wer einladen darf – z. B. für Eltern oder Kooperationspartner.',
        slg: 'Zwei zentrale Sammelgruppen: alle Schülerinnen und alle Lehrkräfte – für E-Mail-Verteiler und Berechtigungen.',
        'slg-schueler':
            'Sammelgruppe aller Schüler:innen – matchen, anlegen und Mitglieder mit der Stammliste abgleichen.',
        'slg-lehrer':
            'Sammelgruppe aller Lehrkräfte – matchen, anlegen und Mitglieder mit der Stammliste abgleichen.',
        verwaltung:
            'Zwei Sammelgruppen: Schulleitung (Admin-Rechte in Planern) und Verwaltung Personal – Rollen und Zielgruppe in den Stammdaten, Match und Sync je Gruppe.',
        klassenvorstaende:
            'Eine Sammelgruppe aller Klassenvorstände aus der Klassenliste – als E-Mail-Verteiler oder inkl. Team, mit Mitglieder-Abgleich.',
        'organisations-assistent':
            'Geführte Checkliste beim Schuljahreswechsel: Schuljahr, Namen, Abschlussjahrgang, Schülerliste, Unterrichtsteams.',
        postfaecher:
            'Gemeinsame Postfächer in Exchange – z. B. sekretariat@… – die mehrere Personen nutzen.',
        'kalender-postfaecher':
            'Schulkalender und weitere Kalender als Shared Mailbox: Eintragen/Lesen-Rechte und optional iCal-Publish per Exchange-Skript.',
        verteilerlisten: 'Klassische E-Mail-Verteilerlisten anzeigen und per Skript anlegen oder ändern.',
        'eltern-verteiler':
            'Erziehungsberechtigte den Schülerinnen zuordnen und Klassen-/Jahrgangs-Verteiler erzeugen.',
        'sharepoint-intranet-hub':
            'Schulwebsite/Intranet: Site, Hub, Startlisten und Checkliste Formulare/Medien/News/Stammdaten-Übergabe.',
        'sharepoint-liste-lehrer':
            'Lehrerliste steckt in den Stammdaten-Listen: Lehrkräfte, Schülerinnen, Fächer und Klassen auf der Website abgleichen.',
        'sharepoint-liste-stammdaten':
            'Schülerinnen, Lehrkräfte, Fächer und Klassen aus den Stammdaten als SharePoint-Listen auf der gewählten Website anlegen.',
        'sharepoint-liste-schultermine':
            'Terminliste anlegen, Sync-Health prüfen und Termine per CSV importieren (Ziel Schule/Lehrer/beide).',
        'sharepoint-liste-srdp':
            'IT-Setup: sRDP-Liste pro Jahr anlegen (Spalten, Ansichten, Rechte).',
        'srdp-anmeldung':
            'Matura-Anmeldung: Schüler-Formular + Zusammenfassung, Lehrer-Prüfungen, Admin-Auswertung – Setup unter „Liste einrichten“.',
        'pa-erst-setup':
            'Hinweis: Postfächer sind pro Workflow (nicht eins für die ganze Schule). Environment, Maker-Rechte, dann jeweiliges Automations-Tool.',
        'freistellung-setup':
            'Freistellungsliste anlegen und Power-Automate-Paket (KV + Direktion / Microsoft Approvals) parametrieren.',
        'freistellung-planer':
            'Freistellung beantragen, Übersicht für KV/Direktion, Filter und CSV – Genehmigung über Approvals aus dem Setup-Flow.',
        'pa-termine-sync':
            'Flow-Setup: SharePoint-Schultermine nach Outlook (Schul-/Lehrerkalender) synchronisieren.',
        'pa-antraege': 'Antragsliste anlegen und Flow Forms → Genehmigung einrichten.',
        'pa-seminar': 'Seminar-Anmeldeliste mit Plätzen/Warteliste und Flow-Bauplan.',
        'pa-gast-erinnerung': 'Periodischen Flow für inaktive Gäste vorbereiten (ergänzt Gäste-Tool).',
        'pa-diplom-ordner': 'Flow-Parameter: Vorlagenordner und Willkommenstext für dipl-*-Teams.',
        'pa-schilf': 'Schilf-Checkliste: Schulkalender, Favoriten, Zielgruppen.',
        'power-automate-rezepte':
            'Übersicht aller Automations-Tools mit Status – jedes Rezept ist ein eigenes Tool.',
        gruppenerstellung:
            'Festlegen, wer an der Schule neue Teams in Microsoft 365 anlegen darf – verhindert Gruppen-Chaos.',
        'sharepoint-mandant-website': 'Regeln, ob und wie neue SharePoint-Websites an der Schule entstehen dürfen.',
        'sharepoint-mandant-teilen':
            'Freigabe-Regeln: wie stark Dateien innerhalb und außerhalb der Schule geteilt werden dürfen.',
        'schulstruktur-sync':
            'Alle Gruppen und Teams der Schule im Überblick – pflegen, archivieren, Zusatz-Teams anlegen.',
        'cleanup-playbook':
            'Checkliste zum Aufräumen: Besitzlose, leere Gruppen, Archiv, Hygiene, Namenskonvention, Gäste, SharePoint-Übergabe.',
        'stammdaten-uebergabe':
            'Eigene IT-Bibliothek MS365-IT-Stammdaten: Vererbung gebrochen, nur Besitzer + IT-/Verwaltungsgruppe. Browser-Backup als JSON – keine Schülerliste.',
        'datei-migration':
            'Dateien aus einem alten/archivierten Team in ein neues Team kopieren – Chat und Aufgaben bleiben zurück.',
        'nextcloud-teams-migrate':
            'Lokalen Helfer starten, Nextcloud browsen, Dry-Run, optional 01/02 als Kanäle – Dateien ins Fachschafts-Team.',
        'leere-gruppen-report':
            'Gruppen ohne Besitzer oder ohne Mitglieder finden – zum Aufräumen und für die IT-Hygiene.'
    };

    function createTipElement(tipId, label, alignRight) {
        var text = TIPS[tipId];
        if (!text) return null;

        var wrap = document.createElement('span');
        wrap.className = 'context-tip' + (alignRight ? ' context-tip--align-right' : '');
        wrap.setAttribute('data-context-tip-mounted', tipId);

        var bubbleId = 'context-tip-bubble-' + tipId.replace(/[^a-z0-9-]/gi, '-');

        var btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'context-tip__btn';
        btn.setAttribute('aria-label', label || 'Kurzer Hinweis');
        btn.setAttribute('aria-describedby', bubbleId);
        btn.innerHTML = '<i class="bi bi-info-circle" aria-hidden="true"></i>';

        var bubble = document.createElement('span');
        bubble.id = bubbleId;
        bubble.className = 'context-tip__bubble';
        bubble.setAttribute('role', 'tooltip');
        bubble.textContent = text;

        wrap.appendChild(btn);
        wrap.appendChild(bubble);
        return wrap;
    }

    function appendTipToHeading(container, tipId, headingSelector, label) {
        if (!container || container.querySelector('[data-context-tip-mounted="' + tipId + '"]')) return;
        var heading = container.querySelector(headingSelector);
        if (!heading) return;
        var tip = createTipElement(tipId, label);
        if (tip) heading.appendChild(tip);
    }

    function mountTaskTips(root) {
        var tasks = (root || document).querySelectorAll('.dash-task[data-context-tip]');
        tasks.forEach(function (section) {
            var tipId = section.getAttribute('data-context-tip');
            if (!tipId) return;
            var title = section.querySelector('h3');
            var label = title ? 'Hinweis: ' + title.textContent.trim() : 'Kurzer Hinweis';
            appendTipToHeading(section, tipId, 'h3', label);
        });
    }

    function mountToolTips(root) {
        var cards = (root || document).querySelectorAll('#dashboard-tools [data-tool-id]');
        cards.forEach(function (card) {
            var tipId = card.getAttribute('data-tool-id');
            if (!tipId || !TIPS[tipId]) return;
            if (card.querySelector('[data-context-tip-mounted="' + tipId + '"]')) return;
            var titleEl = card.querySelector('.card-title, :scope > h2');
            var label = titleEl
                ? 'Hinweis: ' + titleEl.textContent.replace(/\s+/g, ' ').trim()
                : 'Kurzer Hinweis';
            var header = card.querySelector('.card-header');
            if (header) {
                appendTipToHeading(card, tipId, '.card-header', label);
            } else {
                appendTipToHeading(card, tipId, 'h2', label);
            }
        });
    }

    function mountStandaloneTips(root) {
        var nodes = (root || document).querySelectorAll('[data-context-tip]:not(.dash-task):not([data-tool-id])');
        nodes.forEach(function (node) {
            var tipId = node.getAttribute('data-context-tip');
            if (!tipId || node.querySelector('[data-context-tip-mounted="' + tipId + '"]')) return;
            if (node.getAttribute('data-context-tip-target') === 'heading') {
                appendTipToHeading(node.closest('section') || node.parentElement, tipId, 'h2, h3', 'Kurzer Hinweis');
                return;
            }
            var tip = createTipElement(tipId, 'Kurzer Hinweis', node.classList.contains('context-tip--align-right'));
            if (tip) node.appendChild(tip);
        });
    }

    function mountProgressTips(root) {
        var rows = (root || document).querySelectorAll('.dash-task-progress-row[data-context-tip]');
        rows.forEach(function (row) {
            var tipId = row.getAttribute('data-context-tip');
            if (!tipId || row.querySelector('[data-context-tip-mounted="' + tipId + '"]')) return;
            var tip = createTipElement(tipId, 'Was bedeutet dieser Fortschritt?', true);
            if (tip) {
                tip.classList.add('context-tip--inline');
                row.appendChild(tip);
            }
        });
    }

    function mountStandTips(root) {
        var stand = (root || document).querySelector('.dash-stand');
        if (stand) {
            appendTipToHeading(stand, 'stammdaten', '.dash-stand__title', 'Hinweis zu Ihrem Stand');
        }
        var hygieneHead = (root || document).querySelector(
            '.dash-stand--hygiene .dash-stand__title, .dash-stand__hygiene-head h3, .dash-stand__hygiene-head .dash-stand__title'
        );
        if (hygieneHead && !hygieneHead.querySelector('[data-context-tip-mounted="datenhygiene"]')) {
            var tip = createTipElement('datenhygiene', 'Hinweis zum Gruppenabgleich');
            if (tip) hygieneHead.appendChild(tip);
        }
    }

    function mountContextTips(root) {
        mountTaskTips(root);
        mountToolTips(root);
        mountStandTips(root);
        mountProgressTips(root);
        mountStandaloneTips(root);
    }

    window.ms365ContextTips = {
        TIPS: TIPS,
        mount: mountContextTips,
        createTipElement: createTipElement
    };

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', function () {
            mountContextTips(document);
        });
    } else {
        mountContextTips(document);
    }
})();

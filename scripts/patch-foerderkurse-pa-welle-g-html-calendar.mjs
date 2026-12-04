/**
 * Welle G: HTML-Mails + lesbare Approval-Termine + Kalender aus SharePoint-Stand.
 * Quelle für Klasse/Termine/TL: Aktueller_Stand_vor_TL (nicht Approval-Body).
 */
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const defPath = path.join(
    path.dirname(fileURLToPath(import.meta.url)),
    '..',
    'assets/power-automate/foerderkurse/Microsoft.Flow/flows/e2a91c84-7b3f-4d2e-9a15-6c8d0f4e2b71/definition.json'
);

const def = JSON.parse(fs.readFileSync(defPath, 'utf8'));

function walk(actions, fn) {
    if (!actions) return;
    for (const [name, action] of Object.entries(actions)) {
        fn(name, action);
        walk(action.actions, fn);
        walk(action.else && action.else.actions, fn);
    }
}

/** Lesbare Ortszeit aus UTC/Z-Timestamps (Approvals + HTML). */
function fmtTermin(expr) {
    return (
        `@if(empty(${expr}), '—', formatDateTime(convertTimeZone(${expr}, 'UTC', 'W. Europe Standard Time'), 'dd.MM.yyyy HH:mm'))`
    );
}

const stand = (field) => `body('Aktueller_Stand_vor_TL')?['${field}']`;
const standOrTrigger = (field) =>
    `coalesce(body('Aktueller_Stand_vor_TL')?['${field}'], triggerBody()?['${field}'], '')`;

const t1 = fmtTermin(stand('Termin1Start'));
const t2 = fmtTermin(stand('Termin2Start'));
const t3 = fmtTermin(stand('Termin3Start'));

const htmlShell = (inner) =>
    `<div style="font-family:Segoe UI,Calibri,Arial,sans-serif;font-size:15px;line-height:1.5;color:#1b1b1b;max-width:560px">` +
    inner +
    `<p style="margin-top:24px;font-size:12px;color:#666"><em>Bitte nicht auf diese E-Mail antworten – das Postfach wird nicht überwacht.</em></p>` +
    `</div>`;

const metaRow = (label, valueExpr) =>
    `<tr><td style="padding:6px 12px 6px 0;color:#5b6b66;vertical-align:top;white-space:nowrap">${label}</td>` +
    `<td style="padding:6px 0;font-weight:600">@{${valueExpr}}</td></tr>`;

const schuelerBody = htmlShell(
    `<p style="margin:0 0 12px">Guten Tag @{coalesce(triggerBody()?['Author/DisplayName'], triggerBody()?['Author']?['DisplayName'], 'Schüler:in')}!</p>` +
        `<p style="margin:0 0 16px">Dein Antrag auf einen <strong>Förderkurs</strong> wurde genehmigt.</p>` +
        `<table style="border-collapse:collapse;width:100%;margin:0 0 16px" role="presentation">` +
        metaRow('Klasse', standOrTrigger('Klasse')) +
        metaRow('Fach', standOrTrigger('Fach')) +
        metaRow('Trainingslehrer:in', `coalesce(${stand('TrainingslehrerName')}, '—')`) +
        metaRow('E-Mail TL', `coalesce(${stand('TrainingslehrerEmail')}, '—')`) +
        `</table>` +
        `<p style="margin:0 0 8px"><strong>Termine</strong> (Stand SharePoint nach TL-Bestätigung):</p>` +
        `<ul style="margin:0 0 16px;padding-left:18px">` +
        `<li>Termin 1: ${t1}</li>` +
        `<li>Termin 2: ${t2}</li>` +
        `<li>Termin 3: ${t3}</li>` +
        `</ul>` +
        `<p style="margin:0 0 8px">Kalendereinladungen gehen parallel an dich und die Lehrkräfte, sofern Termine gesetzt waren.</p>` +
        `<p style="margin:0">Den aktuellen Stand siehst du jederzeit in der Förderkurse-App.</p>`
);

const tlBody = htmlShell(
    `<p style="margin:0 0 12px">Guten Tag @{coalesce(${stand('TrainingslehrerName')}, 'Kolleg:in')}!</p>` +
        `<p style="margin:0 0 16px">Danke, dass du den Förderkurs ` +
        `<strong>@{coalesce(${stand('Klasse')}, triggerBody()?['Klasse'])} – @{coalesce(${stand('Fach')}, triggerBody()?['Fach'])}</strong> hältst.</p>` +
        `<p style="margin:0 0 8px"><strong>Fixierte Termine</strong></p>` +
        `<ul style="margin:0 0 16px;padding-left:18px">` +
        `<li>Termin 1: ${t1}</li>` +
        `<li>Termin 2: ${t2}</li>` +
        `<li>Termin 3: ${t3}</li>` +
        `</ul>` +
        `<p style="margin:0 0 12px">Kalendereinladungen wurden (bei gesetzten Terminen) an dich und die Beteiligten gesendet.</p>` +
        `<p style="margin:0 0 8px"><a href="@{coalesce(${stand('{Link}')}, triggerBody()?['{Link}'])}">Eintrag in SharePoint öffnen</a></p>` +
        `<p style="margin:16px 0 8px"><strong>Teilnehmende</strong></p>` +
        `<p style="margin:0">@{join(variables('ListeSchueler'), '<br>')}</p>`
);

const mails = {
    'E-Mail_an_Schülerin_(V2)': {
        subject: 'Förderkurs genehmigt',
        body: schuelerBody,
        to: "@coalesce(triggerBody()?['Author/Email'], triggerBody()?['Author']?['Email'], triggerBody()?['AntragstellerEmail'])"
    },
    'E-Mail_an_Trainingslehrer_(V2)': {
        subject: 'Förderkurs fixiert – Kalender prüfen',
        body: tlBody,
        to: `@coalesce(${stand('TrainingslehrerEmail')}, triggerBody()?['TrainingslehrerEmail'])`
    }
};

const koordApprovalDetails =
    'Hallo!\n\n' +
    'Ein neuer Förderkurs wurde von @{triggerBody()?[\'Author\']?[\'DisplayName\']} angefragt:\n\n' +
    'Klasse: @{triggerBody()?[\'Klasse\']}\n' +
    'Anzahl Personen: @{triggerBody()?[\'AnzahlTeilnehmende\']}\n' +
    'Fach: @{triggerBody()?[\'Fach\']}\n' +
    'Fachlehrer:in: @{triggerBody()?[\'FachlehrerName\']} (@{triggerBody()?[\'FachlehrerEmail\']})\n' +
    'Training bei: @{coalesce(triggerBody()?[\'TrainingslehrerName\'], \'noch offen\')}\n\n' +
    'Wunschtermine:\n' +
    'Termin 1: ' +
    fmtTermin("triggerBody()?['Termin1Start']") +
    '\n' +
    'Termin 2: ' +
    fmtTermin("triggerBody()?['Termin2Start']") +
    '\n' +
    'Termin 3: ' +
    fmtTermin("triggerBody()?['Termin3Start']") +
    '\n\n' +
    '1) In der Förderkurse-App prüfen und Trainingslehrer:in setzen.\n' +
    '2) Hier genehmigen ODER in der App entscheiden (SharePoint-Status gewinnt).\n\n' +
    'Erst nach Koordination-OK geht es an die Trainingslehrer:in.';

const tlApprovalDetails =
    'Hallo!\n' +
    'Es wurde eine Anfrage für einen Förderkurs im Fach @{body(\'Koordination_hat_genehmigt\')?[\'Fach\']} ' +
    'von der Klasse @{body(\'Koordination_hat_genehmigt\')?[\'Klasse\']} erstellt.\n\n' +
    'Folgende Termine wurden gewünscht (ggf. in der App angepasst – SharePoint zählt):\n' +
    'Termin 1: ' +
    fmtTermin("body('Koordination_hat_genehmigt')?['Termin1Start']") +
    '\n' +
    'Termin 2: ' +
    fmtTermin("body('Koordination_hat_genehmigt')?['Termin2Start']") +
    '\n' +
    'Termin 3: ' +
    fmtTermin("body('Koordination_hat_genehmigt')?['Termin3Start']") +
    '\n\n' +
    'WICHTIG: Termine in der Förderkurse-App prüfen/ändern, dann hier genehmigen.\n' +
    'Du bekommst die Termine als Kalendereinladung, sobald der Kurs genehmigt ist.\n\n' +
    '-> Kurs nicht machbar? Bitte ablehnen.';

let mailCount = 0;
let approvalCount = 0;
let calendarCount = 0;

walk(def.properties.definition.actions, (name, action) => {
    const spec = mails[name];
    if (spec && action?.inputs?.parameters) {
        const p = action.inputs.parameters;
        if (Object.prototype.hasOwnProperty.call(p, 'emailMessage/Subject')) {
            p['emailMessage/Subject'] = spec.subject;
            p['emailMessage/Body'] = spec.body;
            if (spec.to) p['emailMessage/To'] = spec.to;
            mailCount += 1;
        }
    }

    if (name === 'Genehmigung_von_Koordination' && action?.inputs?.parameters) {
        action.inputs.parameters['WebhookApprovalCreationInput/details'] = koordApprovalDetails;
        action.inputs.parameters['WebhookApprovalCreationInput/title'] =
            'Anfrage für einen Förderkurs';
        approvalCount += 1;
    }
    if (name === 'Genehmigung_von_TrainingslehrerIn' && action?.inputs?.parameters) {
        action.inputs.parameters['WebhookApprovalCreationInput/details'] = tlApprovalDetails;
        action.inputs.parameters['WebhookApprovalCreationInput/title'] =
            'Ein Förderkurs wurde angefragt';
        approvalCount += 1;
    }

    // Kalenderzeiten + Metadaten: SharePoint-Stand (nach TL-Änderung), nicht Patch/Approval-Lücken
    if (action?.type === 'Expression' && action?.kind === 'ConvertTimeZone') {
        const bt = String(action.inputs?.baseTime || '');
        if (bt.includes("Trainingslehrer_hat_genehmigt")) {
            action.inputs.baseTime = bt.replace(
                /body\('Trainingslehrer_hat_genehmigt'\)/g,
                "body('Aktueller_Stand_vor_TL')"
            );
            action.inputs.sourceTimeZone = 'UTC';
            action.inputs.destinationTimeZone = 'W. Europe Standard Time';
            calendarCount += 1;
        }
    }
    if (action?.inputs?.parameters && action.inputs.host?.operationId === 'V4CalendarPostItem') {
        const p = action.inputs.parameters;
        for (const key of Object.keys(p)) {
            if (typeof p[key] !== 'string') continue;
            if (p[key].includes("Trainingslehrer_hat_genehmigt")) {
                p[key] = p[key].replace(
                    /body\('Trainingslehrer_hat_genehmigt'\)/g,
                    "body('Aktueller_Stand_vor_TL')"
                );
                calendarCount += 1;
            }
        }
        // Lehrkräfte + Antragsteller + TeilnehmendeEmails (bereits ;-getrennt in SPO)
        p['item/requiredAttendees'] =
            "@trim(replace(replace(concat(" +
            "coalesce(body('Aktueller_Stand_vor_TL')?['TrainingslehrerEmail'], ''), ';'," +
            "coalesce(body('Aktueller_Stand_vor_TL')?['FachlehrerEmail'], ''), ';'," +
            "coalesce(body('Aktueller_Stand_vor_TL')?['AntragstellerEmail'], ''), ';'," +
            "coalesce(body('Aktueller_Stand_vor_TL')?['TeilnehmendeEmails'], triggerBody()?['TeilnehmendeEmails'], '')" +
            "), ';;', ';'), '; ', ';'))";
        p['item/subject'] = String(p['item/subject'] || '').replace(
            /Foerderkurs/g,
            'Förderkurs'
        );
        p['item/body'] =
            "<p><strong>Förderkurs</strong> @{coalesce(body('Aktueller_Stand_vor_TL')?['Klasse'], '')} – " +
            "@{coalesce(body('Aktueller_Stand_vor_TL')?['Fach'], '')}</p>" +
            "<p>@{coalesce(body('Aktueller_Stand_vor_TL')?['Bemerkungen'], '')}</p>" +
            "<p><em>Termine aus SharePoint · Einladung per Power Automate</em></p>";
        calendarCount += 1;
    }

    // If-Bedingungen für Termine: nur SharePoint-Stand
    if (
        typeof action?.expression === 'object' &&
        JSON.stringify(action.expression || {}).includes('Trainingslehrer_hat_genehmigt')
    ) {
        const raw = JSON.stringify(action.expression);
        action.expression = JSON.parse(
            raw.replace(
                /body\('Trainingslehrer_hat_genehmigt'\)/g,
                "body('Aktueller_Stand_vor_TL')"
            )
        );
        calendarCount += 1;
    }
});

def.properties.definition.metadata.clientLastModifiedTime = new Date().toISOString();
fs.writeFileSync(defPath, JSON.stringify(def, null, 2) + '\n');
console.log(
    'Welle G patch:',
    { mails: mailCount, approvals: approvalCount, calendarTouches: calendarCount }
);

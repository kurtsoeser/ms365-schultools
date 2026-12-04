/**
 * Welle F: Mail-Texte im Förderkurse-PA-Flow schärfen.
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

const mails = {
    'E-Mail_an_Schülerin_(V2)': {
        subject: 'Förderkurs genehmigt',
        body:
            '<p>Guten Tag @{triggerBody()?[\'Author/DisplayName\']}!</p>' +
            '<p>Dein Antrag auf einen Förderkurs wurde genehmigt.</p>' +
            '<p><strong>Klasse:</strong> @{coalesce(outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/Klasse\'], triggerBody()?[\'Klasse\'])}<br>' +
            '<strong>Fach:</strong> @{outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/Fach\']}<br>' +
            '<strong>Trainingslehrer:in:</strong> @{outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/TrainingslehrerName\']} ' +
            '(@{outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/TrainingslehrerEmail\']})</p>' +
            '<p><strong>Termine (soweit gesetzt):</strong><br>' +
            'Termin 1: @{coalesce(outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/Termin1Start\'], \'—\')}<br>' +
            'Termin 2: @{coalesce(outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/Termin2Start\'], \'—\')}<br>' +
            'Termin 3: @{coalesce(outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/Termin3Start\'], \'—\')}<br>' +
            '<em>Weitere Termine ggf. in der Förderkurse-App / Kalender-Einladung.</em></p>' +
            '<p>Den aktuellen Stand siehst du in der Förderkurse-App. Kalendereinladungen kommen separat, sofern Termine gesetzt waren.</p>' +
            '<p><em>Bitte nicht auf diese Mail antworten – das Postfach wird nicht überwacht.</em></p>'
    },
    'E-Mail_an_Trainingslehrer_(V2)': {
        subject: 'Förderkurs fixiert – bitte Termine beachten',
        body:
            '<p>Guten Tag @{outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/TrainingslehrerName\']}!</p>' +
            '<p>Danke, dass du den Förderkurs <strong>@{outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/Klasse\']} – ' +
            '@{outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/Fach\']}</strong> hältst.</p>' +
            '<p>Wenn Termine gesetzt waren, erhältst du Kalendereinladungen. Den Gesamtstand und die Teilnehmenden findest du in der Förderkurse-App ' +
            '(bzw. im SharePoint-Eintrag):<br>' +
            '<a href="@{outputs(\'Trainingslehrer_hat_genehmigt\')?[\'body/{Link}\']}">Eintrag öffnen</a></p>' +
            '<p><strong>Teilnehmende</strong></p>' +
            '<p>@{join(variables(\'ListeSchueler\'), \'<br>\')}</p>' +
            '<p>Bitte die Anwesenheit bei den Terminen manuell prüfen.</p>' +
            '<p><em>Bitte nicht auf diese Mail antworten.</em></p>'
    },
    'E-Mail_senden_(V2)_2': {
        subject: 'Förderkurs abgelehnt (Trainingslehrer:in)',
        body:
            '<p>Guten Tag @{triggerBody()?[\'Author\']?[\'DisplayName\']}!</p>' +
            '<p>Dein Antrag auf einen Förderkurs wurde von der Trainingslehrer:in ' +
            '<strong>@{body(\'Koordination_hat_genehmigt\')?[\'TrainingslehrerName\']}</strong> abgelehnt.</p>' +
            '<p><strong>Begründung:</strong> @{coalesce(body(\'Genehmigung_von_TrainingslehrerIn\')?[\'responseSummary\'], \'—\')}</p>' +
            '<p>Details und Nachbesserung (falls möglich) siehst du in der Förderkurse-App.</p>'
    },
    'E-Mail_an_Schülerin_(V2)_1': {
        subject: 'Förderkurs abgelehnt (Koordination)',
        body:
            '<p>Guten Tag @{triggerBody()?[\'Author/DisplayName\']}!</p>' +
            '<p>Dein Antrag auf einen Förderkurs wurde von der Koordination abgelehnt.</p>' +
            '<p><strong>Hinweis der Koordination:</strong><br>@{items(\'For_each_1\')?[\'comments\']}</p>' +
            '<p>Den Status siehst du in der Förderkurse-App. Bei Fragen wende dich bitte an die Koordination deiner Schule.</p>'
    }
};

let updated = 0;
walk(def.properties.definition.actions, (name, action) => {
    const spec = mails[name];
    if (!spec || !action?.inputs?.parameters) return;
    const p = action.inputs.parameters;
    if (!Object.prototype.hasOwnProperty.call(p, 'emailMessage/Subject')) return;
    p['emailMessage/Subject'] = spec.subject;
    p['emailMessage/Body'] = spec.body;
    updated += 1;
});

def.properties.definition.metadata.clientLastModifiedTime = new Date().toISOString();
fs.writeFileSync(defPath, JSON.stringify(def, null, 2) + '\n');
console.log('Updated mail actions:', updated);

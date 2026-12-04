/**
 * Welle E: Förderkurse PA-Definition härten (Vor-Status, Kalender nur bei Terminen).
 * Einmalig / idempotent auf definition.json anwenden.
 */
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const defPath = path.join(
    root,
    'assets/power-automate/foerderkurse/Microsoft.Flow/flows/e2a91c84-7b3f-4d2e-9a15-6c8d0f4e2b71/definition.json'
);

const SITE = 'https://placeholder.sharepoint.com/sites/MS365-Foerderkurse';
const TABLE = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';

function getItem(name, idExpr) {
    return {
        runAfter: {},
        type: 'OpenApiConnection',
        inputs: {
            parameters: {
                dataset: SITE,
                table: TABLE,
                id: idExpr
            },
            host: {
                apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline',
                connectionName: 'shared_sharepointonline',
                operationId: 'GetItem'
            },
            authentication: "@parameters('$authentication')"
        },
        metadata: {
            operationMetadataId: 'welle-e-' + name.toLowerCase()
        }
    };
}

function statusValue(actionName) {
    return `@coalesce(body('${actionName}')?['Status']?['Value'], body('${actionName}')?['Status'])`;
}

function kalenderValue(actionName) {
    return `@coalesce(body('${actionName}')?['KalenderStatus']?['Value'], body('${actionName}')?['KalenderStatus'], 'offen')`;
}

function terminate(name, runAfter) {
    return {
        runAfter,
        type: 'Terminate',
        inputs: { runStatus: 'Succeeded' },
        metadata: { operationMetadataId: 'welle-e-term-' + name }
    };
}

function compose(name, inputs, runAfter) {
    return {
        runAfter,
        type: 'Compose',
        inputs,
        metadata: { operationMetadataId: 'welle-e-compose-' + name }
    };
}

function wrapTerminChain(bedActions, n, createKey) {
    const beginKey = 'Beginnzeit_Termin_' + n;
    const endKey = 'Endezeit_Termin_' + n;
    const create = createKey;
    const begin = bedActions[beginKey];
    const end = bedActions[endKey];
    const createAct = bedActions[create];
    if (!begin || !end || !createAct) {
        throw new Error('Missing termin chain ' + n);
    }
    // Condition: TerminNStart not empty → run convert+create; else skip
    const ifName = 'Termin_' + n + '_vorhanden';
    delete bedActions[beginKey];
    delete bedActions[endKey];
    delete bedActions[create];

    begin.runAfter = {};
    end.runAfter = { [beginKey]: ['Succeeded'] };
    createAct.runAfter = { [endKey]: ['Succeeded'] };

    bedActions[ifName] = {
        runAfter: {
            Trainingslehrer_hat_genehmigt: ['Succeeded']
        },
        type: 'If',
        expression: {
            and: [
                {
                    not: {
                        equals: [
                            `@coalesce(body('Aktueller_Stand_vor_TL')?['Termin${n}Start'], body('Trainingslehrer_hat_genehmigt')?['Termin${n}Start'], '')`,
                            ''
                        ]
                    }
                }
            ]
        },
        actions: {
            [beginKey]: begin,
            [endKey]: end,
            [create]: createAct
        },
        else: {
            actions: {
                ['Hinweis_kein_Termin_' + n]: compose(
                    'kein-termin-' + n,
                    `Kein Termin ${n} – Kalendereintrag übersprungen (1–n).`,
                    {}
                )
            }
        },
        metadata: { operationMetadataId: 'welle-e-if-termin-' + n }
    };
}

const def = JSON.parse(fs.readFileSync(defPath, 'utf8'));
const rootActions = def.properties.definition.actions;
const condition = rootActions.Condition;
const approveBranch = condition.actions;

// --- Approval details: mention App + TermineJson ---
const koordApproval = rootActions.Genehmigung_von_Koordination;
koordApproval.inputs.parameters['WebhookApprovalCreationInput/details'] =
    'Hallo!\n\nEin neuer Foerderkurs wurde von @{triggerBody()?[\'Author\']?[\'DisplayName\']} angefragt:\n\nKlasse: @{triggerBody()?[\'Klasse\']}\nAnzahl Personen: @{triggerBody()?[\'AnzahlTeilnehmende\']}\nFach: @{triggerBody()?[\'Fach\']}\nFach-Lehrer:in: @{triggerBody()?[\'FachlehrerName\']} - @{triggerBody()?[\'FachlehrerEmail\']}\nTraining bei: @{triggerBody()?[\'TrainingslehrerName\']}\nTermine (Wunsch, auch TermineJson/App-Kalender): T1 @{triggerBody()?[\'Termin1Start\']} | T2 @{triggerBody()?[\'Termin2Start\']} | T3 @{triggerBody()?[\'Termin3Start\']}\n\n1) Liste prüfen, Trainingslehrer:in setzen (App oder SharePoint).\n2) Hier in Approvals genehmigen ODER in der Förderkurse-App entscheiden (Doppelweg: SharePoint-Status gewinnt).\n\nErst nach Koordination-OK geht es an die Trainingslehrer:in.';

const tlApproval = approveBranch.Genehmigung_von_TrainingslehrerIn;
tlApproval.inputs.parameters['WebhookApprovalCreationInput/details'] =
    'Hallo!\nEs wurde eine Anfrage für einen Foerderkurs im Fach @{body(\'Koordination_hat_genehmigt\')?[\'Fach\']} von der Klasse @{body(\'Koordination_hat_genehmigt\')?[\'Klasse\']} erstellt.\n\nWunschtermine (Spiegel Termin1–3; vollständige Liste in TermineJson / App):\nTermin 1: @{body(\'Koordination_hat_genehmigt\')?[\'Termin1Start\']}\nTermin 2: @{body(\'Koordination_hat_genehmigt\')?[\'Termin2Start\']}\nTermin 3: @{body(\'Koordination_hat_genehmigt\')?[\'Termin3Start\']}\n\n1) Termine in der Förderkurse-App prüfen/anpassen (1–n).\n2) Hier genehmigen ODER in der App bestätigen. SharePoint-Status gewinnt; Kalender nur wenn noch nicht gesendet.\n\nAblehnen, wenn der Kurs nicht machbar ist.';

// --- Re-read + status guard before Koordination patch ---
const koordPatch = approveBranch.Koordination_hat_genehmigt;
const tlWait = approveBranch.Genehmigung_von_TrainingslehrerIn;
const tlCond = approveBranch.Bedingung;
const beenden2 = approveBranch.Beenden_2;

delete approveBranch.Koordination_hat_genehmigt;
delete approveBranch.Genehmigung_von_TrainingslehrerIn;
delete approveBranch.Bedingung;
delete approveBranch.Beenden_2;

approveBranch.Aktueller_Stand_vor_Koord = getItem(
    'Aktueller_Stand_vor_Koord',
    "@triggerBody()?['ID']"
);

koordPatch.runAfter = {};
tlWait.runAfter = { Koordination_hat_genehmigt: ['Succeeded'] };
tlCond.runAfter = { Genehmigung_von_TrainingslehrerIn: ['Succeeded'] };

approveBranch.Status_noch_offen_fuer_Koordination = {
    runAfter: { Aktueller_Stand_vor_Koord: ['Succeeded'] },
    type: 'If',
    expression: {
        or: [
            {
                equals: [statusValue('Aktueller_Stand_vor_Koord'), 'beantragt']
            },
            {
                equals: [statusValue('Aktueller_Stand_vor_Koord'), 'nachforderung']
            }
        ]
    },
    actions: {
        Koordination_hat_genehmigt: koordPatch,
        Genehmigung_von_TrainingslehrerIn: tlWait,
        Bedingung: tlCond,
        Beenden_2: {
            ...beenden2,
            runAfter: { Bedingung: ['Succeeded'] }
        }
    },
    else: {
        actions: {
            Hinweis_App_bereits_entschieden_Koord: compose(
                'app-koord',
                "@concat('Koordinations-Patch übersprungen – aktueller Status: ', coalesce(body('Aktueller_Stand_vor_Koord')?['Status']?['Value'], body('Aktueller_Stand_vor_Koord')?['Status'], '?'), ' (vermutlich App/Approvals Doppelweg).')",
                {}
            ),
            Beenden_noop_Koord: terminate('noop-koord', {
                Hinweis_App_bereits_entschieden_Koord: ['Succeeded']
            })
        }
    },
    metadata: { operationMetadataId: 'welle-e-if-koord-status' }
};

// --- Reject branch: only if still open ---
const rejectPatch = condition.else.actions.Element_ablehnen_behalten;
const forEach1 = condition.else.actions.For_each_1;
const beendenReject = condition.else.actions.Beenden;
delete condition.else.actions.Element_ablehnen_behalten;
delete condition.else.actions.For_each_1;
delete condition.else.actions.Beenden;

condition.else.actions.Aktueller_Stand_vor_Koord_Ablehnung = getItem(
    'Aktueller_Stand_vor_Koord_Ablehnung',
    "@triggerBody()?['ID']"
);
condition.else.actions.Status_noch_ablehnbar_Koordination = {
    runAfter: { Aktueller_Stand_vor_Koord_Ablehnung: ['Succeeded'] },
    type: 'If',
    expression: {
        or: [
            {
                equals: [statusValue('Aktueller_Stand_vor_Koord_Ablehnung'), 'beantragt']
            },
            {
                equals: [statusValue('Aktueller_Stand_vor_Koord_Ablehnung'), 'nachforderung']
            }
        ]
    },
    actions: {
        Element_ablehnen_behalten: { ...rejectPatch, runAfter: {} },
        For_each_1: {
            ...forEach1,
            runAfter: { Element_ablehnen_behalten: ['Succeeded'] }
        },
        Beenden: {
            ...beendenReject,
            runAfter: { For_each_1: ['Succeeded'] }
        }
    },
    else: {
        actions: {
            Hinweis_Ablehnung_ueberfluessig_Koord: compose(
                'reject-skip-koord',
                'Ablehnung übersprungen – Status bereits weiter (App/PA Doppelweg).',
                {}
            ),
            Beenden_noop_Koord_Reject: terminate('noop-koord-reject', {
                Hinweis_Ablehnung_ueberfluessig_Koord: ['Succeeded']
            })
        }
    },
    metadata: { operationMetadataId: 'welle-e-if-koord-reject' }
};

// --- TL approve branch: re-read, status/kalender guards, termin conditions ---
const bed = tlCond.actions;
const tlPatch = bed.Trainingslehrer_hat_genehmigt;
const listCompose = bed.ListeSchueler_aus_Text;
const listSet = bed.An_Arrayvariable_setzen;
const mailS = bed['E-Mail_an_Schülerin_(V2)'];
const mailT = bed['E-Mail_an_Trainingslehrer_(V2)'];

// Extract termin chains before clearing
wrapTerminChain(bed, 1, 'Termin_1_erstellen');
wrapTerminChain(bed, 2, 'Termin_2_erstellen');
wrapTerminChain(bed, 3, 'Termin_erstellen_(V4)_2');

const t1 = bed.Termin_1_vorhanden;
const t2 = bed.Termin_2_vorhanden;
const t3 = bed.Termin_3_vorhanden;
delete bed.Termin_1_vorhanden;
delete bed.Termin_2_vorhanden;
delete bed.Termin_3_vorhanden;
delete bed.Trainingslehrer_hat_genehmigt;
delete bed.ListeSchueler_aus_Text;
delete bed.An_Arrayvariable_setzen;
delete bed['E-Mail_an_Schülerin_(V2)'];
delete bed['E-Mail_an_Trainingslehrer_(V2)'];

// KalenderStatus nicht mehr im Genehmigt-Patch erzwingen – eigener Schritt
delete tlPatch.inputs.parameters['item/KalenderStatus/Value'];
tlPatch.runAfter = { An_Arrayvariable_setzen: ['Succeeded'] };

listCompose.runAfter = {};
listSet.runAfter = { ListeSchueler_aus_Text: ['Succeeded'] };

bed.Aktueller_Stand_vor_TL = {
    ...getItem('Aktueller_Stand_vor_TL', "@triggerBody()?['ID']"),
    runAfter: {}
};

bed.Status_noch_koordinator_ok = {
    runAfter: { Aktueller_Stand_vor_TL: ['Succeeded'] },
    type: 'If',
    expression: {
        and: [
            {
                equals: [statusValue('Aktueller_Stand_vor_TL'), 'koordinator_ok']
            }
        ]
    },
    actions: {
        ListeSchueler_aus_Text: listCompose,
        An_Arrayvariable_setzen: listSet,
        Trainingslehrer_hat_genehmigt: tlPatch,
        Termin_1_vorhanden: t1,
        Termin_2_vorhanden: t2,
        Termin_3_vorhanden: t3,
        Kalender_markieren_wenn_Termine: {
            runAfter: {
                Termin_1_vorhanden: ['Succeeded', 'Skipped'],
                Termin_2_vorhanden: ['Succeeded', 'Skipped'],
                Termin_3_vorhanden: ['Succeeded', 'Skipped']
            },
            type: 'If',
            expression: {
                or: [
                    {
                        not: {
                            equals: [
                                "@coalesce(body('Aktueller_Stand_vor_TL')?['Termin1Start'], '')",
                                ''
                            ]
                        }
                    },
                    {
                        not: {
                            equals: [
                                "@coalesce(body('Aktueller_Stand_vor_TL')?['Termin2Start'], '')",
                                ''
                            ]
                        }
                    },
                    {
                        not: {
                            equals: [
                                "@coalesce(body('Aktueller_Stand_vor_TL')?['Termin3Start'], '')",
                                ''
                            ]
                        }
                    }
                ]
            },
            actions: {
                KalenderStatus_gesendet: {
                    runAfter: {},
                    type: 'OpenApiConnection',
                    inputs: {
                        parameters: {
                            dataset: SITE,
                            table: TABLE,
                            id: "@triggerBody()?['ID']",
                            'item/KalenderStatus/Value': 'gesendet',
                            'item/Status/Value': 'genehmigt',
                            'item/Title':
                                "@coalesce(triggerBody()?['Title'], concat('Foerderkurs ', coalesce(triggerBody()?['Klasse'], ''), ' – ', coalesce(triggerBody()?['Fach'], '')))"
                        },
                        host: {
                            apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline',
                            connectionName: 'shared_sharepointonline',
                            operationId: 'PatchItem'
                        },
                        authentication: "@parameters('$authentication')"
                    },
                    metadata: { operationMetadataId: 'welle-e-kalender-gesendet' }
                }
            },
            else: {
                actions: {
                    Hinweis_keine_Termine_fuer_Kalender: compose(
                        'no-cal',
                        'Genehmigt ohne Kalendereinladung – keine Termin1–3 gesetzt (weitere Termine ggf. nur in TermineJson/App-ICS).',
                        {}
                    )
                }
            },
            metadata: { operationMetadataId: 'welle-e-if-kalender' }
        },
        'E-Mail_an_Schülerin_(V2)': {
            ...mailS,
            runAfter: {
                Kalender_markieren_wenn_Termine: ['Succeeded']
            }
        },
        'E-Mail_an_Trainingslehrer_(V2)': {
            ...mailT,
            runAfter: {
                Kalender_markieren_wenn_Termine: ['Succeeded']
            }
        }
    },
    else: {
        actions: {
            Hinweis_TL_noop: compose(
                'tl-noop',
                `@concat('TL-Patch/Kalender übersprungen – Status=', coalesce(body('Aktueller_Stand_vor_TL')?['Status']?['Value'], '?'), ', KalenderStatus=', ${kalenderValue('Aktueller_Stand_vor_TL').replace(/^@/, '')})`,
                {}
            ),
            Beenden_noop_TL: terminate('noop-tl', { Hinweis_TL_noop: ['Succeeded'] })
        }
    },
    metadata: { operationMetadataId: 'welle-e-if-tl-status' }
};

// Fix else compose - kalenderValue returns @expr, can't nest like that. Simplify:
bed.Status_noch_koordinator_ok.else.actions.Hinweis_TL_noop.inputs =
    "@concat('TL-Patch/Kalender übersprungen – Status=', coalesce(body('Aktueller_Stand_vor_TL')?['Status']?['Value'], body('Aktueller_Stand_vor_TL')?['Status'], '?'), ', KalenderStatus=', coalesce(body('Aktueller_Stand_vor_TL')?['KalenderStatus']?['Value'], body('Aktueller_Stand_vor_TL')?['KalenderStatus'], 'offen'), ' (Doppelweg/Idempotenz).')";

// Also: if already genehmigt but kalender offen — optional path skipped for simplicity (App ICS).

// TL reject guard
const tlElse = tlCond.else.actions;
const tlReject = tlElse.Element_TL_ablehnen;
const tlRejectMail = tlElse['E-Mail_senden_(V2)_2'];
const tlRejectEnd = tlElse.Beenden_1;
delete tlElse.Element_TL_ablehnen;
delete tlElse['E-Mail_senden_(V2)_2'];
delete tlElse.Beenden_1;

tlElse.Aktueller_Stand_vor_TL_Ablehnung = getItem(
    'Aktueller_Stand_vor_TL_Ablehnung',
    "@triggerBody()?['ID']"
);
tlElse.Status_noch_ablehnbar_TL = {
    runAfter: { Aktueller_Stand_vor_TL_Ablehnung: ['Succeeded'] },
    type: 'If',
    expression: {
        and: [
            {
                equals: [statusValue('Aktueller_Stand_vor_TL_Ablehnung'), 'koordinator_ok']
            }
        ]
    },
    actions: {
        Element_TL_ablehnen: { ...tlReject, runAfter: {} },
        'E-Mail_senden_(V2)_2': {
            ...tlRejectMail,
            runAfter: { Element_TL_ablehnen: ['Succeeded'] }
        },
        Beenden_1: {
            ...tlRejectEnd,
            runAfter: { 'E-Mail_senden_(V2)_2': ['Succeeded'] }
        }
    },
    else: {
        actions: {
            Hinweis_TL_Ablehnung_ueberfluessig: compose(
                'tl-reject-skip',
                'TL-Ablehnung übersprungen – Status nicht mehr koordinator_ok.',
                {}
            ),
            Beenden_noop_TL_Reject: terminate('noop-tl-reject', {
                Hinweis_TL_Ablehnung_ueberfluessig: ['Succeeded']
            })
        }
    },
    metadata: { operationMetadataId: 'welle-e-if-tl-reject' }
};

// Extra: skip calendar when KalenderStatus already gesendet even if status still koordinator_ok (edge)
// Covered by: if App set genehmigt+gesendet, Status_noch_koordinator_ok fails → noop. Good.
// If App set genehmigt without gesendet, PA TL approval later won't patch — OK (status not koordinator_ok).

def.properties.displayName = 'Foerderkurse - Genehmigungsprozess (Hybrid v2)';
def.properties.definition.metadata.clientLastModifiedTime = new Date().toISOString();

fs.writeFileSync(defPath, JSON.stringify(def, null, 2) + '\n', 'utf8');
console.log('Patched', defPath);

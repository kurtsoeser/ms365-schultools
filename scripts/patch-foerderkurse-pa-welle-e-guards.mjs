import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const defPath = path.join(
    path.dirname(fileURLToPath(import.meta.url)),
    '..',
    'assets/power-automate/foerderkurse/Microsoft.Flow/flows/e2a91c84-7b3f-4d2e-9a15-6c8d0f4e2b71/definition.json'
);

const def = JSON.parse(fs.readFileSync(defPath, 'utf8'));
const tl =
    def.properties.definition.actions.Condition.actions.Status_noch_offen_fuer_Koordination.actions
        .Bedingung.actions.Status_noch_koordinator_ok;

const statusExpr =
    "@coalesce(body('Aktueller_Stand_vor_TL')?['Status']?['Value'], body('Aktueller_Stand_vor_TL')?['Status'])";
const kalExpr =
    "@coalesce(body('Aktueller_Stand_vor_TL')?['KalenderStatus']?['Value'], body('Aktueller_Stand_vor_TL')?['KalenderStatus'], 'offen')";

tl.expression = {
    and: [
        { equals: [statusExpr, 'koordinator_ok'] },
        { not: { equals: [kalExpr, 'gesendet'] } }
    ]
};

tl.actions.Kalender_markieren_wenn_Termine.expression = {
    and: [
        {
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
        { not: { equals: [kalExpr, 'gesendet'] } }
    ]
};

fs.writeFileSync(defPath, JSON.stringify(def, null, 2) + '\n');
console.log('KalenderStatus guards applied');

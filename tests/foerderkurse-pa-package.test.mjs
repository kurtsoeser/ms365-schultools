import { describe, it, expect } from 'vitest';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const base = path.join(root, 'assets/power-automate/foerderkurse');
const FLOW_ID = 'e2a91c84-7b3f-4d2e-9a15-6c8d0f4e2b71';

describe('foerderkurse PA package', () => {
    it('manifest lists APIs, connections and flow with dependsOn', () => {
        const man = JSON.parse(fs.readFileSync(path.join(base, 'manifest.json'), 'utf8'));
        const flow = man.resources[FLOW_ID];
        expect(flow).toBeTruthy();
        expect(flow.type).toBe('Microsoft.Flow/flows');
        expect(Array.isArray(flow.dependsOn)).toBe(true);
        expect(flow.dependsOn.length).toBeGreaterThanOrEqual(6);
        flow.dependsOn.forEach((id) => {
            expect(man.resources[id], 'missing resource ' + id).toBeTruthy();
        });
        const connections = Object.values(man.resources).filter(
            (r) => r.type === 'Microsoft.PowerApps/apis/connections'
        );
        expect(connections.length).toBe(3);
    });

    it('apisMap and connectionsMap align with manifest resource ids', () => {
        const man = JSON.parse(fs.readFileSync(path.join(base, 'manifest.json'), 'utf8'));
        const apis = JSON.parse(
            fs.readFileSync(
                path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'apisMap.json'),
                'utf8'
            )
        );
        const cons = JSON.parse(
            fs.readFileSync(
                path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'connectionsMap.json'),
                'utf8'
            )
        );
        Object.values(apis).forEach((id) => expect(man.resources[id]).toBeTruthy());
        Object.values(cons).forEach((id) => expect(man.resources[id]).toBeTruthy());
        expect(apis.shared_sharepointonline).toBeTruthy();
        expect(apis.shared_approvals).toBeTruthy();
        expect(apis.shared_office365).toBeTruthy();
    });

    it('definition id matches asset folder and has connectionReferences', () => {
        const def = JSON.parse(
            fs.readFileSync(
                path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'definition.json'),
                'utf8'
            )
        );
        expect(def.name).toBe(FLOW_ID);
        expect(def.properties.connectionReferences.shared_sharepointonline).toBeTruthy();
        expect(def.properties.connectionReferences.shared_approvals).toBeTruthy();
        expect(def.properties.connectionReferences.shared_office365).toBeTruthy();
    });

    it('definition uses new list schema without personal names', () => {
        const raw = fs.readFileSync(
            path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'definition.json'),
            'utf8'
        );
        expect(raw).not.toMatch(/genehmigtvonKarin/i);
        expect(raw).not.toMatch(/Zemina/i);
        expect(raw).not.toMatch(/Karin/i);
        expect(raw).not.toMatch(/Trainingslehrer_x003a_in/);
        expect(raw).toMatch(/item\/Status\/Value/);
        expect(raw).not.toMatch(/"item\/Status":/);
        expect(raw).toMatch(/Genehmigung_von_Koordination/);
        expect(raw).toMatch(/Koordination_hat_genehmigt/);
        expect(raw).toMatch(/TrainingslehrerEmail/);
        expect(raw).toMatch(/Termin1Start/);
    });

    it('Expression actions have valid kind', () => {
        const def = JSON.parse(
            fs.readFileSync(
                path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'definition.json'),
                'utf8'
            )
        );
        const expressions = [];
        function walk(actions) {
            if (!actions) return;
            for (const [name, action] of Object.entries(actions)) {
                if (action.type === 'Expression') {
                    expressions.push({ name, kind: action.kind });
                }
                walk(action.actions);
                walk(action.else && action.else.actions);
            }
        }
        walk(def.properties.definition.actions);
        expect(expressions.length).toBeGreaterThanOrEqual(6);
        for (const e of expressions) {
            expect(e.kind, e.name + ' missing kind').toBeTruthy();
        }
        expect(expressions.some((e) => e.name === 'Endezeit_Termin_1' && e.kind === 'ConvertTimeZone')).toBe(
            true
        );
    });

    it('every PatchItem has Title and Status/Value (SharePoint OpenAPI)', () => {
        const def = JSON.parse(
            fs.readFileSync(
                path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'definition.json'),
                'utf8'
            )
        );
        const patches = [];
        function walk(actions) {
            if (!actions) return;
            for (const [name, action] of Object.entries(actions)) {
                if (action?.inputs?.host?.operationId === 'PatchItem') {
                    patches.push({ name, params: action.inputs.parameters || {} });
                }
                walk(action.actions);
                walk(action.else && action.else.actions);
            }
        }
        walk(def.properties.definition.actions);
        expect(patches.length).toBeGreaterThanOrEqual(4);
        for (const p of patches) {
            expect(p.params['item/Title'], p.name + ' missing item/Title').toBeTruthy();
            expect(p.params['item/Status/Value'], p.name + ' missing Status/Value').toBeTruthy();
            expect(p.params['item/Status'], p.name + ' must not use bare item/Status').toBeUndefined();
        }
    });

    it('Welle F: polished mail subjects without typos', () => {
        const raw = fs.readFileSync(
            path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'definition.json'),
            'utf8'
        );
        expect(raw).toMatch(/Förderkurs genehmigt/);
        expect(raw).toMatch(/Förderkurs fixiert/);
        expect(raw).toMatch(/Förderkurs abgelehnt \(Koordination\)/);
        expect(raw).toMatch(/Förderkurs abgelehnt \(Trainingslehrer/);
        expect(raw).toMatch(/Förderkurse-App/);
        expect(raw).not.toMatch(/vom der angefragten/);
        expect(raw).not.toMatch(/hältst \./);
    });

    it('Welle G: HTML-Mails + formatierte Termine + Kalender aus SharePoint-Stand', () => {
        const raw = fs.readFileSync(
            path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'definition.json'),
            'utf8'
        );
        expect(raw).toMatch(/font-family:Segoe UI/);
        expect(raw).toMatch(/dd\.MM\.yyyy HH:mm/);
        expect(raw).toMatch(/convertTimeZone\([^]*?'UTC',\s*'W\. Europe Standard Time'/);
        expect(raw).toMatch(/body\('Aktueller_Stand_vor_TL'\)\?\['Termin1Start'\]/);
        expect(raw).toMatch(/TeilnehmendeEmails/);
        expect(raw).toMatch(/Termine aus SharePoint/);
        // Kalenderzeiten nicht mehr aus dem Patch-/Approval-Body ohne Listenfelder
        expect(raw).not.toMatch(
            /Beginnzeit_Termin_1[\s\S]{0,400}body\('Trainingslehrer_hat_genehmigt'\)\?\['Termin1Start'\]/
        );
    });

    it('Welle E: GetItem guards, status checks, termin conditions, no personal names', () => {
        const raw = fs.readFileSync(
            path.join(base, 'Microsoft.Flow/flows', FLOW_ID, 'definition.json'),
            'utf8'
        );
        const def = JSON.parse(raw);
        expect(def.properties.displayName).toMatch(/Hybrid/i);
        expect(raw).toMatch(/Aktueller_Stand_vor_Koord/);
        expect(raw).toMatch(/Aktueller_Stand_vor_TL/);
        expect(raw).toMatch(/Status_noch_offen_fuer_Koordination/);
        expect(raw).toMatch(/Status_noch_koordinator_ok/);
        expect(raw).toMatch(/Termin_1_vorhanden/);
        expect(raw).toMatch(/Termin_2_vorhanden/);
        expect(raw).toMatch(/Termin_3_vorhanden/);
        expect(raw).toMatch(/KalenderStatus_gesendet/);
        expect(raw).toMatch(/TermineJson/);
        expect(raw).toMatch(/Doppelweg/);
        expect(raw).not.toMatch(/Karin|Zemina/i);

        const gets = [];
        function walk(actions) {
            if (!actions) return;
            for (const action of Object.values(actions)) {
                if (action?.inputs?.host?.operationId === 'GetItem') gets.push(action);
                walk(action.actions);
                walk(action.else && action.else.actions);
            }
        }
        walk(def.properties.definition.actions);
        expect(gets.length).toBeGreaterThanOrEqual(4);
    });
});

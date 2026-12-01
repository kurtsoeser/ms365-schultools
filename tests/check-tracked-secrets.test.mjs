import { execSync } from 'node:child_process';
import { describe, expect, it } from 'vitest';
import { scanText } from '../scripts/check-tracked-secrets.mjs';

describe('check-tracked-secrets', () => {
    it('repositoryweiter Check besteht im aktuellen versionierten Bestand', () => {
        expect(() => {
            execSync('node scripts/check-tracked-secrets.mjs', {
                cwd: process.cwd(),
                stdio: 'pipe'
            });
        }).not.toThrow();
    }, 15000);

    it('erkennt einen nicht-leeren Secret-Wert', () => {
        const value = ['live', 'credential', 'R7x9Q2'].join('-');
        const findings = scanText(`const config = { apiKey: '${value}' };`, 'example.js');

        expect(findings).toEqual([
            { file: 'example.js', line: 1, kind: 'non-empty-secret-field' }
        ]);
    });

    it('ignoriert einen leeren functionKey', () => {
        expect(scanText("window.API = { functionKey: '' };", 'config.js')).toEqual([]);
    });

    it('prüft alle functionKeys und meldet den zweiten nicht-leeren Wert', () => {
        const value = ['live', 'function', 'M8p4K1'].join('-');
        const findings = scanText(
            ["functionKey: '',", `functionKey: '${value}'`].join('\n'),
            'config.js'
        );

        expect(findings).toEqual([
            { file: 'config.js', line: 2, kind: 'non-empty-secret-field' }
        ]);
    });

    it('behandelt GUID und Client-ID nicht als Secret', () => {
        const content = [
            "clientId: '11111111-1111-4111-8111-111111111111',",
            "tenantId: '22222222-2222-4222-8222-222222222222'"
        ].join('\n');

        expect(scanText(content, 'ids.js')).toEqual([]);
    });

    it('akzeptiert dokumentierte synthetische Testwerte', () => {
        const content = [
            "functionKey: 'test-key-abc',",
            "password: 'Temp-123!',",
            "adminKey: 'dev-admin-key-change-me'"
        ].join('\n');

        expect(scanText(content, 'fixture.json')).toEqual([]);
    });

    it('erkennt Private-Key-Marker ohne den Wert auszugeben', () => {
        const marker = ['-----BEGIN', 'PRIVATE KEY-----'].join(' ');
        const findings = scanText(marker, 'fixture.pem');

        expect(findings).toEqual([
            { file: 'fixture.pem', line: 1, kind: 'private-key-marker' }
        ]);
    });

    it('erkennt einen eindeutigen Credential in einer Connection String', () => {
        const key = ['Account', 'Key=liveKey9Q7X2', ';EndpointSuffix=core.windows.net'].join('');
        const findings = scanText(`DefaultEndpointsProtocol=https;${key}`, 'settings.json');

        expect(findings).toEqual([
            { file: 'settings.json', line: 1, kind: 'connection-string-credential' }
        ]);
    });

    it('erkennt nicht-leere Credentials in Deployment-Konfigurationen', () => {
        const value = ['deploy', 'credential', 'Q8r2M7'].join('-');
        const yaml = scanText(`apiKey: ${value}`, 'workflow.yml');
        const powershell = scanText(`$env:CLIENT_SECRET = '${value}'`, 'deploy.ps1');

        expect(yaml).toEqual([
            { file: 'workflow.yml', line: 1, kind: 'non-empty-secret-field' }
        ]);
        expect(powershell).toEqual([
            { file: 'deploy.ps1', line: 1, kind: 'non-empty-secret-field' }
        ]);
    });
});

import { describe, expect, it } from 'vitest';
import { collectHtmlAssetPaths } from '../scripts/verify-live-build.mjs';

describe('Live-Build-Verifikation', () => {
    it('sammelt lokale HTML-Assets und ignoriert externe Ziele', () => {
        const paths = collectHtmlAssetPaths(`
            <script src="/assets/app-123.js?v=1"></script>
            <link href="/assets/app-123.css" rel="stylesheet">
            <img src="../shared/logo.png">
            <a href="/tools/detail.html">Details</a>
            <a href="https://example.com/external.js">Extern</a>
        `, 'tools/index.html');

        expect(paths).toEqual([
            '/assets/app-123.css',
            '/assets/app-123.js',
            '/shared/logo.png'
        ]);
    });
});

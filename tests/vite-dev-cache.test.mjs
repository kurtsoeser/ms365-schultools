import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

describe('Vite development origin', () => {
    it('uses one strict localhost origin without response caching', () => {
        const config = readFileSync(new URL('../vite.config.js', import.meta.url), 'utf8');
        const pkg = JSON.parse(
            readFileSync(new URL('../package.json', import.meta.url), 'utf8')
        );

        expect(pkg.scripts.dev).toContain('--host localhost');
        expect(pkg.scripts.dev).toContain('--port 5174');
        expect(pkg.scripts.dev).toContain('--strictPort');
        expect(config).toContain("'Cache-Control': 'no-store, no-cache, must-revalidate'");
        expect(config).toContain('strictPort: true');
        expect(config).toContain('headers: devNoStoreHeaders');
    });
});

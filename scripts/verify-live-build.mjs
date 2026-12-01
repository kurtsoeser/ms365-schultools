import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export function collectHtmlAssetPaths(html, pagePath = 'index.html') {
    const source = String(html || '');
    const pageDir = path.posix.dirname(String(pagePath || 'index.html').replace(/\\/g, '/'));
    const paths = new Set();
    for (const match of source.matchAll(/\b(?:src|href)=["']([^"'#]+)["']/gi)) {
        const value = match[1].trim();
        if (!value || /^(?:https?:|data:|blob:|mailto:|tel:|javascript:)/i.test(value)) continue;
        const withoutQuery = value.split(/[?#]/, 1)[0];
        if (!withoutQuery || withoutQuery.endsWith('.html')) continue;
        let normalized;
        try {
            normalized = withoutQuery.startsWith('/')
                ? decodeURIComponent(new URL(withoutQuery, 'https://verify.invalid').pathname)
                : `/${path.posix.normalize(path.posix.join(pageDir, withoutQuery))}`;
        } catch {
            continue;
        }
        if (normalized.startsWith('/../') || normalized === '/..') continue;
        paths.add(normalized);
    }
    return [...paths].sort();
}

export function collectBuildAssetPaths(distDir) {
    const root = path.resolve(distDir);
    const paths = new Set(['/app-build.json']);

    function visit(current) {
        for (const entry of fs.readdirSync(current, { withFileTypes: true })) {
            const absolute = path.join(current, entry.name);
            if (entry.isDirectory()) {
                visit(absolute);
                continue;
            }
            if (!entry.isFile() || path.extname(entry.name).toLowerCase() !== '.html') continue;
            const relative = path.relative(root, absolute).replace(/\\/g, '/');
            for (const assetPath of collectHtmlAssetPaths(fs.readFileSync(absolute, 'utf8'), relative)) {
                const localPath = path.join(root, assetPath.replace(/^\/+/, ''));
                if (fs.existsSync(localPath) && fs.statSync(localPath).isFile()) paths.add(assetPath);
            }
        }
    }

    visit(root);
    return [...paths].sort();
}

export async function verifyLiveBuild(origin, assetPaths, concurrency = 12) {
    const base = new URL(String(origin || '').trim());
    const queue = [...assetPaths];
    const failures = [];
    let completed = 0;

    async function worker() {
        while (queue.length) {
            const assetPath = queue.shift();
            const url = new URL(assetPath, base);
            url.searchParams.set('deploy-verify', String(Date.now()));
            const controller = new AbortController();
            const timeout = setTimeout(() => controller.abort(), 30000);
            try {
                const response = await fetch(url, {
                    method: 'HEAD',
                    redirect: 'follow',
                    cache: 'no-store',
                    signal: controller.signal
                });
                if (!response.ok) failures.push(`${response.status} ${assetPath}`);
            } catch (error) {
                failures.push(`FETCH ${assetPath}: ${error instanceof Error ? error.message : String(error)}`);
            } finally {
                clearTimeout(timeout);
            }
            completed += 1;
        }
    }

    await Promise.all(Array.from({ length: Math.min(concurrency, queue.length) }, worker));
    return { checked: completed, failures };
}

async function main() {
    const origin = process.env.VERIFY_LIVE_ORIGIN || process.argv[2];
    const distDir = process.env.VERIFY_LIVE_DIST || process.argv[3] || 'dist';
    if (!origin) throw new Error('Live-Origin fehlt (VERIFY_LIVE_ORIGIN oder erstes Argument).');
    const assetPaths = collectBuildAssetPaths(distDir);
    const result = await verifyLiveBuild(origin, assetPaths);
    if (result.failures.length) {
        throw new Error(`Live-Build unvollständig (${result.failures.length}/${result.checked}):\n${result.failures.join('\n')}`);
    }
    console.log(`Live-Build vollständig: ${result.checked} referenzierte Assets erreichbar.`);
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
    main().catch((error) => {
        console.error(error instanceof Error ? error.message : error);
        process.exitCode = 1;
    });
}

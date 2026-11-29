import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { writeAppBuildInfo } from './app-build-info.mjs';
import { injectCspMeta } from './csp-policy.mjs';

const projectRoot = path.resolve(process.cwd());
const distRoot = path.resolve(projectRoot, 'dist');
const PUBLISHABLE_CONFIG_FLAG = 'window.MS365_PUBLISHABLE_BUILD = true;\n';
const DEPLOY_CONFIG_STUB =
  '/** Publizierbare Konfiguration; beim Deploy mit API-Endpunkten überschreibbar. */\n' +
  'window.MS365_CONFIG_DEPLOY = window.MS365_CONFIG_DEPLOY || {};\n';

/**
 * Ergänzt den Vite-`dist/`-Output um alles, was die MPA beim statischen Hosting
 * noch braucht, Vite aber nicht (oder nicht vollständig) mitschreibt:
 * - `src/**`: HTML verweist auf `src/shared/...` und Tool-Module ohne Bundling
 *   (`<script src="...">` ohne `type="module"` bleiben externe Pfade).
 * - Root-`app.css`: u. a. `ms365-schooltool.html` nutzt weiter `href="app.css"`
 *   (nicht die gehashte `/assets/app-*.css` aus anderen Entry-HTMLs).
 * - Publizierbare `ms365-config*.js` / `app.js`: gleicher Grund — nicht in den
 *   Rollup-Bundle gezogen, müssen neben den HTML-Dateien liegen. Lokale
 *   Konfiguration bleibt ausschließlich in der Entwicklungsumgebung.
 * - `vendor/**`: Browser-Bibliotheken aus npm (scripts/vendor-libs.mjs), die
 *   Seiten und ungebündelte Module unter derselben Origin laden.
 * - `assets/power-automate/**`: Flow-Vorlagen (definition.json) für Setup-ZIP –
 *   werden per fetch von tools/*-setup.html geladen; ohne Copy → 404 live.
 * - `assets/sokrates/**`, `assets/srdp/**`, `assets/kursteam-templates/**`: Import-Vorlagen.
 * - `ms365-schooltool.html`: kanonische Datei aus dem Repo-Root nach `dist/`
 *   kopieren (Redirect/MSAL/mode-Map), damit der Build nicht von einer älteren
 *   Vorlage abweicht. Sie läuft nicht durch Vite, deshalb setzen wir das
 *   CSP-Meta-Tag hier.
 * - `README.md`: optional für Deployment-Artefakte.
 * - `app-build.json`: Zeitpunkt dieses Produktions-Builds (Fußzeilen-Stempel).
 */

async function exists(p) {
  try {
    await fs.access(p);
    return true;
  } catch {
    return false;
  }
}

async function copyFileToDist(relFile) {
  const src = path.resolve(projectRoot, relFile);
  const dst = path.resolve(distRoot, relFile);
  if (!(await exists(src))) return;
  await fs.mkdir(path.dirname(dst), { recursive: true });
  await fs.copyFile(src, dst);
}

export function createPublishableMs365Config(source) {
  const text = String(source || '');
  return text.startsWith(PUBLISHABLE_CONFIG_FLAG)
    ? text
    : PUBLISHABLE_CONFIG_FLAG + text;
}

async function copyPublishableMs365Config() {
  const src = path.resolve(projectRoot, 'ms365-config.js');
  const dst = path.resolve(distRoot, 'ms365-config.js');
  if (!(await exists(src))) return;
  await fs.mkdir(path.dirname(dst), { recursive: true });
  await fs.writeFile(dst, createPublishableMs365Config(await fs.readFile(src, 'utf8')), 'utf8');
}

async function copyDirToDist(relDir) {
  const src = path.resolve(projectRoot, relDir);
  const dst = path.resolve(distRoot, relDir);
  if (!(await exists(src))) return;
  await fs.mkdir(path.dirname(dst), { recursive: true });
  await fs.cp(src, dst, { recursive: true });
}

const LOCAL_ONLY_BASENAMES = new Set([
  'ms365-config.local.js',
  '.ftp-credentials.local',
  '.admin-key.local.txt',
  'local.settings.json'
]);

export async function assertNoLocalOnlyFiles(root = distRoot) {
  const offenders = [];

  async function visit(dir) {
    let entries;
    try {
      entries = await fs.readdir(dir, { withFileTypes: true });
    } catch (error) {
      if (error.code === 'ENOENT') return;
      throw error;
    }

    for (const entry of entries) {
      const absolute = path.resolve(dir, entry.name);
      const relative = path.relative(root, absolute);
      if (entry.isDirectory()) {
        await visit(absolute);
        continue;
      }

      const isDotEnv =
        /^\.env(?:\..+)?$/i.test(entry.name) &&
        !/^\.env(?:\.local)?\.example$/i.test(entry.name);
      if (LOCAL_ONLY_BASENAMES.has(entry.name) || isDotEnv) {
        offenders.push(relative);
      }
    }
  }

  await visit(root);
  if (offenders.length) {
    throw new Error(
      `dist enthält lokale Konfigurationsdateien: ${offenders.join(', ')}. ` +
      'Lokale Secrets dürfen nicht in ein publizierbares Build-Artefakt kopiert werden.'
    );
  }
}

export async function main() {
  if (!(await exists(distRoot))) {
    throw new Error('dist/ fehlt – zuerst `vite build` ausführen.');
  }

  await assertNoLocalOnlyFiles();

  // Nur Dateien, die im Repo-Root existieren (Shared-Module liegen unter `src/`
  // und werden mit `copyDirToDist('src')` mitkopiert).
  const rootFiles = [
    'ms365-schooltool.html',
    'app.css',
    'app.js',
    'ms365-config.js',
    'ms365-config.example.js',
    'ms365-config.local.example.js',
    'access-config.js',
    'access-config.example.js',
    'README.md'
  ];

  for (const f of rootFiles) {
    if (f === 'ms365-config.js') {
      await copyPublishableMs365Config();
    } else {
      await copyFileToDist(f);
    }
  }

  await fs.writeFile(
    path.resolve(distRoot, 'ms365-config.deploy.js'),
    DEPLOY_CONFIG_STUB,
    'utf8'
  );

  // Roh kopierte Seite: gleiche Content-Security-Policy wie die Vite-Seiten.
  {
    const redirectPage = path.resolve(distRoot, 'ms365-schooltool.html');
    if (await exists(redirectPage)) {
      const html = await fs.readFile(redirectPage, 'utf8');
      await fs.writeFile(redirectPage, injectCspMeta(html), 'utf8');
    }
  }

  await copyDirToDist('src');
  if (!(await exists(path.resolve(projectRoot, 'vendor/vendor-manifest.json')))) {
    throw new Error('vendor/ fehlt – zuerst `node scripts/vendor-libs.mjs` ausführen (macht `npm run build` automatisch).');
  }
  await copyDirToDist('vendor');
  await copyDirToDist('assets/sokrates');
  await copyDirToDist('assets/srdp');
  await copyDirToDist('assets/power-automate');
  await copyDirToDist('assets/kursteam-templates');
  // Vite legt public/ bereits nach dist/; Tenant-Configs sicherstellen
  {
    const src = path.resolve(projectRoot, 'public/stammdaten-portal-tenants');
    const dst = path.resolve(distRoot, 'stammdaten-portal-tenants');
    if (await exists(src)) {
      await fs.mkdir(path.dirname(dst), { recursive: true });
      await fs.cp(src, dst, { recursive: true });
    }
  }
  // Marketing-Landing parallel zur App erreichbar (Fußzeilen-Link)
  await copyDirToDist('landing');
  await assertNoLocalOnlyFiles();
  await writeAppBuildInfo(distRoot);
}

const isMain =
  process.argv[1] &&
  path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);

if (isMain) {
  await main();
}

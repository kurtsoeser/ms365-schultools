/**
 * Multirollen-/Multi-Viewport-Testbatterie fuer die statische MPA.
 *
 * Usage:
 *   node scripts/test-battery.mjs --mode=smoke
 *   node scripts/test-battery.mjs --mode=visual
 *   node scripts/test-battery.mjs --mode=live
 *   node scripts/test-battery.mjs --mode=all
 */
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import fsPromises from 'node:fs/promises';
import path from 'node:path';
import { chromium } from 'playwright';
import { SCREEN_PERSONAS } from './landing-screens-data.mjs';
import { evaluateRolePresence, summarizeQuality } from './test-battery-quality.mjs';

const manualVisualFindings = {
  'it/dash-it': [
    'Mobile-Befund: Der Schul-IT-Kontext ist oben sichtbar, aber Einrichtungsstatus und Neuigkeiten nehmen viel Platz ein.',
    'Desktop-Befund: Die Startseite enthält viele parallele IT-Bereiche; die wichtigste nächste Aufgabe ist nicht priorisiert.'
  ],
  'it/stammdaten': [
    'Desktop-Befund: Die Stammdaten-Seite bietet klare Tabs, aber der IT-Kontext und der Schreibmodus wirken weniger prominent als das Inhaltsraster.'
  ],
  'direktion/fr-direktion': [
    'Desktop-Befund: Status, Dauer, Kategorie und KV sind in der Liste klar scannbar.',
    'Mobile-Befund: Die Tabellenzeile wird gestapelt; Filter benötigen viel vertikalen Platz, die nächste Zeile bleibt gut lesbar.'
  ],
  'verwaltung/elternbrief': [
    'Desktop/Mobile-Befund: „Nächster Schritt“ und „Neu anlegen“ priorisieren den Alltag klar.'
  ],
  'lehrer/dash-lehrer': [
    'Desktop/Mobile-Befund: Der Lehrer-Portal-Einstieg ist übersichtlich, einzelne leere Statuskarten führen aber zu viel Platz ohne klare Handlungsaufforderung.'
  ],
  'schueler/fr-schueler': [
    'Mobile-Befund: Eigener Antrag und Status sind klar getrennt; der leere Zustand bietet direkt „Antrag stellen“ und „Kalender“.'
  ]
};

const ROOT = path.resolve(process.cwd());
const DIST_ROOT = path.join(ROOT, 'dist');
const PORT = Number(process.env.TEST_BATTERY_PORT || 4181);
const PREVIEW_ORIGIN = `http://localhost:${PORT}`;
const LIVE_ORIGIN = (process.env.TEST_BATTERY_LIVE_BASE || 'http://localhost:5174').replace(/\/$/, '');
const modeArg = process.argv.slice(2).find((arg) => arg.startsWith('--mode='));
const MODE = modeArg ? modeArg.slice('--mode='.length) : 'all';
const ORIGIN = MODE === 'live' ? LIVE_ORIGIN : PREVIEW_ORIGIN;
const runStamp = new Date().toISOString().replace(/[:.]/g, '-');
const OUT_ROOT = path.join(ROOT, 'test-results', 'multiview', runStamp);

if (!['smoke', 'visual', 'live', 'all'].includes(MODE)) {
  throw new Error(`Unbekannter Modus: ${MODE}`);
}

const fixture = JSON.parse(
  await fsPromises.readFile(
    path.join(ROOT, 'tests', 'e2e', 'test-battery-fixture.json'),
    'utf8'
  )
);

await fsPromises.mkdir(OUT_ROOT, { recursive: true });

async function listPages(dir, out = []) {
  for (const entry of await fsPromises.readdir(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    const rel = path.relative(DIST_ROOT, full).replace(/\\/g, '/');
    if (entry.isDirectory()) {
      if (/^(landing|assets|src|vendor)$/.test(rel)) continue;
      await listPages(full, out);
    } else if (entry.name.endsWith('.html')) {
      out.push(rel);
    }
  }
  return out;
}

async function waitForServer(origin) {
  for (let i = 0; i < 60; i += 1) {
    try {
      const response = await fetch(`${origin}/index.html`);
      if (response.ok) return;
    } catch {
      // Server startet noch.
    }
    await new Promise((resolve) => setTimeout(resolve, 250));
  }
  throw new Error(`Server antwortet nicht auf ${origin}`);
}

function initScript() {
  try {
    localStorage.setItem('ms365-theme-v1', 'light');
    localStorage.setItem('ms365-brand-v1', 'teal');
    localStorage.setItem('ms365-onboarding-welcome-v1', 'seen');
    localStorage.setItem('ms365-dashboard-setup-dismissed-v1', '1');
    localStorage.setItem('ms365-lehrer-welcome-v1', 'seen');
    const tourDone = JSON.stringify({
      v: 1,
      phase: 'skipped',
      step: 0,
      updatedAt: Date.now()
    });
    localStorage.setItem('ms365-it-first-run-v1', tourDone);
    localStorage.setItem('ms365-lehrer-first-run-v1', tourDone);
    localStorage.setItem('ms365-it-first-run-chip-dismiss-v1', '1');
    localStorage.setItem('ms365-lehrer-first-run-chip-dismiss-v1', '1');
    sessionStorage.setItem('ms365-access-granted-v1', '1');
    window.confirm = () => false;
    window.alert = () => {};
  } catch {
    // Der Browserkontext kann Seiten laden, ohne dass Storage verfuegbar ist.
  }
}

async function clearOverlays(page) {
  await page.evaluate(() => {
    document
      .querySelectorAll(
        [
          '.ms365-license-gate',
          '.ms365-onboarding-overlay',
          '.ms365-pin-gate',
          '.ms365-auth-required',
          '.auth-required-overlay',
          '[data-ms365-login-modal]',
          '.toast',
          '.fr-toast',
          '.sa-toast',
          '.akt-toast',
          '.ms365-toast',
          '.ms365-it-first-run-chip',
          '.ms365-lehrer-portal-setup-banner',
          '#ms365LehrerPortalSetupBanner',
          '.dash-setup-banner',
          '[class*=\"spotlight\"]',
          '[class*=\"product-tour\"]',
          '[class*=\"tour-overlay\"]'
        ].join(',')
      )
      .forEach((element) => element.remove());
    document.querySelectorAll('[role=\"status\"]').forEach((element) => {
      const text = String(element.textContent || '');
      if (/Demo-Ansicht|Demo SJ|Paket geladen|Konto wird gelesen/i.test(text)) {
        element.remove();
      }
    });
  }).catch(() => {});
}

async function collectQuality(page) {
  return page.evaluate(() => {
    const visible = (element) => {
      if (!(element instanceof HTMLElement)) return false;
      const style = window.getComputedStyle(element);
      const rect = element.getBoundingClientRect();
      return style.display !== 'none'
        && style.visibility !== 'hidden'
        && rect.width > 2
        && rect.height > 2;
    };

    const text = String(document.body?.innerText || '').replace(/\s+/g, ' ').trim();
    const headings = [...document.querySelectorAll('h1, h2')]
      .filter(visible)
      .map((element) => String(element.innerText || element.textContent || '').replace(/\s+/g, ' ').trim())
      .filter(Boolean)
      .slice(0, 8);
    const navLabels = [...document.querySelectorAll('nav a, nav button, [role="navigation"] a, [role="navigation"] button')]
      .filter(visible)
      .map((element) => String(element.innerText || '').replace(/\s+/g, ' ').trim())
      .filter(Boolean)
      .slice(0, 30);
    const primaryActions = [...document.querySelectorAll('button, a[href], [role="button"]')]
      .filter((element) => {
        if (!visible(element)) return false;
        const style = window.getComputedStyle(element);
        const rect = element.getBoundingClientRect();
        if (rect.top > window.innerHeight * 1.5) return false;
        return style.cursor === 'pointer'
          || element.matches('[class*="primary"], [class*="btn-primary"], [type="submit"]');
      })
      .map((element) => String(element.innerText || element.getAttribute('aria-label') || '').replace(/\s+/g, ' ').trim())
      .filter(Boolean)
      .slice(0, 20);

    return {
      text,
      textLength: text.length,
      mainHeading: headings[0] || '',
      headings,
      navLabels: [...new Set(navLabels)],
      visiblePrimaryActions: [...new Set(primaryActions)],
      visiblePrimaryActionCount: [...new Set(primaryActions)].length,
      loginRequired: /Anmeldung erforderlich|Mit Microsoft anmelden/i.test(text),
      pageOverflow: document.documentElement.scrollWidth > window.innerWidth + 2
    };
  }).catch(() => ({
    text: '',
    textLength: 0,
    mainHeading: '',
    headings: [],
    navLabels: [],
    visiblePrimaryActions: [],
    visiblePrimaryActionCount: 0,
    loginRequired: false,
    pageOverflow: false
  }));
}

async function clickFirst(page, labels) {
  for (const label of labels) {
    const locator = page.getByRole('button', { name: label, exact: false }).first();
    if (await locator.count()) {
      if (await locator.isVisible().catch(() => false)) {
        await locator.click({ timeout: 4000 }).catch(() => {});
        return true;
      }
    }
  }
  return false;
}

function attachDiagnostics(page, record, origin = ORIGIN) {
  page.on('pageerror', (error) => {
    const stack = String(error?.stack || error?.message || error)
      .split('\n')
      .slice(0, 4)
      .join(' | ')
      .slice(0, 700);
    record.pageErrors.push(stack);
  });
  page.on('console', (message) => {
    if (message.type() === 'error') {
      record.consoleErrors.push(message.text().slice(0, 500));
    }
  });
  page.on('response', (response) => {
    if (response.url().startsWith(origin) && response.status() >= 400) {
      record.httpErrors.push(`${response.status()} ${response.url().slice(origin.length)}`);
    }
  });
}

async function runSmoke(browser, origin = PREVIEW_ORIGIN) {
  const pages = (await listPages(DIST_ROOT)).sort();
  const context = await browser.newContext({
    viewport: fixture.viewports.desktop
  });
  await context.addInitScript(initScript);
  const results = [];
  const queue = [...pages];
  const workers = Array.from({ length: 6 }, async () => {
    for (let rel = queue.shift(); rel; rel = queue.shift()) {
      const record = {
        mode: 'smoke',
        persona: 'unlogged',
        id: `smoke-${rel}`,
        label: rel,
        route: `/${rel}`,
        status: 'passed',
        pageErrors: [],
        consoleErrors: [],
        httpErrors: [],
        warnings: [],
        screenshots: []
      };
      const page = await context.newPage();
      attachDiagnostics(page, record, origin);
      try {
        await page.goto(`${origin}/${rel}`, { waitUntil: 'load', timeout: 30000 });
        await page.waitForTimeout(1000);
        await clearOverlays(page);
        const bodyLength = await page.evaluate(
          () => String(document.body?.innerText || '').trim().length
        );
        if (bodyLength < 40) record.warnings.push(`Sehr wenig sichtbaren Text (${bodyLength} Zeichen)`);
        if (record.pageErrors.length) record.status = 'failed';
        if (record.httpErrors.length) record.status = 'failed';
      } catch (error) {
        record.status = 'failed';
        record.pageErrors.push(`Laden fehlgeschlagen: ${String(error?.message || error).slice(0, 300)}`);
      }
      await page.close();
      results.push(record);
    }
  });
  await Promise.all(workers);
  await context.close();
  results.sort((a, b) => a.route.localeCompare(b.route));
  return results;
}

async function prepareVisualPage(page, prepare) {
  await page.waitForTimeout(500);
  await clearOverlays(page);

  if (prepare === 'demo-click') {
    await clickFirst(page, ['Demo laden', 'Demo-Daten', 'Demo']);
  } else if (prepare === 'eb') {
    await page.waitForTimeout(700);
  } else if (prepare === 'krank') {
    await clickFirst(page, ['Demo laden', 'Demo']);
  } else if (prepare === 'ausgaben') {
    await clickFirst(page, ['Demo laden', 'Demo']);
  }

  await page.waitForTimeout(700);
  await clearOverlays(page);
  await page.evaluate(() => window.scrollTo(0, 0)).catch(() => {});
}

async function runVisual(browser, origin = PREVIEW_ORIGIN) {
  const results = [];
  for (const persona of SCREEN_PERSONAS) {
    const personaFixture = fixture.personas.find((entry) => entry.id === persona.id) || {
      id: persona.id,
      expectedText: [],
      forbiddenText: []
    };
    const context = await browser.newContext({
      viewport: { width: 1440, height: 900 },
      deviceScaleFactor: 1
    });
    await context.addInitScript(initScript);
    for (const [shotIndex, shot] of persona.screens.entries()) {
      const record = {
        mode: 'visual',
        persona: persona.id,
        id: shot.id,
        label: `${persona.label}: ${shot.label}`,
        route: shot.captureUrl,
        status: 'passed',
        pageErrors: [],
        consoleErrors: [],
        httpErrors: [],
        warnings: [],
        screenshots: [],
        observations: {},
        findings: [],
        reviewNeeded: true
      };
      const page = await context.newPage();
      attachDiagnostics(page, record, origin);
      try {
        await page.goto(`${origin}${shot.captureUrl}`, {
          waitUntil: 'load',
          timeout: 30000
        });
        await page.waitForTimeout(800);
        await prepareVisualPage(page, shot.prepare || 'basic');
        const quality = await collectQuality(page);
        const personaRootRoute =
          /^\/(index|tenant)\.html/.test(shot.captureUrl);
        const roleResult = personaRootRoute
          ? evaluateRolePresence(personaFixture, quality.text)
          : { expectedFound: [], expectedMissing: [], forbiddenFound: [] };
        const qualityState = {
          ...quality,
          pageErrorCount: record.pageErrors.length,
          httpErrorCount: record.httpErrors.length
        };
        record.observations = {
          mainHeading: quality.mainHeading,
          headings: quality.headings,
          navLabels: quality.navLabels,
          primaryActions: quality.visiblePrimaryActions,
          loginRequired: quality.loginRequired,
          pageOverflow: quality.pageOverflow,
          roleResult
        };
        record.findings = summarizeQuality(qualityState, roleResult);
        if (!record.findings.length) {
          record.findings.push(
            'Keine automatisierten Auffälligkeiten – Workflow, Verständlichkeit und Interaktion bleiben manuell zu prüfen.'
          );
        }
        record.findings.push(
          ...((personaFixture.reviewChecklist || []).map((item) => `Qualitätscheck: ${item}`))
        );
        const manualFindings =
          manualVisualFindings[`${persona.id}/${shot.id}`]
          || manualVisualFindings[shot.id]
          || [];
        record.findings.push(...manualFindings);
        if (record.pageErrors.length || record.httpErrors.length) {
          record.status = 'failed';
        } else if (
          quality.loginRequired
          || quality.pageOverflow
          || roleResult.forbiddenFound.length
          || roleResult.expectedMissing.length
        ) {
          record.status = 'review';
        } else {
          record.status = 'review';
        }

        const screenshotRel = path.join(
          persona.id,
          shot.file
        ).replace(/\\/g, '/');
        const screenshotPath = path.join(OUT_ROOT, screenshotRel);
        await fsPromises.mkdir(path.dirname(screenshotPath), { recursive: true });
        await page.screenshot({
          path: screenshotPath,
          type: 'png',
          fullPage: false
        });
        record.screenshots.push(screenshotRel);
        if (shotIndex === 0) {
          const mobilePage = await context.newPage();
          await mobilePage.setViewportSize(fixture.viewports.mobile);
          try {
            await mobilePage.goto(`${origin}${shot.captureUrl}`, {
              waitUntil: 'load',
              timeout: 30000
            });
            await mobilePage.waitForTimeout(800);
            await prepareVisualPage(mobilePage, shot.prepare || 'basic');
            const mobileRel = path.join(
              persona.id,
              `${shot.id}-mobile.png`
            ).replace(/\\/g, '/');
            const mobilePath = path.join(OUT_ROOT, mobileRel);
            await mobilePage.screenshot({
              path: mobilePath,
              type: 'png',
              fullPage: false
            });
            record.screenshots.push(mobileRel);
          } finally {
            await mobilePage.close();
          }
        }
        const stat = await fsPromises.stat(screenshotPath);
        if (stat.size < 40 * 1024) {
          record.warnings.push(`Screenshot wirkt sehr klein (${Math.round(stat.size / 1024)} KB)`);
        }
        if (record.pageErrors.length) record.status = 'failed';
        if (record.httpErrors.length) record.status = 'failed';
      } catch (error) {
        record.status = 'failed';
        record.pageErrors.push(`Visual-Test fehlgeschlagen: ${String(error?.message || error).slice(0, 300)}`);
        const fallbackRel = path.join(persona.id, `${shot.id}-error.png`).replace(/\\/g, '/');
        const fallbackPath = path.join(OUT_ROOT, fallbackRel);
        await fsPromises.mkdir(path.dirname(fallbackPath), { recursive: true });
        await page.screenshot({ path: fallbackPath, type: 'png' }).catch(() => {});
        record.screenshots.push(fallbackRel);
      }
      await page.close();
      results.push(record);
    }
    await context.close();
  }
  return results;
}

async function runLive(browser, origin = LIVE_ORIGIN) {
  const results = [];
  const authDir = path.join(ROOT, '.auth');
  await fsPromises.mkdir(authDir, { recursive: true });

  for (const persona of fixture.personas) {
    const storagePath = path.join(authDir, persona.storageState);
    if (!fs.existsSync(storagePath)) {
      results.push({
        mode: 'live',
        persona: persona.id,
        id: `live-${persona.id}`,
        label: `${persona.label}: Live-Session`,
        route: persona.liveRoutes[0] || '/index.html',
        status: 'skipped',
        pageErrors: [],
        consoleErrors: [],
        httpErrors: [],
        warnings: [`Keine Playwright-Session unter .auth/${persona.storageState}`],
        screenshots: []
      });
      continue;
    }

    const context = await browser.newContext({
      viewport: fixture.viewports.desktop,
      storageState: storagePath
    });
    await context.addInitScript(initScript);
    for (const route of persona.liveRoutes) {
      const record = {
        mode: 'live',
        persona: persona.id,
        id: `live-${persona.id}-${route.replace(/[^a-z0-9]+/gi, '-').replace(/^-|-$/g, '')}`,
        label: `${persona.label}: ${route}`,
        route,
        status: 'review',
        pageErrors: [],
        consoleErrors: [],
        httpErrors: [],
        warnings: [],
        screenshots: [],
        observations: {},
        findings: [],
        reviewNeeded: true
      };
      const page = await context.newPage();
      attachDiagnostics(page, record, origin);
      try {
        await page.goto(`${origin}${route}`, { waitUntil: 'load', timeout: 30000 });
        await page.waitForTimeout(1200);
        await clearOverlays(page);
        const quality = await collectQuality(page);
        const personaRootRoute =
          /^\/(index|tenant)\.html/.test(route);
        const roleResult = personaRootRoute
          ? evaluateRolePresence(persona, quality.text)
          : { expectedFound: [], expectedMissing: [], forbiddenFound: [] };
        record.observations = {
          mainHeading: quality.mainHeading,
          headings: quality.headings,
          navLabels: quality.navLabels,
          primaryActions: quality.visiblePrimaryActions,
          loginRequired: quality.loginRequired,
          pageOverflow: quality.pageOverflow,
          roleResult
        };
        const qualityState = {
          ...quality,
          pageErrorCount: record.pageErrors.length,
          httpErrorCount: record.httpErrors.length
        };
        record.findings = summarizeQuality(qualityState, roleResult);
        if (!record.findings.length) {
          record.findings.push(
            'Live-Seite technisch erreichbar – Workflow, Berechtigung und Datenbereich bleiben manuell zu prüfen.'
          );
        }
        record.findings.push(
          ...((persona.reviewChecklist || []).map((item) => `Qualitätscheck: ${item}`))
        );
        if (quality.loginRequired) {
          record.status = 'failed';
          record.warnings.push('Die bestehende Playwright-Sitzung ist abgelaufen oder unzulässig.');
        }
        if (quality.textLength < 40) {
          record.status = 'failed';
          record.warnings.push(`Sehr wenig sichtbaren Text (${quality.textLength} Zeichen)`);
        }
        if (record.pageErrors.length || record.httpErrors.length) record.status = 'failed';

        const screenshotRel = path.join(
          'live',
          persona.id,
          `${record.id}.png`
        ).replace(/\\/g, '/');
        const screenshotPath = path.join(OUT_ROOT, screenshotRel);
        await fsPromises.mkdir(path.dirname(screenshotPath), { recursive: true });
        await page.screenshot({ path: screenshotPath, type: 'png' });
        record.screenshots.push(screenshotRel);
      } catch (error) {
        record.status = 'failed';
        record.pageErrors.push(`Live-Test fehlgeschlagen: ${String(error?.message || error).slice(0, 300)}`);
      }
      await page.close();
      results.push(record);
    }
    await context.close();
  }
  return results;
}

function escapeHtml(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

async function writeReport(results) {
  await fsPromises.writeFile(
    path.join(OUT_ROOT, 'report.json'),
    JSON.stringify(
      {
        generatedAt: new Date().toISOString(),
        mode: MODE,
        origin: ORIGIN,
        summary: {
          total: results.length,
          passed: results.filter((r) => r.status === 'passed').length,
          failed: results.filter((r) => r.status === 'failed').length,
          review: results.filter((r) => r.status === 'review').length,
          skipped: results.filter((r) => r.status === 'skipped').length
        },
        results
      },
      null,
      2
    ),
    'utf8'
  );

  const summary = {
    passed: results.filter((r) => r.status === 'passed').length,
    failed: results.filter((r) => r.status === 'failed').length,
    review: results.filter((r) => r.status === 'review').length,
    skipped: results.filter((r) => r.status === 'skipped').length
  };

  const rows = results.map((result) => {
    const errors = [
      ...result.pageErrors.map((entry) => `JS: ${entry}`),
      ...result.httpErrors.map((entry) => `HTTP: ${entry}`),
      ...result.warnings.map((entry) => `Hinweis: ${entry}`)
    ];
    const findings = [
      ...errors,
      ...(result.findings || [])
    ];
    const observations = result.observations || {};
    const screenshot = result.screenshots[0];
    const findingText = findings.length
      ? `<ul>${findings.map((entry) => `<li>${escapeHtml(entry)}</li>`).join('')}</ul>`
      : 'Keine automatisierten Auffälligkeiten.';
    const observationText = [
      observations.mainHeading ? `Hauptüberschrift: ${observations.mainHeading}` : '',
      observations.primaryActions?.length
        ? `Hauptaktionen: ${observations.primaryActions.slice(0, 8).join(', ')}`
        : '',
      observations.navLabels?.length
        ? `Sichtbare Navigation: ${observations.navLabels.slice(0, 12).join(', ')}`
        : ''
    ].filter(Boolean).join('<br>');
    return `
      <tr>
        <td><span class="status ${escapeHtml(result.status)}">${escapeHtml(result.status)}</span></td>
        <td>${escapeHtml(result.mode)}</td>
        <td>${escapeHtml(result.persona)}</td>
        <td><strong>${escapeHtml(result.label)}</strong><br><code>${escapeHtml(result.route)}</code></td>
        <td>${findingText}</td>
        <td>${observationText || '—'}</td>
        <td>${screenshot ? `<a href="${escapeHtml(screenshot)}" target="_blank" rel="noreferrer"><img src="${escapeHtml(screenshot)}" alt="${escapeHtml(result.label)}" loading="lazy"></a>` : '—'}</td>
      </tr>`;
  }).join('');

  const html = `<!doctype html>
<html lang="de">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>MS365-Schul-Tools · Multirollen-Testbericht</title>
  <style>
    :root { color-scheme: light; font-family: system-ui, -apple-system, Segoe UI, sans-serif; }
    body { margin: 0; background: #f5f7fa; color: #17212b; }
    main { max-width: 1280px; margin: 0 auto; padding: 24px; }
    h1 { margin: 0 0 8px; }
    .summary { display: grid; grid-template-columns: repeat(4, minmax(120px, 180px)); gap: 12px; margin: 20px 0; }
    .card { background: white; border: 1px solid #dfe5ec; border-radius: 12px; padding: 16px; }
    .card strong { display: block; font-size: 28px; }
    table { width: 100%; border-collapse: collapse; background: white; border: 1px solid #dfe5ec; table-layout: fixed; }
    th, td { text-align: left; vertical-align: top; border-bottom: 1px solid #e8edf3; padding: 10px; }
    th { background: #edf3f7; }
    td { overflow-wrap: anywhere; }
    td ul { margin: 0; padding-left: 18px; }
    img { display: block; width: 100%; max-width: 420px; border: 1px solid #dfe5ec; border-radius: 8px; background: white; }
    code { font-size: 12px; overflow-wrap: anywhere; }
    .status { display: inline-block; border-radius: 999px; padding: 3px 8px; font-weight: 700; }
    .status.passed { background: #dff5e8; color: #17653a; }
    .status.failed { background: #fde0e0; color: #9b2525; }
    .status.review { background: #fff1c2; color: #805900; }
    .status.skipped { background: #edf0f4; color: #5e6875; }
  </style>
</head>
<body>
  <main>
    <h1>Multirollen-Testbericht</h1>
    <p>Modus: <strong>${escapeHtml(MODE)}</strong> · ${escapeHtml(results.length)} Prüfungen · ${escapeHtml(new Date().toISOString())}</p>
    <section class="summary">
      <div class="card"><span>Bestanden</span><strong>${summary.passed}</strong></div>
      <div class="card"><span>Fehlgeschlagen</span><strong>${summary.failed}</strong></div>
      <div class="card"><span>Qualitätsprüfung</span><strong>${summary.review}</strong></div>
      <div class="card"><span>Übersprungen</span><strong>${summary.skipped}</strong></div>
    </section>
    <table>
      <thead><tr><th>Status</th><th>Ebene</th><th>Persona</th><th>Prüfung</th><th>Befunde</th><th>Beobachtungen</th><th>Nachweis</th></tr></thead>
      <tbody>${rows}</tbody>
    </table>
  </main>
</body>
</html>`;

  await fsPromises.writeFile(path.join(OUT_ROOT, 'index.html'), html, 'utf8');

  const grouped = new Map();
  for (const result of results) {
    if (!grouped.has(result.persona)) grouped.set(result.persona, []);
    grouped.get(result.persona).push(result);
  }

  const markdown = [
    '# Multirollen-Qualitätsbericht',
    '',
    `Modus: ${MODE}`,
    `Erstellt: ${new Date().toISOString()}`,
    '',
    '## Zusammenfassung',
    '',
    `- Bestanden: ${summary.passed}`,
    `- Fehlgeschlagen: ${summary.failed}`,
    `- Qualitätsprüfung offen: ${summary.review}`,
    `- Übersprungen: ${summary.skipped}`,
    '',
    '## Personas',
    ''
  ];

  for (const [persona, personaResults] of grouped) {
    markdown.push(`### ${persona}`);
    markdown.push('');
    for (const result of personaResults) {
      markdown.push(`#### ${result.label}`);
      markdown.push('');
      markdown.push(`- Status: **${result.status}**`);
      markdown.push(`- Route: \`${result.route}\``);
      const resultFindings = [
        ...result.pageErrors.map((entry) => `JS: ${entry}`),
        ...result.httpErrors.map((entry) => `HTTP: ${entry}`),
        ...(result.findings || [])
      ];
      if (resultFindings.length) {
        for (const finding of resultFindings) {
          markdown.push(`- Befund: ${finding}`);
        }
      } else {
        markdown.push('- Befund: Keine automatisierten Auffälligkeiten.');
      }
      if (result.screenshots.length) {
        for (const screenshot of result.screenshots) {
          markdown.push(`- Screenshot: [${path.basename(screenshot)}](./${screenshot})`);
        }
      }
      markdown.push('');
    }
  }

  await fsPromises.writeFile(
    path.join(OUT_ROOT, 'report.md'),
    markdown.join('\n'),
    'utf8'
  );
}

async function main() {
  if (MODE !== 'smoke' && MODE !== 'visual' && MODE !== 'live' && MODE !== 'all') {
    throw new Error(`Unbekannter Modus: ${MODE}`);
  }
  const needsPreview = MODE === 'smoke' || MODE === 'visual' || MODE === 'all';
  const needsLive = MODE === 'live' || MODE === 'all';
  if (needsPreview && !fs.existsSync(DIST_ROOT)) {
    throw new Error('dist/ fehlt. Zuerst npm run build ausführen.');
  }

  let server = null;
  if (needsPreview) {
    server = spawn(
      process.execPath,
      ['node_modules/vite/bin/vite.js', 'preview', '--port', String(PORT), '--strictPort'],
      { cwd: ROOT, stdio: 'ignore' }
    );
  }
  let browser;
  const results = [];
  try {
    if (needsPreview) await waitForServer(PREVIEW_ORIGIN);
    if (needsLive) await waitForServer(LIVE_ORIGIN);
    browser = await chromium.launch({ headless: true });
    if (MODE === 'smoke' || MODE === 'all') {
      results.push(...await runSmoke(browser, PREVIEW_ORIGIN));
    }
    if (MODE === 'visual' || MODE === 'all') {
      results.push(...await runVisual(browser, PREVIEW_ORIGIN));
    }
    if (MODE === 'live' || MODE === 'all') {
      results.push(...await runLive(browser, LIVE_ORIGIN));
    }
  } finally {
    if (browser) await browser.close();
    if (server) server.kill();
  }

  await writeReport(results);
  const failed = results.filter((result) => result.status === 'failed').length;
  const skipped = results.filter((result) => result.status === 'skipped').length;
  console.log(
    `Testbatterie: ${results.length} Prüfungen, ${failed} Fehler, ${skipped} übersprungen`
  );
  console.log(`Bericht: ${path.join(OUT_ROOT, 'index.html')}`);
  if (failed > 0) process.exitCode = 1;
}

main().catch((error) => {
  console.error(error?.stack || error);
  process.exitCode = 1;
});

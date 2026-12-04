/**
 * Erstellt lokal eine Playwright-Session fuer einen Testaccount.
 * Login, MFA und Conditional Access erfolgen bewusst manuell im Browser.
 */
import fs from 'node:fs';
import fsPromises from 'node:fs/promises';
import path from 'node:path';
import readline from 'node:readline';
import { chromium } from 'playwright';

const ROOT = path.resolve(process.cwd());
const fixture = JSON.parse(
  await fsPromises.readFile(
    path.join(ROOT, 'tests', 'e2e', 'test-battery-fixture.json'),
    'utf8'
  )
);

const args = process.argv.slice(2);
function arg(name) {
  const found = args.find((entry) => entry.startsWith(`${name}=`));
  return found ? found.slice(name.length + 1) : '';
}

const personaId = arg('--persona');
const baseUrl = arg('--base-url') || process.env.TEST_BATTERY_BASE || 'http://localhost:5174';
const persona = fixture.personas.find((entry) => entry.id === personaId);

if (!persona) {
  console.error(
    `Unbekannte Persona "${personaId || ''}". Erlaubt: ${fixture.personas.map((entry) => entry.id).join(', ')}`
  );
  process.exit(1);
}

const authDir = path.join(ROOT, '.auth');
await fsPromises.mkdir(authDir, { recursive: true });
const target = path.join(authDir, persona.storageState);

const browser = await chromium.launch({ headless: false });
const context = await browser.newContext();
const page = await context.newPage();
await page.goto(`${baseUrl.replace(/\/$/, '')}/index.html`, {
  waitUntil: 'load',
  timeout: 30000
});

console.log(`Persona: ${persona.label}`);
console.log('Melden Sie das zugehoerige Demo-Konto manuell an, inklusive MFA sofern erforderlich.');
console.log('Schliessen Sie keine Browser-Warnung oder Consent-Karte, solange die Anmeldung nicht fertig ist.');
console.log('Die Sitzung wird erst nach Enter lokal in .auth gespeichert.');

const input = readline.createInterface({ input: process.stdin, output: process.stdout });
await new Promise((resolve) => input.question('Nach erfolgreicher Anmeldung Enter druecken: ', resolve));
input.close();

await context.storageState({ path: target });
console.log(`Session gespeichert: ${target}`);
console.log('Datei ist ueber .gitignore vom Commit ausgeschlossen.');

await browser.close();

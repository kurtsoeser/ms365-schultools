/**
 * Spiegelt IT-Landing-Screenshots nach public/release-notes/ für den Neuigkeiten-Beitrag.
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const srcDir = path.join(root, 'landing', 'assets', 'screens');
const destDir = path.join(root, 'public', 'release-notes');

const map = [
  ['dash-it.png', 'it-werkstatt.png'],
  ['einrichtung.png', 'it-schulprofil.png'],
  ['lehrer-tabelle.png', 'it-lehrer-tabelle.png'],
  ['schueler-tabelle.png', 'it-schueler-tabelle.png'],
  ['klassen.png', 'it-klassen.png'],
  ['verwaltung-stammdaten.png', 'it-verwaltung.png'],
  ['organigramm.png', 'it-organigramm.png']
];

fs.mkdirSync(destDir, { recursive: true });
let n = 0;
for (const [from, to] of map) {
  const src = path.join(srcDir, from);
  if (!fs.existsSync(src)) {
    console.warn('fehlt:', from);
    continue;
  }
  fs.copyFileSync(src, path.join(destDir, to));
  n += 1;
  console.log('  ', from, '→', to);
}
console.log('IT-Release-Screens gespiegelt:', n);

import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import {
  assertNoLocalOnlyFiles,
  createPublishableMs365Config
} from '../scripts/copy-static.mjs';

const createdDirectories = [];

afterEach(async () => {
  await Promise.all(
    createdDirectories.splice(0).map((dir) =>
      fs.rm(dir, { recursive: true, force: true })
    )
  );
});

async function tempDist() {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'ms365-copy-static-'));
  createdDirectories.push(dir);
  return dir;
}

describe('publizierbarer statischer Build', () => {
  it('weist eine lokale MS365-Konfiguration im dist-Artefakt zurück', async () => {
    const dist = await tempDist();
    await fs.writeFile(path.join(dist, 'ms365-config.local.js'), '// local config\n');

    await expect(assertNoLocalOnlyFiles(dist)).rejects.toThrow(
      'lokale Konfigurationsdateien'
    );
  });

  it('erlaubt versionierbare Konfigurationen und Vorlagen', async () => {
    const dist = await tempDist();
    await fs.writeFile(path.join(dist, 'ms365-config.js'), 'window.MS365 = {};\n');
    await fs.writeFile(path.join(dist, '.env.example'), 'API_URL=https://example.invalid\n');

    await expect(assertNoLocalOnlyFiles(dist)).resolves.toBeUndefined();
  });

  it('markiert nur die publizierbare Konfiguration für die Deploy-Datei', () => {
    const source = 'window.MS365_TEST = true;\n';

    expect(createPublishableMs365Config(source)).toBe(
      'window.MS365_PUBLISHABLE_BUILD = true;\n' + source
    );
  });
});

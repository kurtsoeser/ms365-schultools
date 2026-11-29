import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const SECRET_FIELD = String.raw`(?:functionKey|function_?key|clientSecret|client_?secret|apiKey|api_?key|accessToken|access_?token|refreshToken|refresh_?token|authToken|auth_?token|adminKey|admin_?key|password|passwd|ftp_pass|shared_?secret|link_?secret|connectionString|connection_?string|credentials?|secret|token)`;
const QUOTED_ASSIGNMENT =
  new RegExp(
    String.raw`(?:^|[{;,]\s*|\b(?:const|let|var)\s+|\$env:)(["']?)(${SECRET_FIELD})\1\s*[:=]\s*(["'])([^"'\r\n]*)\3`,
    'gi'
  );
const DOTENV_ASSIGNMENT =
  new RegExp(String.raw`^\s*(?:export\s+)?${SECRET_FIELD}\s*=\s*([^\s#][^#\r\n]*)$`, 'i');
const CONNECTION_STRING =
  /\b(?:AccountKey|SharedAccessKey|Password|Pwd|Sig)\s*=\s*([^;\s"'`<>]+)/gi;
const PRIVATE_KEY =
  /-----BEGIN (?:RSA |EC |OPENSSH |ENCRYPTED )?PRIVATE KEY-----/;
const CREDENTIAL_URL =
  /\b(?:https?|ftp|ftps|sftp):\/\/([^/\s:@]+):([^@\s/]+)@/gi;
const KNOWN_TOKEN =
  /\b(?:gh[pousr]_[A-Za-z0-9_]{20,}|npm_[A-Za-z0-9_]{20,}|sk_live_[A-Za-z0-9_-]{16,}|eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,})\b/g;
const UNQUOTED_CONFIG_ASSIGNMENT =
  new RegExp(
    String.raw`^\s*(?:-\s+)?["']?(${SECRET_FIELD})["']?\s*[:=]\s*([^\s#][^#\r\n]*)$`,
    'i'
  );

const GUID =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;

function trimQuoted(value) {
  const trimmed = String(value || '').trim();
  if (
    trimmed.length >= 2 &&
    ((trimmed.startsWith("'") && trimmed.endsWith("'")) ||
      (trimmed.startsWith('"') && trimmed.endsWith('"')))
  ) {
    return trimmed.slice(1, -1).trim();
  }
  return trimmed;
}

export function isDocumentedPlaceholder(value) {
  const normalized = trimQuoted(value);
  if (!normalized) return true;
  if (
    normalized === '…' ||
    normalized === '...' ||
    /^<(?:[^>]+)>$/.test(normalized) ||
    /^\[[^\]]+\]$/.test(normalized) ||
    /^https?:\/\//i.test(normalized) ||
    GUID.test(normalized) ||
    /^(?:process\.env|import\.meta\.env|\$\{?)/i.test(normalized)
  ) {
    return true;
  }
  return (
    /^(?:x+|key|token|secret|password|change-?me|replace-?me|placeholder|redacted|dummy|fake|test|example)$/i.test(
      normalized
    ) ||
    /^(?:ja|nein|true|false|yes|no)$/i.test(normalized) ||
    /(?:change-?me|replace-?me|placeholder|dummy|redacted|should-never-appear|not-a-real-secret|synthetic|fiktiv)/i.test(
      normalized
    ) ||
    /^(?:test|unit-test|demo|temp|sample|dev|dein)[-_. ]/i.test(normalized) ||
    /(?:unit-secret|-unit-secret$)/i.test(normalized) ||
    /^(?:s3cret|school-link-secret)$/i.test(normalized) ||
    normalized.includes('example.com') ||
    normalized.includes('example.org')
  );
}

function isEnvironmentFile(file) {
  const base = path.basename(file).toLowerCase();
  return (
    base === '.env' ||
    base.startsWith('.env.') ||
    base.includes('credentials.local.example') ||
    base.endsWith('.properties')
  );
}

function isPlainConfigFile(file) {
  return (
    isEnvironmentFile(file) ||
    /\.(?:ya?ml|ps1|sh|ini|toml|properties)$/i.test(file)
  );
}

function isConnectionStringLine(line) {
  return (
    /DefaultEndpointsProtocol\s*=.*AccountKey\s*=|AccountName\s*=.*AccountKey\s*=/i.test(line) ||
    /SharedAccessSignature\s*=.+;/i.test(line) ||
    /(?:Server|Host|Endpoint)\s*=.*(?:Password|Pwd)\s*=/i.test(line)
  );
}

function isPrivateKeyPatternDefinition(line) {
  return /(?:\.match|\.test|RegExp|String\.raw)\s*\(|\/-----BEGIN/i.test(line);
}

function addFinding(findings, file, lineNumber, kind) {
  const key = `${file}\0${lineNumber}\0${kind}`;
  if (!findings.some((finding) => finding.key === key)) {
    findings.push({ key, file, line: lineNumber, kind });
  }
}

export function scanText(content, file = '<inline>') {
  const findings = [];
  const lines = String(content || '').split(/\r\n|\n|\r/);

  lines.forEach((line, index) => {
    const lineNumber = index + 1;

    if (PRIVATE_KEY.test(line) && !isPrivateKeyPatternDefinition(line)) {
      addFinding(findings, file, lineNumber, 'private-key-marker');
    }

    for (const _match of line.matchAll(KNOWN_TOKEN)) {
      addFinding(findings, file, lineNumber, 'token-literal');
    }

    for (const match of line.matchAll(CREDENTIAL_URL)) {
      const credential = `${match[1]}:${match[2]}`;
      if (!isDocumentedPlaceholder(match[2]) && !isDocumentedPlaceholder(credential)) {
        addFinding(findings, file, lineNumber, 'credential-in-url');
      }
    }

    if (isConnectionStringLine(line)) {
      for (const match of line.matchAll(CONNECTION_STRING)) {
        if (!isDocumentedPlaceholder(match[1])) {
          addFinding(findings, file, lineNumber, 'connection-string-credential');
        }
      }
    }

    for (const match of line.matchAll(QUOTED_ASSIGNMENT)) {
      const field = match[2];
      const value = match[4];
      const genericField = /^(?:token|secret)$/i.test(field);
      const genericValue = genericField && value.trim().length < 20;
      if (!genericValue && !isDocumentedPlaceholder(value)) {
        addFinding(findings, file, lineNumber, 'non-empty-secret-field');
      }
    }

    if (isPlainConfigFile(file)) {
      const dotenv = line.match(DOTENV_ASSIGNMENT);
      if (dotenv && !isDocumentedPlaceholder(dotenv[1])) {
        addFinding(findings, file, lineNumber, 'non-empty-secret-field');
      } else {
        const config = line.match(UNQUOTED_CONFIG_ASSIGNMENT);
        if (config && !isDocumentedPlaceholder(config[2])) {
          addFinding(findings, file, lineNumber, 'non-empty-secret-field');
        }
      }
    }
  });

  return findings.map(({ key: _key, ...finding }) => finding);
}

export function listTrackedFiles(root = process.cwd()) {
  const output = execFileSync('git', ['ls-files', '-z'], {
    cwd: root,
    encoding: 'buffer'
  });
  return output
    .toString('utf8')
    .split('\0')
    .filter(Boolean)
    .sort();
}

export function scanTrackedFiles(root = process.cwd()) {
  const findings = [];
  for (const file of listTrackedFiles(root)) {
    const absolute = path.resolve(root, file);
    let stat;
    try {
      stat = fs.lstatSync(absolute);
    } catch {
      continue;
    }
    if (!stat.isFile() || stat.isSymbolicLink()) continue;
    const buffer = fs.readFileSync(absolute);
    if (buffer.includes(0)) continue;
    findings.push(...scanText(buffer.toString('utf8'), file));
  }
  return findings.sort(
    (a, b) => a.file.localeCompare(b.file) || a.line - b.line || a.kind.localeCompare(b.kind)
  );
}

export function main(root = process.cwd()) {
  const findings = scanTrackedFiles(root);
  if (findings.length) {
    console.error('');
    console.error(
      `check-tracked-secrets: ${findings.length} potenzieller Secret-/Credential-Treffer.`
    );
    for (const finding of findings) {
      console.error(`${finding.file}:${finding.line}: ${finding.kind}`);
    }
    console.error('Werte werden bewusst nicht ausgegeben.');
    console.error('');
    return 1;
  }

  console.log(`check-tracked-secrets: OK (${listTrackedFiles(root).length} versionierte Dateien geprüft)`);
  return 0;
}

const isMain =
  process.argv[1] &&
  path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);

if (isMain) {
  process.exitCode = main();
}

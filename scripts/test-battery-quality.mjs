export function normalizeText(value) {
  return String(value || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLocaleLowerCase('de');
}

export function evaluateRolePresence(persona, text) {
  const normalized = normalizeText(text);
  const expected = [];
  const unexpected = [];

  for (const rule of persona.expectedText || []) {
    if (normalized.includes(normalizeText(rule))) expected.push(rule);
  }
  for (const rule of persona.forbiddenText || []) {
    if (normalized.includes(normalizeText(rule))) unexpected.push(rule);
  }

  return {
    expectedFound: expected,
    expectedMissing: (persona.expectedText || []).filter((rule) => !expected.includes(rule)),
    forbiddenFound: unexpected
  };
}

export function summarizeQuality(state, roleResult = null) {
  const findings = [];
  if (state.loginRequired) findings.push('Login-Anforderung sichtbar');
  if (state.pageOverflow) findings.push('Horizontales Seitenoverflow erkannt');
  if (state.pageErrorCount > 0) findings.push(`${state.pageErrorCount} JavaScript-Fehler`);
  if (state.httpErrorCount > 0) findings.push(`${state.httpErrorCount} lokale HTTP-Fehler`);
  if (!state.mainHeading) findings.push('Keine klare Hauptüberschrift gefunden');
  if (state.visiblePrimaryActionCount === 0) findings.push('Keine sichtbare Hauptaktion erkannt');
  if (roleResult?.expectedMissing?.length) {
    findings.push(`Erwartete Rollenhinweise fehlen: ${roleResult.expectedMissing.join(', ')}`);
  }
  if (roleResult?.forbiddenFound?.length) {
    findings.push(`Unerlaubte Rollen-/IT-Hinweise sichtbar: ${roleResult.forbiddenFound.join(', ')}`);
  }
  return findings;
}

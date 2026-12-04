import { describe, expect, it } from 'vitest';
import {
  evaluateRolePresence,
  normalizeText,
  summarizeQuality
} from '../scripts/test-battery-quality.mjs';

describe('test battery qualitative quality helpers', () => {
  it('normalisiert sichtbaren Text', () => {
    expect(normalizeText('  IT-Werkzeuge\n und Setup  ')).toBe('it-werkzeuge und setup');
  });

  it('erkennt erwartete und verbotene Rollenhinweise', () => {
    const result = evaluateRolePresence(
      {
        expectedText: ['Lehrkraft', 'Meine Apps'],
        forbiddenText: ['IT-Werkzeuge', 'Schüler-Vorschau']
      },
      'Lehrkraft Meine Apps ohne IT-Werkzeuge'
    );

    expect(result.expectedMissing).toEqual([]);
    expect(result.forbiddenFound).toEqual(['IT-Werkzeuge']);
  });

  it('basiert Befunde auf beobachtbaren Zuständen', () => {
    const findings = summarizeQuality(
      {
        loginRequired: false,
        pageOverflow: true,
        pageErrorCount: 1,
        httpErrorCount: 0,
        mainHeading: 'Freistellungen',
        visiblePrimaryActionCount: 3
      },
      {
        expectedMissing: ['Direktion'],
        forbiddenFound: []
      }
    );

    expect(findings).toContain('Horizontales Seitenoverflow erkannt');
    expect(findings).toContain('1 JavaScript-Fehler');
    expect(findings).toContain('Erwartete Rollenhinweise fehlen: Direktion');
  });
});

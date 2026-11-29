import { describe, expect, it } from 'vitest';
import { csvEscapeField, exportArgeCsv } from '../src/tools/arge/arge-csv.js';

describe('ARGE CSV formula safety', () => {
    it.each(['=1+1', '+cmd', '-1+cmd', '@SUM(A1:A2)', '  =1+1'])(
        'neutralisiert Formeln mit führendem %s',
        (value) => {
            const escaped = csvEscapeField(value, ';');
            expect(escaped.startsWith("'")).toBe(true);
        }
    );

    it('belässt normale Textwerte unverändert', () => {
        expect(csvEscapeField('Deutsch A', ';')).toBe('Deutsch A');
        expect(csvEscapeField('team@example.com', ';')).toBe('team@example.com');
        expect(csvEscapeField('1AK', ';')).toBe('1AK');
    });

    it('schützt benutzersteuerbare Exportfelder, ohne CSV-Quoting zu verlieren', () => {
        const result = exportArgeCsv({
            domain: 'schule.example',
            argeRows: [],
            argePreviewRows: [
                {
                    displayName: '  =HYPERLINK("x")',
                    subjectName: 'Fach',
                    subjectCode: 'FACH',
                    mailNick: 'fach'
                }
            ],
            syncArgePreviewFromTextarea() {},
            normStr(value) {
                return String(value == null ? '' : value).trim();
            },
            subjectForSlug(value) {
                return String(value || '');
            },
            getSubjectCodeForDisplayName() {
                return 'FACH';
            }
        });

        expect(result.csv).toContain('FACH;Fach;"\'=HYPERLINK(""x"")";fach;');
        expect(result.filename).toMatch(/^arge-export-\d{4}-\d{2}-\d{2}\.csv$/);
    });
});

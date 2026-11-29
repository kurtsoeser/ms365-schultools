import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest';

class FakeElement {
    constructor(tagName) {
        this.tagName = tagName.toUpperCase();
        this.children = [];
        this.value = '';
        this.textContent = '';
        this.style = {};
        this.disabled = false;
    }

    appendChild(child) {
        this.children.push(child);
        return child;
    }

    replaceChildren(...children) {
        this.children = children.slice();
    }

    setAttribute() {}
}

describe('schulstruktur-sync detail UI', () => {
    let detailUi;
    let elements;

    beforeAll(async () => {
        globalThis.window = {};
        elements = new Map();
        globalThis.document = {
            activeElement: null,
            getElementById: (id) => elements.get(id) || null,
            createElement: (tagName) => new FakeElement(tagName)
        };
        detailUi = await import(
            '../src/tools/schulstruktur-sync/schulstruktur-sync-detail-ui.js'
        );
    });

    beforeEach(() => {
        elements.clear();
        [
            'ssHint',
            'ssDetail',
            'ssTenantDetail',
            'ssBezeichnung',
            'ssBeschreibung',
            'ssTyp',
            'ssSchuljahr',
            'ssStatus',
            'ssUebergeordnet',
            'ssSyncStatus',
            'ssLetzteFehlermeldung',
            'ssPersonKontaktWrap',
            'ssPersonName',
            'ssPersonEmail'
        ].forEach((id) => elements.set(id, new FakeElement(id === 'ssUebergeordnet' ? 'select' : 'div')));
    });

    afterAll(() => {
        delete globalThis.document;
        delete globalThis.window;
    });

    it('filtert Elternoptionen nach den strikten Strukturregeln', () => {
        elements.get('ssUebergeordnet').value = 'group-2';
        detailUi.fillParentSelect(
            [
                { id: 'class-1', typ: 'Klasse', bezeichnung: '1A' },
                { id: 'group-1', typ: 'Gruppe', bezeichnung: 'Archiv' },
                { id: 'group-2', typ: 'Gruppe', bezeichnung: 'Zielgruppe' }
            ],
            '',
            'Person'
        );

        const options = elements.get('ssUebergeordnet').children;
        expect(options.map((option) => option.value)).toEqual(['', 'group-1', 'group-2']);
        expect(elements.get('ssUebergeordnet').value).toBe('group-2');
    });

    it('liest Formularwerte unverändert zurück und normalisiert Personen-E-Mail', () => {
        const row = {
            id: 'person-1',
            typ: 'Person',
            bezeichnung: 'Direktion',
            schuljahr: '2026/27',
            status: 'Aktiv',
            parentId: 'group-1',
            syncStatus: 'Abgeglichen',
            personName: 'Anna Beispiel',
            personEmail: 'anna@schule.at'
        };
        detailUi.setDetailFromRow(
            row,
            [{ id: 'group-1', typ: 'Gruppe', bezeichnung: 'Leitung' }]
        );
        detailUi.refreshStrukturTypDependentUi({
            mode: 'struktur',
            selectedId: row.id,
            rowsStruktur: [row],
            personInfoByRole: new Map()
        });
        elements.get('ssPersonEmail').value = '  ANNA@SCHULE.AT ';

        const next = detailUi.readDetailToRow({
            id: 'person-1',
            typ: 'Person',
            isStructureTreeRoot: false
        });

        expect(next).toMatchObject({
            id: 'person-1',
            bezeichnung: 'Direktion',
            typ: 'Person',
            parentId: 'group-1',
            personName: 'Anna Beispiel',
            personEmail: 'anna@schule.at'
        });
    });
});

import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { renderTree } from '../src/tools/schulstruktur-sync/schulstruktur-sync-tree-render.js';

class FakeElement {
    constructor(tagName) {
        this.tagName = tagName.toUpperCase();
        this.children = [];
        this.dataset = {};
        this.style = {};
        this.attributes = {};
        this.className = '';
        this.textContent = '';
        this.innerHTML = '';
        this.value = '';
        this.parentElement = null;
        const classes = new Set();
        this.classList = {
            add: (...names) => names.forEach((name) => classes.add(name)),
            toggle: (name, force) => {
                if (force === false) classes.delete(name);
                else if (force === true) classes.add(name);
            },
            contains: (name) => classes.has(name)
        };
    }

    appendChild(child) {
        child.parentElement = this;
        this.children.push(child);
        return child;
    }

    replaceChildren(...children) {
        this.children = [];
        children.forEach((child) => this.appendChild(child));
    }

    setAttribute(name, value) {
        this.attributes[name] = String(value);
    }

    addEventListener() {}
}

describe('schulstruktur-sync tree renderer', () => {
    let elements;

    beforeEach(() => {
        elements = new Map([['ssTree', new FakeElement('ul')]]);
        globalThis.document = {
            getElementById: (id) => elements.get(id) || null,
            createElement: (tagName) => new FakeElement(tagName)
        };
        globalThis.window = {};
    });

    afterEach(() => {
        delete globalThis.document;
        delete globalThis.window;
    });

    it('rendert einen stabilen Leerzustand', () => {
        renderTree([], '', 'tenant', null, null, null, null);

        const tree = elements.get('ssTree');
        expect(tree.children).toHaveLength(1);
        expect(tree.children[0].textContent).toContain('Noch keine Einheiten');
    });

    it('erhält Tenant-Selektoren und Metadaten für eine echte Zeile', () => {
        renderTree(
            [
                {
                    id: 'g1',
                    bezeichnung: 'Klasse 1A',
                    typ: 'Microsoft 365-Gruppe',
                    alias: 'klasse-1a',
                    syncStatus: 'Aktiv'
                }
            ],
            'g1',
            'tenant',
            null,
            null,
            null,
            null
        );

        const tree = elements.get('ssTree');
        const button = tree.children[0].children[0];
        expect(button.dataset.ssSelect).toBe('g1');
        expect(button.dataset.ssType).toBe('Microsoft 365-Gruppe');
        expect(button.attributes['aria-current']).toBe('true');
        expect(button.children[1].textContent).toBe('Klasse 1A');
        expect(button.children[2].textContent).toBe('klasse-1a');
        expect(button.children[3].textContent).toBe('Microsoft 365-Gruppe');
    });
});

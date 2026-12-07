import { readFileSync, readdirSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';

const root = process.cwd();
const selSrc = readFileSync(join(root, 'src/shared/table-column-resize.js'), 'utf8');
const m = selSrc.match(/export const MS365_DATA_TABLE_SEL = \[([\s\S]*?)\]\.join/);
const raw = m ? m[1] : '';
const selectors = [...raw.matchAll(/'([^']+)'/g)].map((x) => x[1]);

const skip = new Set([
    'pw-plan',
    'pw-cal',
    'sg-mini-table',
    'dash-access-matrix__table',
    'admin-sales-modules__table',
    'admin-lic-contacts__table',
    'table-container',
    'kt-sortable-th'
]);

function walk(dir, out = []) {
    for (const name of readdirSync(dir)) {
        if (name === 'node_modules' || name === 'dist' || name === '.git' || name === 'archiv') continue;
        const p = join(dir, name);
        const st = statSync(p);
        if (st.isDirectory()) walk(p, out);
        else if (/\.(js|html)$/.test(name)) out.push(p);
    }
    return out;
}

const files = [
    ...walk(join(root, 'src/tools')),
    ...walk(join(root, 'tools')),
    ...walk(join(root, 'src/shared'))
];

/** @type {Map<string, string>} */
const found = new Map();
const classAttrRe = /(?:class|className)\s*=\s*["']([^"']*)["']/g;

for (const f of files) {
    const t = readFileSync(f, 'utf8');
    let mm;
    while ((mm = classAttrRe.exec(t))) {
        for (const c of mm[1].split(/\s+/)) {
            if (!c || !/table/i.test(c)) continue;
            if (/wrap$|-wrap$|container|toolbar|__actions|__input|__row|__chevron|__cell|__head|__scroll|__tool|__cluster|__note|__lead|__badge|__label|__pct|__steps|__eta|__drop|surface/.test(c)) {
                continue;
            }
            if (!found.has(c)) found.set(c, relative(root, f));
        }
    }
}

const missing = [];
for (const [cls, file] of [...found.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    if (skip.has(cls)) continue;
    const hit = selectors.some((s) => s === 'table.' + cls || s.includes('table.' + cls));
    if (!hit) missing.push(cls + ' @ ' + file);
}

console.log('Selectors:', selectors.length);
console.log('Table-ish classes found:', found.size);
console.log('Missing candidates:');
console.log(missing.join('\n') || '(none)');
console.log('missing_count', missing.length);

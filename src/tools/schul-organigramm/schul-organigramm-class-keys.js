import { classCodeFromDisplayName } from '../../shared/class-list-enrich.js';

/** Fallback-Jahrgang für Klassen ohne führende Ziffer im Kürzel. */
export const SCHUL_ORG_JAHRGANG_SONST = 'sonst';

/** @type {Record<string, import('./schul-organigramm-logic.js').SchulOrgNodeType>} */
export const NODE = {
    AREA: 'area',
    SECTION: 'area',
    ROLE: 'role',
    ARGE: 'arge',
    CLASS: 'class',
    KURSTEAM: 'kursteam',
    SGA: 'sga',
    COUNCIL: 'council',
    PERSON: 'person',
    CUSTOM: 'custom'
};

export function normStr(v) {
    return String(v ?? '').trim();
}

export function normCode(v) {
    return normStr(v).toUpperCase();
}

/**
 * @param {object|null|undefined} n
 */
export function isAreaNode(n) {
    const t = normStr(n && n.type).toLowerCase();
    return t === NODE.AREA || t === 'section';
}

/**
 * @param {string} type
 */
export function canonicalNodeType(type) {
    const t = normStr(type).toLowerCase() || NODE.CUSTOM;
    if (t === 'section') return NODE.AREA;
    return t;
}

/**
 * Kanonisches Klassenkürzel (z. B. „Klasse 5HM - SJ2026/27“ → „5HM“).
 * Verhindert Doppelknoten unter Jahrgang und „Sonstige Klassen“.
 * @param {string} codeOrName
 * @returns {string}
 */
export function canonicalSchulOrgClassCode(codeOrName) {
    const raw = normStr(codeOrName);
    if (!raw) return '';
    const fromDisplay = classCodeFromDisplayName(raw);
    if (fromDisplay) return fromDisplay;

    let s = raw.replace(/^Klasse\s*/i, '').trim();
    s = s.replace(/\s*[-–]\s*SJ\s*\d{2,4}.*$/i, '').trim();
    s = s.replace(/\s*[-–]\s*Schuljahr.*$/i, '').trim();
    const again = classCodeFromDisplayName(s) || classCodeFromDisplayName('Klasse ' + s);
    if (again) return again;

    const upper = normCode(s || raw);
    if (/^\d+[A-ZÄÖÜß]*$/i.test(upper) || /^[A-ZÄÖÜß]{1,16}$/i.test(upper)) {
        return upper;
    }
    const compact = upper.replace(/[^0-9A-ZÄÖÜß]/gi, '');
    if (compact && /^\d+[A-ZÄÖÜß]*$/i.test(compact)) return compact;
    if (compact && compact.length <= 16 && !/^KLASSE/i.test(compact)) return compact;
    const first = (s || raw).split(/\s*[-–]\s*/)[0];
    return normCode(first).replace(/[^0-9A-ZÄÖÜß]/gi, '') || upper;
}

/**
 * @param {{ code?: string, name?: string }|null|undefined} row
 */
export function classCodeFromSettingsRow(row) {
    return (
        canonicalSchulOrgClassCode(row && row.code) ||
        canonicalSchulOrgClassCode(row && row.name) ||
        ''
    );
}

/**
 * Schulstufe / Jahrgang aus Klassenkürzel (z. B. 5A → "5", 10B → "10").
 * @param {string} classCode
 * @returns {string} Stufe oder SCHUL_ORG_JAHRGANG_SONST
 */
export function schulstufeFromClassCode(classCode) {
    const code = canonicalSchulOrgClassCode(classCode) || normCode(classCode);
    if (!code) return SCHUL_ORG_JAHRGANG_SONST;
    const m = /^(\d+)/.exec(code);
    return m ? m[1] : SCHUL_ORG_JAHRGANG_SONST;
}

/**
 * @param {string} stufe
 */
export function jahrgangAreaId(stufe) {
    const key = normStr(stufe).toLowerCase() || SCHUL_ORG_JAHRGANG_SONST;
    return 'sec_jahrgang_' + key;
}

/**
 * @param {string} stufe
 */
export function jahrgangAreaLabel(stufe) {
    const key = normStr(stufe);
    if (!key || key.toLowerCase() === SCHUL_ORG_JAHRGANG_SONST) return 'Sonstige Klassen';
    return key + '. Jahrgang';
}

/**
 * @param {object|null|undefined} areaNode
 * @returns {string} Jahrgangs-Key („1“, „2“, „sonst“) oder ''
 */
export function jahrgangKeyForArea(areaNode) {
    if (!isAreaNode(areaNode)) return '';
    if (normStr(areaNode.refKind).toLowerCase() === 'jahrgang' && normStr(areaNode.refKey)) {
        return normStr(areaNode.refKey).toLowerCase();
    }
    const id = normStr(areaNode.id);
    const m = /^sec_jahrgang_(.+)$/i.exec(id);
    return m ? String(m[1]).toLowerCase() : '';
}

/**
 * @param {object|null|undefined} areaNode
 */
export function isJahrgangArea(areaNode) {
    return !!jahrgangKeyForArea(areaNode);
}

/**
 * @param {string} stufe
 */
export function elternJahrgangAreaId(stufe) {
    const key = normStr(stufe).toLowerCase() || SCHUL_ORG_JAHRGANG_SONST;
    return 'sec_eltern_jahrgang_' + key;
}

/**
 * @param {object|null|undefined} areaNode
 * @returns {string} Jahrgangs-Key oder ''
 */
export function elternJahrgangKeyForArea(areaNode) {
    if (!isAreaNode(areaNode)) return '';
    if (normStr(areaNode.refKind).toLowerCase() === 'elternJahrgang' && normStr(areaNode.refKey)) {
        return normStr(areaNode.refKey).toLowerCase();
    }
    const id = normStr(areaNode.id);
    const m = /^sec_eltern_jahrgang_(.+)$/i.exec(id);
    return m ? String(m[1]).toLowerCase() : '';
}

/**
 * @param {object|null|undefined} areaNode
 */
export function isElternJahrgangArea(areaNode) {
    return !!elternJahrgangKeyForArea(areaNode);
}

/**
 * @param {string} classCode
 */
export function elternClassNodeId(classCode) {
    const code = canonicalSchulOrgClassCode(classCode) || normCode(classCode);
    return code ? 'eltern_class_' + code : '';
}

/**
 * @param {object|null|undefined} node
 */
export function isElternClassNode(node) {
    if (!node) return false;
    if (normStr(node.refKind).toLowerCase() === 'elternclass') return true;
    return /^eltern_class_/i.test(normStr(node.id));
}

/**
 * @param {string} stufe
 */
export function klassenchatJahrgangAreaId(stufe) {
    const key = normStr(stufe).toLowerCase() || SCHUL_ORG_JAHRGANG_SONST;
    return 'sec_klassenchat_jahrgang_' + key;
}

/**
 * @param {object|null|undefined} areaNode
 * @returns {string}
 */
export function klassenchatJahrgangKeyForArea(areaNode) {
    if (!isAreaNode(areaNode)) return '';
    if (normStr(areaNode.refKind).toLowerCase() === 'klassenchatjahrgang' && normStr(areaNode.refKey)) {
        return normStr(areaNode.refKey).toLowerCase();
    }
    const id = normStr(areaNode.id);
    const m = /^sec_klassenchat_jahrgang_(.+)$/i.exec(id);
    return m ? String(m[1]).toLowerCase() : '';
}

/**
 * @param {object|null|undefined} areaNode
 */
export function isKlassenchatJahrgangArea(areaNode) {
    return !!klassenchatJahrgangKeyForArea(areaNode);
}

/**
 * @param {string} classCode
 */
export function klassenchatClassNodeId(classCode) {
    const code = canonicalSchulOrgClassCode(classCode) || normCode(classCode);
    return code ? 'klassenchat_class_' + code : '';
}

/**
 * @param {object|null|undefined} node
 */
export function isKlassenchatClassNode(node) {
    if (!node) return false;
    if (normStr(node.refKind).toLowerCase() === 'klassenchatclass') return true;
    return /^klassenchat_class_/i.test(normStr(node.id));
}

/**
 * @param {object|null|undefined} node
 */
export function isClassAreaNode(node) {
    if (!node || !isAreaNode(node)) return false;
    if (isElternClassNode(node) || isKlassenchatClassNode(node)) return false;
    if (normStr(node.refKind).toLowerCase() === 'class') return true;
    return /^class_/i.test(normStr(node.id));
}

/**
 * @param {object|null|undefined} node
 */
export function isClassNode(node) {
    if (!node) return false;
    if (normStr(node.type).toLowerCase() === NODE.CLASS) return true;
    return isClassAreaNode(node);
}

import { normalizeWorkspaceHref, workspaceHrefsMatch } from './it-workspace-nav.js';

/**
 * Ein Werkzeug kann mehrere kanonische Hrefs haben (z. B. Query/Alias),
 * aber nur genau einen aktiven Menüeintrag besitzen.
 *
 * @param {any[]} tree
 * @returns {{ taskId: string, areaLabel: string, href: string, label: string, expert: boolean }[]}
 */
export function listToolNavigationAssignments(tree) {
    if (!Array.isArray(tree)) return [];
    const out = [];
    tree.forEach(function (area) {
        (area && Array.isArray(area.tools) ? area.tools : []).forEach(function (tool) {
            out.push({
                taskId: String(area.id || ''),
                areaLabel: String(area.label || ''),
                href: normalizeWorkspaceHref(tool.href),
                label: String(tool.label || ''),
                expert: !!tool.expert
            });
        });
    });
    return out;
}

/**
 * @param {any[]} tree
 * @returns {{ href: string, labels: string[] }[]}
 */
export function findDuplicateToolNavigationAssignments(tree) {
    const byHref = new Map();
    listToolNavigationAssignments(tree).forEach(function (entry) {
        if (!entry.href) return;
        const key = entry.href.replace(/#.*$/, '').toLowerCase();
        const labels = byHref.get(key) || [];
        labels.push(entry.label);
        byHref.set(key, labels);
    });
    const duplicates = [];
    byHref.forEach(function (labels, href) {
        if (labels.length > 1) duplicates.push({ href, labels });
    });
    return duplicates;
}

/**
 * @param {any[]} tree
 * @param {string[]} toolIds
 * @returns {string[]}
 */
export function findToolIdsMissingFromNavigation(tree, toolIds) {
    const known = listToolNavigationAssignments(tree);
    return (Array.isArray(toolIds) ? toolIds : []).filter(function (toolId) {
        const id = String(toolId || '').trim();
        if (!id) return false;
        return !known.some(function (entry) {
            return workspaceHrefsMatch(entry.href, 'tools/' + id + '.html');
        });
    });
}

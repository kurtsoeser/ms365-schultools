import { DEFAULT_INTRANET_LIST_TITLES, INTRANET_LIST_KIND_OPTIONS } from './intranet-list-title-logic.js';

const SCOPES = [
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Sites.ReadWrite.All'
];

export function buildIntranetListCreationPlan(titles) {
    const source = titles && typeof titles === 'object' ? titles : {};
    const plan = INTRANET_LIST_KIND_OPTIONS.map(function (option) {
        return {
            kind: option.kind,
            label: option.label,
            title: String(source[option.kind] || '').trim() || DEFAULT_INTRANET_LIST_TITLES[option.kind]
        };
    });
    const seen = new Set();
    for (const list of plan) {
        const key = list.title.toLowerCase();
        if (seen.has(key)) {
            throw new Error('Jeder Listentyp braucht einen eindeutigen Namen. Doppelt verwendet: „' + list.title + '“.');
        }
        seen.add(key);
    }
    return plan;
}

async function getSiteLists(graph, token, siteId) {
    let path = graph.graphPathSite(siteId) + '/lists?$select=id,displayName,webUrl&$top=200';
    const lists = [];
    while (path) {
        const data = await graph.graphJson('GET', path, token, undefined, 'v1.0');
        lists.push(...((data && Array.isArray(data.value) && data.value) || []));
        path = data && data['@odata.nextLink'] ? data['@odata.nextLink'] : '';
    }
    return lists;
}

export async function createEmptyIntranetLists(webUrl, titles, graphApi) {
    const url = String(webUrl || '').trim();
    if (!url) throw new Error('Bitte zuerst die SharePoint-Website eintragen.');

    const plan = buildIntranetListCreationPlan(titles);
    const graph =
        graphApi ||
        (typeof window !== 'undefined' && window.ms365SpoGraph ? window.ms365SpoGraph : null);
    if (
        !graph ||
        typeof graph.getGraphToken !== 'function' ||
        typeof graph.resolveSiteFromWebUrl !== 'function' ||
        typeof graph.graphPathSite !== 'function' ||
        typeof graph.graphJson !== 'function'
    ) {
        throw new Error('SharePoint-Graph-Hilfen nicht geladen – Seite neu laden.');
    }

    const token = await graph.getGraphToken(SCOPES);
    const site = await graph.resolveSiteFromWebUrl(token, url);
    const siteId = site && site.id ? String(site.id) : '';
    if (!siteId) throw new Error('Die SharePoint-Website konnte nicht aufgelöst werden.');

    const existingLists = await getSiteLists(graph, token, siteId);
    const existingByTitle = new Map();
    existingLists.forEach(function (list) {
        const key = String((list && list.displayName) || '').trim().toLowerCase();
        if (key && !existingByTitle.has(key)) existingByTitle.set(key, list);
    });

    const results = [];
    for (const list of plan) {
        const existing = existingByTitle.get(list.title.toLowerCase());
        if (existing) {
            if (!existing.id) throw new Error('Die vorhandene Liste „' + list.title + '“ hat keine Graph-ID.');
            results.push({
                kind: list.kind,
                title: list.title,
                listId: String(existing.id),
                webUrl: String(existing.webUrl || ''),
                created: false
            });
            continue;
        }

        let created;
        try {
            if (typeof graph.createGenericListPreferGraph === 'function') {
                created = await graph.createGenericListPreferGraph(
                    siteId,
                    url,
                    token,
                    list.title,
                    '',
                    function () {}
                );
            } else {
                created = await graph.graphJson(
                    'POST',
                    graph.graphPathSite(siteId) + '/lists',
                    token,
                    { displayName: list.title, list: { template: 'genericList' } },
                    'v1.0'
                );
            }
        } catch (error) {
            const alreadyCreated = results.filter(function (result) {
                return result.created;
            });
            const reason = error && error.message ? error.message : String(error);
            throw new Error(
                'Liste „' +
                    list.title +
                    '“ konnte nicht angelegt werden.' +
                    (alreadyCreated.length
                        ? ' Bereits angelegt: ' + alreadyCreated.map(function (result) { return '„' + result.title + '“'; }).join(', ') + '.'
                        : '') +
                    ' ' +
                    reason
            );
        }

        const listId = created && created.id ? String(created.id) : '';
        if (!listId) {
            throw new Error('Graph hat für die neu angelegte Liste „' + list.title + '“ keine ID zurückgegeben.');
        }
        results.push({
            kind: list.kind,
            title: list.title,
            listId: listId,
            webUrl: String((created && created.webUrl) || ''),
            created: true
        });
    }

    return { site: site, results: results };
}

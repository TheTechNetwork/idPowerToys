import { firstPartyApps } from './firstPartyApps';
import { isGuid, NameCache, shortId } from './names';

export const graphUrl = 'https://graph.microsoft.com/beta';

const batchSize = 20; // The most calls Microsoft Graph takes in one batch.
const maxTries = 4;
const maxWaitSeconds = 30;

const wait = (seconds) => new Promise((resolve) => { setTimeout(resolve, seconds * 1000); });
const isBusy = (status) => status === 429 || status === 503 || status === 504;
const waitSeconds = (retryAfter, attempt) => Math.min(Number(retryAfter) || 2 ** attempt, maxWaitSeconds);

export class GraphError extends Error {
    constructor(status, message) {
        super(message);
        this.name = 'GraphError';
        this.status = status;
    }
}

/** Reads from Microsoft Graph with the signed-in user's token. */
export class GraphClient {
    #token;

    constructor(token) { this.#token = token; }

    async #send(url, options = {}) {
        for (let attempt = 1; ; attempt++) {
            const response = await fetch(url, {
                ...options,
                headers: { ...options.headers, Authorization: `Bearer ${this.#token}` },
            });
            if (response.ok) { return response.json(); }
            if (!isBusy(response.status) || attempt === maxTries) {
                const body = await response.json().catch(() => null);
                throw new GraphError(response.status, body?.error?.message ?? `Microsoft Graph answered ${response.status}`);
            }
            await wait(waitSeconds(response.headers.get('Retry-After'), attempt));
        }
    }

    get(path) { return this.#send(graphUrl + path); }

    /** Reads every page of a list. */
    async list(path) {
        const items = [];
        let url = graphUrl + path;
        while (url) {
            const page = await this.#send(url);
            items.push(...(page.value ?? []));
            const next = page['@odata.nextLink'];
            // The token goes along with each call, so never follow a link to another site.
            url = next?.startsWith(`${graphUrl}/`) ? next : null;
        }
        return items;
    }

    /** Sends many calls at once. Returns a { status, body } for each, in the same order. */
    async batch(requests) {
        const answers = new Array(requests.length);
        let waiting = requests.map((request, index) => ({ ...request, id: String(index), method: 'GET' }));

        for (let attempt = 1; waiting.length > 0; attempt++) {
            const busy = [];
            let retryAfter = 0;
            for (let start = 0; start < waiting.length; start += batchSize) {
                const chunk = waiting.slice(start, start + batchSize);
                const { responses } = await this.#send(`${graphUrl}/$batch`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ requests: chunk }),
                });
                for (const { id, status, body, headers } of responses) {
                    answers[id] = { status, body };
                    if (isBusy(status)) {
                        busy.push(chunk.find((request) => request.id === id));
                        retryAfter = Math.max(retryAfter, Number(headers?.['Retry-After']) || 0);
                    }
                }
            }
            if (busy.length === 0 || attempt === maxTries) { break; }
            await wait(waitSeconds(retryAfter, attempt));
            waiting = busy;
        }
        return answers;
    }
}

const eventual = { ConsistencyLevel: 'eventual' };

const lookups = {
    user: { mask: 'User', option: 'isMaskUser', request: (id) => ({ url: `/users/${id}` }) },
    group: { mask: 'Group', option: 'isMaskGroup', request: (id) => ({ url: `/groups/${id}` }) },
    app: {
        mask: 'App',
        option: 'isMaskApplication',
        request: (id) => ({
            url: `/servicePrincipals?$filter=${encodeURIComponent(`appid eq '${id}' or id eq '${id}'`)}`,
            headers: eventual,
        }),
    },
    tenant: {
        mask: 'Tenant',
        option: 'isMaskTenant',
        request: (id) => ({ url: `/tenantRelationships/findTenantInformationByTenantId(tenantId='${id}')` }),
    },
};

/** The ids in the policies that need a name, each with its kind. */
const findIds = (policies) => {
    const kinds = new Map();
    const add = (kind, ids) => {
        for (const id of ids ?? []) {
            if (isGuid(id) && !kinds.has(id)) { kinds.set(id, kind); }
        }
    };
    for (const { conditions } of policies) {
        const { users, applications, clientApplications } = conditions ?? {};
        add('user', users?.includeUsers);
        add('user', users?.excludeUsers);
        add('group', users?.includeGroups);
        add('group', users?.excludeGroups);
        add('app', applications?.includeApplications);
        add('app', applications?.excludeApplications);
        add('app', clientApplications?.includeServicePrincipals);
        add('app', clientApplications?.excludeServicePrincipals);
        add('tenant', users?.includeGuestsOrExternalUsers?.externalTenants?.members);
        add('tenant', users?.excludeGuestsOrExternalUsers?.externalTenants?.members);
    }
    return kinds;
};

const nameFrom = (kind, id, { status, body }) => {
    const deleted = `Deleted ${kind} ${shortId(id)}`;
    if (kind === 'app' && firstPartyApps[id.toLowerCase()]) { return firstPartyApps[id.toLowerCase()]; }
    if (status === 404) { return deleted; }
    if (status !== 200) { return shortId(id); }
    if (kind === 'app') { return body.value?.length > 0 ? body.value[0].displayName || shortId(id) : deleted; }
    return body.displayName || shortId(id);
};

const maskedName = (label, index, id) => `${label} ${index} (${shortId(id)})`;

const addDirectoryObjects = async (graph, names, policies, options) => {
    const open = [];
    let index = 100;
    for (const [id, kind] of findIds(policies)) {
        const { mask, option, request } = lookups[kind];
        if (options[option]) {
            names.set(id, maskedName(mask, index++, id));
        } else {
            open.push({ id, kind, request: request(id) });
        }
    }
    const groups = open.filter(({ kind }) => kind === 'group');
    const answers = await graph.batch([
        ...open.map(({ request }) => request),
        ...groups.map(({ id }) => ({ url: `/groups/${id}/transitiveMembers?$count=true&$top=1&$select=displayName`, headers: eventual })),
    ]);
    open.forEach(({ id, kind }, i) => names.set(id, nameFrom(kind, id, answers[i])));
    groups.forEach(({ id }, i) => {
        const count = answers[open.length + i].body?.['@odata.count'];
        if (count !== undefined) { names.set(id, `${names.get(id)} (${count})`); }
    });
};

const addNames = (names, items, mask) => {
    items.forEach(({ id, displayName }, i) => names.set(id, mask ? maskedName(mask, i + 1, id) : displayName));
};

/** For lists the deck can do without: the ids are shown when they can't be read. */
const listOrNothing = async (graph, path) => {
    try {
        return await graph.list(path);
    } catch (error) {
        console.warn(`Could not read ${path}`, error);
        return [];
    }
};

/** Collects the policies of the signed-in user's tenant and the names they refer to. */
export const readTenant = async (token, options) => {
    const graph = new GraphClient(token);
    const names = new NameCache();
    const contexts = new NameCache();

    const policiesRead = graph.list('/policies/conditionalAccessPolicies');
    const [me, organizations, policies, authenticationContexts, roles, agreements, locations] = await Promise.all([
        graph.get('/me').catch(() => null),
        listOrNothing(graph, '/organization'),
        policiesRead,
        listOrNothing(graph, '/identity/conditionalAccess/authenticationContextClassReferences'),
        listOrNothing(graph, '/directoryRoleTemplates'),
        listOrNothing(graph, '/identityGovernance/termsOfUse/agreements'),
        listOrNothing(graph, '/identity/conditionalAccess/namedLocations'),
        policiesRead.then((found) => addDirectoryObjects(graph, names, found, options)),
    ]);

    addNames(names, roles);
    addNames(names, agreements, options.isMaskTermsOfUse && 'Terms of use');
    addNames(names, locations, options.isMaskNamedLocation && 'Named location');
    addNames(contexts, authenticationContexts);
    return { me, organization: organizations[0], policies, names, contexts };
};

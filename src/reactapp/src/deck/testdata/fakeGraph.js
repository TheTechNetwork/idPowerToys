// A made-up tenant that answers the Microsoft Graph calls the deck needs.
import policies from './policies.json' with { type: 'json' };

const users = { 'c0000000-0000-4000-8000-000000000001': 'Alex Example' };
const groups = {
    'd0000000-0000-4000-8000-000000000001': 'Pilot group',
    'd0000000-0000-4000-8000-000000000002': 'Break glass',
};
const apps = { 'b0000000-0000-4000-8000-000000000001': 'Contoso Expenses' };
const tenants = { 'e0000000-0000-4000-8000-000000000001': 'Fabrikam' };

const ok = (body) => ({ status: 200, body });
const notFound = { status: 404, body: { error: { code: 'Request_ResourceNotFound', message: 'Not found' } } };
const named = (names, id) => (names[id] ? ok({ id, displayName: names[id] }) : notFound);

/** Answers one call. The path starts after "/beta". */
export const answer = (path, body) => {
    const url = decodeURIComponent(path);
    const id = url.match(/[0-9a-f]{8}-[0-9a-f-]{27}/)?.[0];

    if (url.startsWith('/$batch')) {
        return ok({ responses: body.requests.map((request) => ({ id: request.id, headers: { 'Content-Type': 'application/json' }, ...answer(request.url) })) });
    }
    if (url.startsWith('/me')) { return ok({ displayName: 'Sam Admin', userPrincipalName: 'sam@contoso.example' }); }
    if (url.startsWith('/organization')) { return ok({ value: [{ id: '99999999-0000-4000-8000-000000000001', displayName: 'Contoso' }] }); }
    if (url.startsWith('/policies/conditionalAccessPolicies')) { return ok(policies); }
    if (url.startsWith('/identity/conditionalAccess/authenticationContextClassReferences')) { return ok({ value: [{ id: 'c1', displayName: 'Sensitive sites' }] }); }
    if (url.startsWith('/identity/conditionalAccess/namedLocations')) { return ok({ value: [{ '@odata.type': '#microsoft.graph.ipNamedLocation', id: 'a0000000-0000-4000-8000-000000000001', displayName: 'Head office' }] }); }
    if (url.startsWith('/identityGovernance/termsOfUse/agreements')) { return ok({ value: [{ id: 'f0000000-0000-4000-8000-000000000001', displayName: 'Contoso terms' }] }); }
    if (url.startsWith('/directoryRoleTemplates')) {
        return ok({ value: [{ id: '62e90394-69f5-4237-9190-012177145e10', displayName: 'Global Administrator' }, { id: 'f2ef992c-3afb-46b9-b7cf-a126ee74c451', displayName: 'Global Reader' }] });
    }
    if (url.includes('/transitiveMembers')) { return ok({ '@odata.count': 12, value: [{ '@odata.type': '#microsoft.graph.user', displayName: 'Alex Example' }] }); }
    if (url.startsWith('/users/')) { return named(users, id); }
    if (url.startsWith('/groups/')) { return named(groups, id); }
    if (url.startsWith('/servicePrincipals')) { return ok({ value: apps[id] ? [{ id, displayName: apps[id] }] : [] }); }
    if (url.startsWith('/tenantRelationships/')) { return named(tenants, id); }
    return notFound;
};

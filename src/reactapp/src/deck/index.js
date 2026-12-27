import templateUrl from '../../../powerpointgenerator/Assets/PolicyTemplate.pptx?url';
import { createDeck } from './deck';
import { readTenant } from './graph';

/** An error with a message that is meant for the user. */
export class DeckError extends Error {}

const readTemplate = async () => {
    const response = await fetch(templateUrl);
    if (!response.ok) { throw new Error(`Could not load the template: ${response.status}`); }
    return new Uint8Array(await response.arrayBuffer());
};

/** Reads the policies from the JSON that Graph Explorer shows for /policies/conditionalAccessPolicies. */
export const parsePolicies = (json) => {
    let policies;
    try {
        policies = JSON.parse(json).value;
    } catch {
        policies = null;
    }
    if (!Array.isArray(policies) || !policies.every((policy) => policy && typeof policy === 'object')) {
        throw new DeckError('This does not look like the policy JSON. Paste the whole response, including the part with "value".');
    }
    return policies;
};

const readPolicies = async (token, options) => {
    try {
        return await readTenant(token, options);
    } catch (error) {
        if (error.status !== 401 && error.status !== 403) { throw error; }
        throw new DeckError(`Your account is not allowed to read the conditional access policies. Microsoft Graph says: ${error.message}`, { cause: error });
    }
};

/** Makes the deck from pasted JSON. Nothing leaves the browser. */
export const deckFromJson = async (json, options) => {
    const policies = parsePolicies(json);
    return createDeck(await readTemplate(), { policies }, options);
};

/** Makes the deck from the policies of the signed-in user's tenant. Only Microsoft Graph is asked. */
export const deckFromTenant = async (token, options) => {
    const [template, tenant] = await Promise.all([readTemplate(), readPolicies(token, options)]);
    return createDeck(template, tenant, options);
};

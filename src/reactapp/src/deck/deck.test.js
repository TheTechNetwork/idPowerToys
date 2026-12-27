import fs from 'node:fs';
import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { unzipSync, strFromU8 } from 'fflate';
import { deckFromJson, deckFromTenant } from './index';
import dotnetDecks from './testdata/dotnetDecks.json';
import { answer } from './testdata/fakeGraph';
import policies from './testdata/policies.json';
import { readDeck } from './testdata/readDeck';

const graph = 'https://graph.microsoft.com/beta';
const template = fs.readFileSync('../powerpointgenerator/Assets/PolicyTemplate.pptx');
const masks = {
    isMaskPolicy: true, isMaskGroup: true, isMaskUser: true, isMaskApplication: true, isMaskTenant: true, isMaskTermsOfUse: true, isMaskNamedLocation: true,
};

/** Serves the template and the made-up tenant. A test can answer some calls itself. */
let answerFirst;

beforeEach(() => {
    answerFirst = () => undefined;
    vi.useFakeTimers({ toFake: ['Date'], now: new Date(2026, 11, 27, 12) });
    vi.stubGlobal('fetch', async (url, { body, headers } = {}) => {
        if (!url.startsWith(graph)) { return new Response(template); }
        expect(headers.Authorization).toBe('Bearer token');
        const path = url.slice(graph.length);
        const request = body && JSON.parse(body);
        const { status, body: result, headers: responseHeaders } = answerFirst(path, request) ?? answer(path, request);
        return new Response(JSON.stringify(result), { status, headers: responseHeaders });
    });
});

afterEach(() => {
    vi.useRealTimers();
    vi.unstubAllGlobals();
});

const manualDeck = async (list, options) => readDeck(await deckFromJson(JSON.stringify({ value: list }), options));

/** The first lines of the notes: the .NET version writes the JSON after them with its fields in another order. */
const withShortNotes = (slides) => slides.map((slide) => (slide.notes ? { ...slide, notes: slide.notes.split('\n').slice(0, 2) } : slide));
const withoutLinks = (slides) => slides.map(({ link, ...slide }) => slide);

// The .NET version shows the real names of locations even when they are to be hidden. This one hides them.
const locations = dotnetDecks.masked.map(({ texts }) => texts).filter((texts) => texts.Locations?.includes('Head office'));
locations.forEach((texts) => { texts.Locations = texts.Locations.replace('Head office', 'Named location 1 (a000...0001)'); });

test.each([
    ['auto', () => deckFromTenant('token', { groupSlidesByState: true })],
    ['masked', () => deckFromTenant('token', { groupSlidesByState: false, ...masks })],
    ['manual', () => deckFromJson(JSON.stringify(policies), { groupSlidesByState: true })],
])('makes the same slides as the .NET version: %s', async (name, make) => {
    expect(withoutLinks(withShortNotes(readDeck(await make())))).toEqual(dotnetDecks[name]);
});

test('hides the names in the notes as well', async () => {
    const files = unzipSync(await deckFromTenant('token', masks));
    const text = Object.entries(files).filter(([path]) => /\.(xml|rels)$/.test(path)).map(([, bytes]) => strFromU8(bytes)).join('\n');
    const shown = ['Block legacy authentication', 'Workload identities', 'Alex Example', 'Pilot group', 'Contoso Expenses', 'Fabrikam', 'Contoso terms', 'Head office']
        .filter((name) => text.includes(name));
    expect(shown).toEqual([]);
});

test('links each slide to its policy and puts the policy in the notes', async () => {
    const [, slide] = await manualDeck([policies.value[0]]);
    expect(slide.link).toBe(`https://entra.microsoft.com/#view/Microsoft_AAD_ConditionalAccess/PolicyBlade/policyId/${policies.value[0].id}`);
    expect(JSON.parse(slide.notes.split('\n').slice(2).join('\n'))).toMatchObject({ id: policies.value[0].id, displayName: policies.value[0].displayName });
});

test('names every terms of use, custom factor and access evaluation mode', async () => {
    const [, slide] = await manualDeck([{
        id: '1',
        displayName: 'Several',
        state: 'enabled',
        conditions: {},
        grantControls: { operator: 'OR', builtInControls: [], customAuthenticationFactors: ['One', 'Two'], termsOfUse: ['f0000000-0000-4000-8000-000000000001', 'f0000000-0000-4000-8000-000000000002'] },
        sessionControls: { continuousAccessEvaluation: { mode: 'strictLocation' }, signInFrequency: { isEnabled: true, frequencyInterval: 'everyTime' } },
    }]);
    expect(slide.texts).toMatchObject({
        IconGrantCustomAuthLabel: 'One, Two',
        IconGrantTermsOfUseLabel: 'Terms of use (f000...0001), Terms of use (f000...0002)',
        GrantRequireLabel: 'Require ONE',
        SessionCaeMode: 'Strictly enforce location policies',
        SessionSifInterval: 'Every time',
    });
});

test('makes a slide from a policy with little in it', async () => {
    const deck = await manualDeck([{ displayName: 'Bare\u0001 \ud800name', state: 'disabled' }]);
    expect(deck).toHaveLength(2);
    expect(deck[1]).toMatchObject({ section: 'Disabled Policies', texts: { PolicyName: 'Bare \ufffdname', CloudAppActionIncExc: 'Unknown' } });
});

test('makes a title slide only when there are no policies', async () => {
    expect(await manualDeck([])).toHaveLength(1);
});

test('leaves nothing dangling in the file', async () => {
    const files = unzipSync(await deckFromTenant('token', {}));
    const parse = (path) => new DOMParser().parseFromString(strFromU8(files[path]), 'application/xml');
    for (const path of Object.keys(files).filter((name) => name.endsWith('.rels'))) {
        const folder = path.replace(/_rels\/[^/]+$/, '');
        const ids = new Set();
        for (const node of parse(path).documentElement.children) {
            expect(ids).not.toContain(node.getAttribute('Id'));
            ids.add(node.getAttribute('Id'));
            if (node.getAttribute('TargetMode') === 'External') { continue; }
            const target = new URL(node.getAttribute('Target'), `file:///${folder}`).pathname.slice(1);
            expect(Object.keys(files)).toContain(target);
        }
    }
    const typed = [...parse('[Content_Types].xml').documentElement.children].map((node) => node.getAttribute('PartName')?.slice(1)).filter(Boolean);
    expect(new Set(typed).size).toBe(typed.length);
    for (const path of typed) { expect(Object.keys(files)).toContain(path); }
    expect(strFromU8(files['docProps/core.xml'])).toContain('<dc:creator>Sam Admin</dc:creator>');
    expect(files).not.toHaveProperty('docMetadata/LabelInfo.xml');
});

test('reads every page and ignores a next page on another site', async () => {
    const list = '/policies/conditionalAccessPolicies';
    answerFirst = (path) => ({
        [list]: { status: 200, body: { value: policies.value.slice(0, 5), '@odata.nextLink': `${graph}${list}?$skiptoken=2` } },
        [`${list}?$skiptoken=2`]: { status: 200, body: { value: policies.value.slice(5), '@odata.nextLink': 'https://example.com/3' } },
    })[path];
    expect(readDeck(await deckFromTenant('token', {}))).toHaveLength(policies.value.length + 1);
});

test('tries again when Microsoft Graph is busy', async () => {
    let refused = 0;
    answerFirst = (path, body) => {
        if (path === '/$batch' && refused === 0) {
            refused += 1;
            return { status: 429, body: {}, headers: { 'Retry-After': '0.01' } };
        }
        if (path === '/$batch' && refused === 1) {
            refused += 1;
            const [first, ...others] = body.requests;
            const { body: { responses } } = answer(path, { requests: others });
            return { status: 200, body: { responses: [{ id: first.id, status: 429, headers: { 'Retry-After': '0.01' } }, ...responses] } };
        }
        return undefined;
    };
    const slides = readDeck(await deckFromTenant('token', { groupSlidesByState: true }));
    expect(withoutLinks(withShortNotes(slides))).toEqual(dotnetDecks.auto);
    expect(refused).toBe(2);
});

test('sends at most 20 calls in a batch', async () => {
    const includeUsers = Array.from({ length: 45 }, (_, i) => `c0000000-0000-4000-8000-0000000010${String(i).padStart(2, '0')}`);
    const sizes = [];
    answerFirst = (path, body) => {
        if (path === '/$batch') { sizes.push(body.requests.length); }
        return path === '/policies/conditionalAccessPolicies' ? { status: 200, body: { value: [{ displayName: 'Many', state: 'enabled', conditions: { users: { includeUsers } } }] } } : undefined;
    };
    await deckFromTenant('token', {});
    expect(sizes).toEqual([20, 20, 5]);
});

test('shows shortened ids for the names that can not be read', async () => {
    answerFirst = (path, body) => {
        if (path === '/$batch') { return { status: 200, body: { responses: body.requests.map(({ id }) => ({ id, status: 403, body: {} })) } }; }
        return path === '/policies/conditionalAccessPolicies' ? undefined : { status: 403, body: {} };
    };
    vi.spyOn(console, 'warn').mockImplementation(() => {});
    const slide = readDeck(await deckFromTenant('token', {})).find(({ texts }) => texts.PolicyName?.startsWith('Require MFA'));
    expect(slide.texts.UserWorkloadIncExc).toContain(' Groups\n - d000...0001\n Users\n - c000...0001');
});

test('explains what went wrong', async () => {
    await expect(deckFromJson('[]')).rejects.toThrow(/policy JSON/);
    await expect(deckFromJson('not JSON')).rejects.toThrow(/policy JSON/);
    answerFirst = (path) => (path.startsWith('/policies') ? { status: 403, body: { error: { message: 'Missing scope' } } } : undefined);
    await expect(deckFromTenant('token', {})).rejects.toThrow(/not allowed .* Missing scope/);
});

import fs from 'node:fs';
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MsalProvider } from '@azure/msal-react';
import { stubbedPublicClientApplication } from '@azure/msal-browser';
import { FluentProvider, teamsLightTheme } from '@fluentui/react-components';
import { afterEach, expect, test, vi } from 'vitest';
import App from './App';
import policies from './deck/testdata/policies.json';
import { readDeck } from './deck/testdata/readDeck';

const signIn = vi.hoisted(() => ({ ready: true }));
vi.mock('./auth', async (importOriginal) => ({
    ...await importOriginal(),
    get canSignIn() { return signIn.ready; },
}));

const openApp = (path, client = {}) => {
    window.history.pushState({}, '', path);
    const instance = {
        ...stubbedPublicClientApplication,
        initialize: async () => {},
        handleRedirectPromise: async () => null,
        initializeWrapperLibrary: () => {},
        addEventCallback: () => null,
        removeEventCallback: () => {},
        getLogger: () => ({ clone: () => ({ verbose() {}, info() {}, warning() {}, error() {}, trace() {} }) }),
        getAllAccounts: () => [],
        getActiveAccount: () => null,
        ...client,
    };
    render(
        <FluentProvider theme={teamsLightTheme}>
            <MsalProvider instance={instance}>
                <App />
            </MsalProvider>
        </FluentProvider>
    );
};

const generate = (json) => {
    fireEvent.click(screen.getByRole('tab', { name: 'Manual Generation' }));
    fireEvent.change(screen.getByRole('textbox'), { target: { value: json } });
    fireEvent.click(screen.getByRole('button', { name: 'Generate documentation' }));
};

afterEach(() => {
    signIn.ready = true;
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
});

test('opens on the home page', () => {
    openApp('/');
    expect(screen.getByText("What's new")).toBeInTheDocument();
    expect(document.title).toMatch(/^idPowerApp/);
});

test('asks for a sign-in before generating automatically', () => {
    const loginRedirect = vi.fn();
    openApp('/ca', { loginRedirect });
    expect(screen.getByText('Please sign in to generate documentation.')).toBeInTheDocument();
    fireEvent.click(screen.getAllByRole('button', { name: 'Sign In' })[0]);
    expect(loginRedirect.mock.calls[0][0].scopes).toContain('Policy.Read.All');
});

test('offers only manual generation when sign-in is not set up', () => {
    signIn.ready = false;
    openApp('/ca');
    expect(screen.getByText(/Sign-in is not set up/)).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: 'Sign In' })).not.toBeInTheDocument();
});

test('makes a deck from pasted policies without sending them anywhere', async () => {
    const template = fs.readFileSync('../powerpointgenerator/Assets/PolicyTemplate.pptx');
    const fetch = vi.fn(async () => new Response(template));
    vi.stubGlobal('fetch', fetch);
    let file;
    URL.createObjectURL = (blob) => { file = blob; return 'blob:deck'; };
    const click = vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});

    openApp('/ca');
    generate(JSON.stringify(policies));
    await waitFor(() => expect(click).toHaveBeenCalledOnce(), { timeout: 5000 });

    expect(click.mock.contexts[0].download).toBe('Conditional Access Policy Documentation.pptx');
    expect(readDeck(new Uint8Array(await file.arrayBuffer()))).toHaveLength(policies.value.length + 1);
    expect(fetch.mock.calls).toEqual([[expect.stringContaining('PolicyTemplate.pptx')]]);
});

test('says what is wrong with pasted text that holds no policies', async () => {
    openApp('/ca');
    generate('{"values":[]}');
    expect(await screen.findByText(/does not look like the policy JSON/)).toBeInTheDocument();

    fireEvent.click(screen.getByRole('button', { name: 'Dismiss' }));
    expect(screen.queryByText(/does not look like the policy JSON/)).not.toBeInTheDocument();
});

test('reports a failure', async () => {
    vi.stubGlobal('fetch', async () => new Response('', { status: 500 }));
    vi.spyOn(console, 'error').mockImplementation(() => {});
    openApp('/ca');
    generate('{"value":[]}');
    expect(await screen.findByText('Sorry something went wrong. Please try again.')).toBeInTheDocument();
});

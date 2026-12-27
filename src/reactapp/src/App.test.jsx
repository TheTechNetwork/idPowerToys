import { fireEvent, render, screen } from '@testing-library/react';
import { MsalProvider } from '@azure/msal-react';
import { stubbedPublicClientApplication } from '@azure/msal-browser';
import { FluentProvider, teamsLightTheme } from '@fluentui/react-components';
import { afterEach, expect, test, vi } from 'vitest';
import App from './App';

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

afterEach(() => { vi.unstubAllGlobals(); });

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

test('sends pasted policies without a token and reports a failure', async () => {
    const fetch = vi.fn().mockResolvedValue({ ok: false });
    vi.stubGlobal('fetch', fetch);
    openApp('/ca');
    fireEvent.click(screen.getByRole('tab', { name: 'Manual Generation' }));
    fireEvent.change(screen.getByRole('textbox'), { target: { value: '{"value":[]}' } });
    fireEvent.click(screen.getByRole('button', { name: 'Generate documentation' }));

    expect(await screen.findByText('Sorry something went wrong. Please try again.')).toBeInTheDocument();
    const [url, options] = fetch.mock.calls[0];
    expect(url).toMatch(/\/powerpoint$/);
    expect(options.headers['X-PowerPointGeneration-Token']).toBe('');
    expect(JSON.parse(options.body)).toMatchObject({ isManual: true, conditionalAccessPolicyJson: '{"value":[]}' });

    fireEvent.click(screen.getByRole('button', { name: 'Dismiss' }));
    expect(screen.queryByText('Sorry something went wrong. Please try again.')).not.toBeInTheDocument();
});

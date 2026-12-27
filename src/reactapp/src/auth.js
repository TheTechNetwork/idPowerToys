import { CacheLookupPolicy, InteractionRequiredAuthError, PublicClientApplication } from '@azure/msal-browser';
import { msalConfig } from './authConfig';

const loginRequest = {
    scopes: ['Agreement.Read.All', 'CrossTenantInformation.ReadBasic.All', 'Directory.Read.All', 'Policy.Read.All', 'User.Read'],
    prompt: 'select_account',
};

export const createMsalInstance = () => new PublicClientApplication({
    auth: {
        clientId: msalConfig.clientId,
        // Return to the page the app was opened on. These addresses are listed in the app registration.
        redirectUri: window.location.href.split(/[?#]/)[0],
    },
    cache: { cacheLocation: 'localStorage' },
});

const currentAccount = (instance) => instance.getActiveAccount() ?? instance.getAllAccounts()[0];

export const signIn = (instance) => instance.loginRedirect(loginRequest);

export const signOut = (instance) => instance.logoutRedirect({ account: currentAccount(instance) });

/**
 * Returns a token for the signed-in user, or "" when nobody is signed in.
 * Returns undefined when the user has to sign in again and the browser is leaving the page.
 */
export const getAccessToken = async (instance) => {
    const account = currentAccount(instance);
    if (!account) { return ''; }

    const request = { scopes: ['User.Read'], account };
    try {
        const response = await instance.acquireTokenSilent({
            ...request,
            // The hidden-iframe fallback needs a separate redirect page, so go to the sign-in page instead.
            cacheLookupPolicy: CacheLookupPolicy.AccessTokenAndRefreshToken,
        });
        return response.accessToken;
    } catch (error) {
        if (!(error instanceof InteractionRequiredAuthError)) { throw error; }
        await instance.acquireTokenRedirect(request);
        return undefined;
    }
};

# idPowerToys web app

A React app built with [Vite](https://vite.dev), tested with [Vitest](https://vitest.dev) and served by a [Cloudflare Worker](https://developers.cloudflare.com/workers/static-assets/). It needs Node.js 22.12 or newer.

There is no server code. The browser reads the policies from Microsoft Graph with the user's own sign-in, fills in the PowerPoint template and offers the file as a download.

In this folder you can run:

- `npm start`: runs the app on port 3000.
- `npm test`: runs the tests once.
- `npm run build`: writes the production build to the `build` folder.
- `npm run preview`: builds the app and serves it the way Cloudflare does, on port 8787.
- `npm run deploy`: sends the `build` folder to Cloudflare.

## Deploying

Connect the repository to a Worker called `idpowertoys` in the Cloudflare dashboard, under Workers & Pages, with these build settings:

| Setting | Value |
| --- | --- |
| Production branch | `main` |
| Root directory | `src/reactapp` |
| Build command | `npm run build` |
| Deploy command | `npx wrangler deploy` |

Cloudflare then deploys each change to `main`. The rest is in `wrangler.jsonc`, and the response headers are in `public/_headers`. The content security policy there only lets the app talk to Microsoft Graph and the Microsoft sign-in page.

## Setting up sign-in

Manual generation works without this. To let people sign in, the app needs its own app registration in the [Entra admin center](https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade):

1. Make a new registration. Choose accounts in any organizational directory, or only your own.
2. Add the platform "Single-page application" with the address of the site and a slash as the redirect URI, such as `https://idpowertoys.example.workers.dev/`. Add `http://localhost:3000/` to sign in while developing. One address for each site is enough.
3. Add these delegated Microsoft Graph permissions: `Agreement.Read.All`, `CrossTenantInformation.ReadBasic.All`, `Directory.Read.All`, `Policy.Read.All` and `User.Read`. An administrator has to consent to them.
4. Put the application (client) id in `src/authConfig.js`. It is public, not a secret.

A registration for only your own organization also needs `authority: 'https://login.microsoftonline.com/<tenant id>'` next to `clientId` in `src/auth.js`.

## The presentation

The code in `src/deck` is a JavaScript version of `../powerpointgenerator`, and uses its template, `Assets/PolicyTemplate.pptx`:

| Here | There |
| --- | --- |
| `graph.js`, `names.js`, `firstPartyApps.js` | `Graph` and `Infrastructure` |
| `policyText.js` | `PolicyViews` |
| `deck.js` | `DocumentGenerator.cs` |
| `pptx.js`, `notesXml.js` | Syncfusion |

`testdata/dotnetDecks.json` holds what the .NET version put on its slides for the made-up tenant in `testdata`. The tests compare the decks with it.

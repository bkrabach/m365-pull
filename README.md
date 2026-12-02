# m365-pull

A static SPA for downloading Teams chats and other M365 content from a single Microsoft tenant, with optional OneDrive sync for cross-device access.

- **Status:** working — two sources (Teams chats, call recordings + transcripts), browser + OneDrive destinations, cross-device state via OneDrive
- **Maintainer:** TBD *(set before sharing beyond yourself)*

## What it does

A static SPA that lets a signed-in M365 user pull selected content from their own tenant to local files or to their OneDrive.

- **Teams chats** — list, search/filter/sort, mark for sync, per-chat lookback windows, incremental delta-sync, cumulative archive
- **Call recordings** — discover all recordings you have access to by walking `/me/chats` and extracting `callRecordingEventMessageDetail` events (catches 1:1s, group chats, and scheduled meetings), then fetch transcripts via SharePoint REST
- **Destinations** — browser save dialog, or a configured OneDrive folder that syncs across all your devices
- **State** — marks, lastSync timestamps, and user preferences live in `/Apps/m365-pull/state.json` in your OneDrive. Sign in on another device and your view carries over.
- **No backend** — pure SPA. Tokens are MSAL.js-managed in the browser. Graph and SharePoint REST are called directly from the page.

## Prerequisites

- Node.js 20+
- Microsoft Edge (or any Chromium-based browser). Firefox and Safari are explicitly **not** supported by the production design — see the design doc for why.
- An Entra app registration in your tenant (one-time setup below).

## One-time Azure setup

1. Open the [Azure Portal](https://portal.azure.com) → **Microsoft Entra ID** → **App registrations** → **New registration**.
2. **Name:** `m365-pull` (anything descriptive — the user-facing name doesn't have to match).
3. **Supported account types:** *Accounts in this organizational directory only (single tenant)*.
4. **Redirect URI:**
   - Platform: **Single-page application (SPA)**
   - URI: `http://localhost:5173/auth-callback`
5. Under **Authentication**, add `https://<host>/auth-callback` as a **SPA** redirect and `https://<host>/.auth/login/aad/callback` as a **Web** redirect for each deployed hostname, including the custom domain. Enable **ID tokens** for the Web sign-in gate. AO does not edit bring-your-own registrations. Retain old redirects while the old site is serving.
6. Go to **API permissions** and add the following:

   **Microsoft Graph → Delegated:**
   - `User.Read` (sign-in, read profile)
   - `Chat.Read` (Teams chats and call-recording events source)
   - `Files.Read.All` (resolve SharePoint sharing URLs for recordings)
   - `Files.ReadWrite.AppFolder` (cross-device state in OneDrive)
   - `Files.ReadWrite` (OneDrive destination, if you'll use it)
   - `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `ChannelMessage.Read.All` (Teams channels)
   - `offline_access`, `openid`, `profile` (MSAL sign-in and token refresh)

   **Office 365 SharePoint Online → Delegated:**
   - `Sites.Read.All` (acquire a SharePoint resource token to fetch transcript files via SharePoint REST)

   Then click **Grant admin consent for [your tenant]**. Some permissions need admin approval — file a request with your tenant admin if you don't have it.
7. From the **Overview** tab, copy:
   - **Application (client) ID**
   - **Directory (tenant) ID**

## Local development

```bash
cd m365-pull
npm install
mkdir -p public
cp ao-config.example.json public/ao-config.json  # then replace both placeholder IDs
npm run dev
```

`public/ao-config.json` is gitignored. These are public identifiers, not credentials; never put secrets or tokens in this file. Its schema is:

```json
{
  "AZURE_WEB_CLIENT_ID": "<your-Graph-consented-application-client-id>",
  "AZURE_TENANT_ID": "<your-tenant-id>"
}
```

Open `http://localhost:5173` in Edge. Click **Sign in**. Complete the Entra redirect. You should land back on the page signed in, ready to load chats or meetings.

If the redirect lands on a page that complains about a redirect URI mismatch, go back to your Entra app registration and add the exact URL you're using (including port) as a SPA redirect URI.

## Production build

```bash
npm run build
```

Produces a `dist/` directory without build-time auth settings. The app fetches `/ao-config.json` before initializing MSAL. Missing or invalid settings show an error instead of starting sign-in with the wrong registration.

The Vite `public/` directory is served only during development and is **not copied into production builds**. AO supplies `/ao-config.json` at container startup. For another static host, serve that endpoint separately alongside `dist/`. `vite preview` alone cannot supply runtime settings.

## Deploy

The v2 `amplifier-online.yaml` describes one `web` static service on Container Apps. It keeps tenant-only edge sign-in and the anonymous `/auth-callback` used by MSAL. The Graph-consented registration is `fcf2f5d1-898d-42bc-b989-3e8be37bc374`, matching the production GitHub build variable at migration time. AO publishes it as `AZURE_WEB_CLIENT_ID` in `/ao-config.json`; Graph/SharePoint scopes and browser storage behavior are unchanged.

```bash
amplifier-online manifest validate
amplifier-online cicd check
git push origin <branch>
# Infrastructure changes only:
amplifier-online up --dry-run
amplifier-online up
amplifier-online deploy --ref <branch>
amplifier-online status
amplifier-online logs
```

Deploy builds committed code from **GitHub**, not your local tree. v2 uses Azure Pipelines; there is no automatic push-to-deploy or PR preview environment. Security headers now live under `services.web.static.headers`; AO provides SPA fallback, except missing `/assets/` paths return 404.

### Migration status and cutover

The project has been adopted into AO v2 from `ao-v2` commit `0316ff0`, and `brkrabac@microsoft.com` now has owner access. The first Azure Pipelines deploy, run [146258](https://dev.azure.com/msctoproj/MADE%20Exploration/_build/results?buildId=146258), succeeded. The generated host's `/health` reports full commit `0316ff0abb4a51aabfc326383a7838996fb457b2`.

The generated service URL is `https://m365-pull-web.livelysea-7d934004.westus2.azurecontainerapps.io`; the canonical URL is now **https://m365-pull.amplifier.ms/**. Its registration has both hostnames' **Web** `/.auth/login/aad/callback` and **SPA** `/auth-callback` redirects; ID tokens are enabled. The callback path, not just the origin, must match MSAL's request. The user confirmed sign-in and Graph functionality at the generated URL.

The old Static Web App remains intact but no longer receives traffic from the custom hostname. The v1 deploy workflow is disabled in GitHub (`disabled_manually`, ID `300539723`), with no queued or running jobs, and removed on this branch so it cannot publish runtime-only v2 code to SWA. Do not re-enable or manually dispatch it from an old revision. Keep `amplifier-online.v1.yaml` and `staticwebapp.config.json` as historical references until cleanup is complete.

1. Adoption is complete. Do not repeat `up --adopt`; use `up` for infrastructure changes. There is no v1 rollback command.
2. Preserve the old registration redirects while the old site is in use.
3. Verify `/health` reports the deployed commit. Test browser sign-in, Teams chat/channel loading, a recording download, and OneDrive sync. Verify callback assets and `/ao-config.json` load after a sign-in round trip, including an expired platform session; local browser tests cannot establish the live gate's behavior.
4. Custom-domain cutover is complete: DNS resolves to the Container App, `amplifier-online up` succeeded, and Azure shows `SniEnabled` with managed certificate `ao-m365-pull-amplifier-ms`. The custom URL's `/health` returns HTTP 200 with TLS verification successful and exact commit `0316ff0abb4a51aabfc326383a7838996fb457b2`. The image digest was retained. The root redirects to the expected tenant/client registration and `/ao-config.json` rejects anonymous access with 401.
5. A fresh browser load of the custom URL renders the app's sign-in screen. Final user confirmation of sign-in/Graph **after the DNS cutover**, and separate approval for old-site deletion, are pending. After approval, remove the remaining v1 configuration, merge the branch, and run `amplifier-online adopt cleanup` to remove only the old Static Web App.

Do not destroy an old project or registration as part of this migration without checking the exact resources and getting separate approval.

Verified DNS records (keep these for the v2 custom hostname):

| Type | Name | Value |
|---|---|---|
| TXT | `asuid.m365-pull.amplifier.ms` | `B46DD12768ABD4AB13B44F835206532B960FE84B32A859D02863DC890266779C` |
| CNAME | `m365-pull.amplifier.ms` | `m365-pull-web.livelysea-7d934004.westus2.azurecontainerapps.io` |

The DNS owner added TXT and changed CNAME; AO then issued and bound the certificate. Do not run cleanup until the custom URL's sign-in/Graph check passes and deletion is explicitly approved. The one inventoried cleanup target is `Microsoft.Web/staticSites/m365-pull-web` in `ao-m365-pull-rg`, default hostname `lemon-pond-08fb3c91e.7.azurestaticapps.net`; it is distinct from the v2 `Microsoft.App/containerApps/m365-pull-web`.

Registration readiness is verified by a fresh portal load: the custom-domain `/.auth/login/aad/callback` is under **Web** (moved from its former SPA classification), and `/auth-callback` stays under **SPA**. Generated-host and old SWA `/auth-callback` entries remain. Graph permissions and ID-token settings were not changed during this correction.

## Sharing this repo

The app bundle has no baked-in tenant configuration. The deployment manifest does identify this project's public Entra registration; forks must replace `client_app_id` with their own registration and obtain the required admin-consented Graph/SharePoint permissions. Never commit credentials, tokens, or local runtime settings.

## Open items

- [ ] Information governance review on browser-download exfiltration risk
- [ ] Named maintainer (replace `TBD` above)

# m365-pull

A static SPA for downloading Teams chats and other M365 content from a single Microsoft tenant, with optional OneDrive sync for cross-device access.

- **Status:** working — two sources (Teams chats, call recordings + transcripts), browser + OneDrive destinations, cross-device state via OneDrive
- **Maintainer:** TBD *(set before sharing beyond yourself)*

## What it does

A static SPA that lets a signed-in M365 user pull selected content from their own tenant to local files or to their OneDrive.

- **Teams chats** — list, search/filter/sort, mark for sync, per-chat lookback windows, incremental delta-sync, cumulative archive
- **Call recordings** — discover all recordings you have access to by walking `/me/chats` and extracting `callRecordingEventMessageDetail` events (catches 1:1s, group chats, and scheduled meetings), then fetch transcripts via SharePoint REST
- **Destinations** — browser save dialog, or a configured OneDrive folder that syncs across all your devices
- **State** — marks, lastSync timestamps, and user preferences live in `/m365-pull/settings/state.json` in your OneDrive. The fixed path does not depend on an app registration's client ID or display name, so replacing a registration does not select a new settings folder. Sign in as the same user on another device to sync.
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
   - `Files.ReadWrite` (cross-device state and OneDrive archive destination)
   - `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `ChannelMessage.Read.All` (Teams channels)
   - `offline_access`, `openid`, `profile` (MSAL sign-in and token refresh)

   **Office 365 SharePoint Online → Delegated:**
   - `Sites.Read.All` (acquire a SharePoint resource token to fetch transcript files via SharePoint REST)

   Then click **Grant admin consent for [your tenant]**. Some permissions need admin approval — file a request with your tenant admin if you don't have it.
7. From the **Overview** tab, copy:
   - **Application (client) ID**
   - **Directory (tenant) ID**

### State storage and registration rotation

Settings use the ordinary OneDrive path `/m365-pull/settings/state.json`, not
`special/approot` or a folder derived from the registration's name. This location
is independent of the configurable archive destination. State sync uses
`Files.ReadWrite`, which allows access to the signed-in user's OneDrive (not only
an app folder), just as archive saves do. A replacement registration needs that
delegated permission consented, along with the other permissions above.

On first use the app creates missing `m365-pull` and `settings` folders. It reads
and merges existing settings on initial load before enabling saves; permission, download, malformed-state,
and unsupported-schema errors must not be treated as a new empty file. Browser
local storage is retained and supplies current settings when the new file does
not exist. Old `Apps/.../state.json` files are **not** automatically imported,
moved, renamed, or deleted. If data exists only in an old file, it needs a
separate, explicit recovery rather than an automatic overwrite.

Each later save checks that remote state is still readable and valid, then writes
the current local snapshot. This preserves explicit re-favorite and unhide actions.
As before, simultaneous saves on different devices are last-writer-wins; this is
not a transactional multi-device store.

After a registration rotation, update AO's runtime client ID and configure the
replacement registration's sign-in redirects and delegated permissions as usual.
The settings path stays the same. This avoids registration-specific storage; it
does not remove the need to renew authentication and consent.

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

The AO v2 migration and old-site cleanup are complete. `brkrabac@microsoft.com` has owner access. The first Azure Pipelines deploy, run [146258](https://dev.azure.com/msctoproj/MADE%20Exploration/_build/results?buildId=146258), shipped migration commit `0316ff0abb4a51aabfc326383a7838996fb457b2`. For subsequent deployments, `/health` reports the commit actually built by the pipeline; compare it with the intended pushed revision.

The generated service URL is `https://m365-pull-web.livelysea-7d934004.westus2.azurecontainerapps.io`; the canonical URL is **https://m365-pull.amplifier.ms/**. Its registration has both hostnames' **Web** `/.auth/login/aad/callback` and **SPA** `/auth-callback` redirects; ID tokens are enabled. The callback path, not just the origin, must match MSAL's request. The user confirmed sign-in and Graph functionality at the generated URL and again at the custom URL after DNS cutover.

After the user's explicit approval, `amplifier-online adopt cleanup --yes` deleted the old `Microsoft.Web/staticSites/m365-pull-web`. The Static Web Apps list is empty and a direct read of that resource returns `ResourceNotFound`. Generic resource-group inventory briefly retained a stale entry; the provider-specific reads establish deletion.

The same-named v2 Container App, DNS, certificate, and Graph registration remain intact. The custom URL continued returning the deployed v2 commit over valid HTTPS after cleanup. The obsolete v1 manifest backup, SWA configuration, and GitHub deploy workflow have been removed; their history remains in Git. Do not re-enable the old workflow or redeploy v1 from an old revision.

For day-two operations:

1. Push code, then run `amplifier-online deploy --ref main` (or the intended pushed branch). Push alone does not deploy.
2. Change infrastructure only through `amplifier-online.yaml` and `amplifier-online up`; do not repeat `up --adopt`. There is no v1 rollback command.
3. Verify `/health` reports the intended deployed commit, plus browser sign-in and the changed feature.

Azure shows `SniEnabled` with managed certificate `ao-m365-pull-amplifier-ms`. The root redirects to the expected tenant/client registration and `/ao-config.json` rejects anonymous access with 401. The migration did not change Graph/SharePoint permissions or browser storage behavior. Recording download, OneDrive sync, and expired-platform-session callback recovery were not independently reverified during this migration; see deployment notes for coverage.

Do not destroy an old project or registration as part of this migration without checking the exact resources and getting separate approval.

Verified DNS records (keep these for the v2 custom hostname):

| Type | Name | Value |
|---|---|---|
| TXT | `asuid.m365-pull.amplifier.ms` | `B46DD12768ABD4AB13B44F835206532B960FE84B32A859D02863DC890266779C` |
| CNAME | `m365-pull.amplifier.ms` | `m365-pull-web.livelysea-7d934004.westus2.azurecontainerapps.io` |

The DNS owner added TXT and changed CNAME; AO issued and bound the certificate. The retired hostname is `lemon-pond-08fb3c91e.7.azurestaticapps.net`; it is no longer a supported app endpoint.

Registration readiness is verified by a fresh portal load: the custom-domain `/.auth/login/aad/callback` is under **Web** (moved from its former SPA classification), and `/auth-callback` stays under **SPA**. Generated-host and old SWA `/auth-callback` entries remain. Graph permissions and ID-token settings were not changed during this correction.

## Sharing this repo

The app bundle has no baked-in tenant configuration. The deployment manifest does identify this project's public Entra registration; forks must replace `client_app_id` with their own registration and obtain the required admin-consented Graph/SharePoint permissions. Never commit credentials, tokens, or local runtime settings.

## Open items

- [ ] Information governance review on browser-download exfiltration risk
- [ ] Named maintainer (replace `TBD` above)

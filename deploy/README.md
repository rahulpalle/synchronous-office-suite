# Synchronous hosted beta

The hosted workspace signs users in, stores account data on the server and opens Office files in a shared Collabora session. The standalone browser workspace started by `npm start` uses a separate storage and editor engine. Existing browser users can export a workspace backup under Settings and restore it after signing in.

## Deploy on a Linux host

Use a Linux host with Docker Engine, Docker Compose v2, a persistent disk and a publicly routable address. Point the workspace, editor and TURN DNS records to that address. The editor must resolve and reach the workspace HTTPS hostname from its container. Allow inbound TCP 80 and 443, TCP and UDP 3478 and UDP 49160–49200. HTTP/3 also uses UDP 443. Keep application port 8090 and editor port 9980 on the private container network. Use distinct hostnames for the editor and workspace.

From the repository root:

```sh
cd deploy
umask 077
cp .env.example .env
openssl rand -hex 32
```

Set the three hostnames, the public IP and the generated TURN secret in `.env`. If the host is behind one-to-one NAT, set the coturn external mapping in the form `public-ip/private-ip` for its actual relay interface. Relay allocations on private destination networks are denied. The supplied relay offers TURN over UDP and TCP on 3478. Networks requiring TURN over TLS on 443 need a separately configured TLS relay.

```sh
docker compose --env-file .env config --quiet
docker compose up -d --build
docker compose ps
```

The proxy obtains public certificates and forwards editor WebSockets. The workspace runs as an unprivileged user with a read-only root filesystem. Its named data volume holds accounts, sessions, file revisions and published shares. Use a single application replica and a single editor instance for this configuration. Set `OFFICE_IMAGE` to a compatible supported Collabora release if required. The pinned test build is Collabora Online Development Edition. Collabora describes CODE as a rolling release without a production SLA. [Collabora editions](https://www.collaboraonline.com/faqs/)

### Public browser workspace on Vercel

The production `synchronousoffice` project serves the full browser editors. Messages and shared whiteboards use its Node function at `/api/collab` and the private `synchronousoffice-messages` Blob store. The store is linked to the project's Production environment. Keep the generated `BLOB_READ_WRITE_TOKEN` server-side. Deploying a new version to this same project preserves accounts, conversations, attachments and boards.

Pushing to `main` on `rahulpalle/synchronous-office-suite` triggers a production build in the connected `synchronousoffice` Vercel project. The build verifies the Office runtime and packages the browser editors, collaboration API and scheduled refresh function. A successful deployment serves [the public workspace](https://synchronousoffice.vercel.app/).

For a manual deployment, install the npm dependencies and Office runtime, then run `node deploy/vercel-preview.mjs`. In the printed directory, run `vercel deploy --prebuilt --prod --project synchronousoffice`.

New restricted file links use the dedicated **Synchronous Office Workspace** Supabase project. Apply the migration under `supabase/migrations`, set `SYNCHRONOUS_FILES_SUPABASE_URL` and the server-only `SYNCHRONOUS_FILES_SUPABASE_SECRET` in Vercel Production, then redeploy. File accounts use the sign-in form in **Share**. A new file link uses a version 7 UUID and a separate, HTTP-only session cookie. Older version 4 links continue to authenticate with their original store. The database function is executable only by the server role.

**Export Synchronous file** creates a portable `.sync` containing the current revision. **New → Import Files** imports an independent editable copy and accepts older `.syncfile` downloads. For collaboration, open **Share**, grant the recipient's file account **Editor** access, and copy the restricted link.

The **Shared** library lists files by their cloud ID after sign-in, with Owner, Editor, and Viewer roles. Apply the Shared library migration before deploying the browser and API changes.

Connected Scout models on the public workspace require server-side Vercel Production secrets `OPENAI_API_KEY` and/or `ANTHROPIC_API_KEY`. The default model IDs are `gpt-6.2-sol` and `claude-opus-5-5`, with optional overrides in `SYNCHRONOUS_MODELS`. Guests can use the configured models and workspace tools without a daily message quota. Provider billing and concurrency limits apply. Guests can copy their guest ID from Shared to receive a restricted file invitation. Clearing the browser’s guest cookie removes access under that ID.

For connected apps on Vercel, configure `SYNCHRONOUS_PROVIDER_KEY` (32 random bytes encoded as hex) and the Google or Microsoft OAuth client ID and secret shown in connection settings. Register each selected app’s callback on the production origin. Guests authorize their own provider accounts. The public deployment stores short-lived grants encrypted in the private workspace store, scoped to the browser and its current workspace identity.

To exercise the live service, set `WORKSPACE_TEST_URL=https://synchronousoffice.vercel.app` and run `npm run test:public-messages` with Playwright Chromium installed (or set `CHROME_PATH` to a Chrome executable). This creates disposable accounts and private test conversations on that deployment.

### Vercel front door for the signed-in beta

To use a Vercel project as the public entry point, set `BETA_HOST` to its public domain and `BETA_UPSTREAM_HOST` to the workspace server’s DNS name. Point `BETA_UPSTREAM_HOST`, `EDITOR_HOST` and `TURN_HOST` at the Linux host. Caddy serves TLS for the upstream workspace and editor. The workspace checks requests against the public origin, Collabora calls WOPI directly through the upstream hostname, and browsers reach TURN directly.

From the repository root, generate the Vercel routing package and deploy it to the new project with the authenticated CLI.

```sh
front_door=$(node deploy/vercel-front-door.mjs https://workspace-origin.example.com)
vercel link --cwd "${front_door}" --project synchronous-meetings-beta
vercel deploy --cwd "${front_door}" --prebuilt --prod
```

Use a public production deployment so signed-out guests can reach the invite. Verify login cookies, `/healthz`, and public and private meeting joins on the public domain before sharing a link.

When deploying the Node backend directly behind an HTTPS rewrite, set `SYNCHRONOUS_UPSTREAM_ORIGIN` to the exact HTTPS origin reached by the rewrite. Keep `SYNCHRONOUS_ORIGIN` on the public workspace domain. This accepts the upstream hostname on the server while retaining the public domain for browser requests and invite links.

Compose builds the black editor surfaces, dialog colors and Writer page outline into the editor image. When changing `OFFICE_IMAGE`, rebuild the image and run the hosted Office test with `SYNCHRONOUS_WRITER_PAGE_THEME=1` to check the page edges and collaborative editing.

Monitor `https://<workspace-host>/healthz` for the database and `/readyz` for editor discovery. Monitor free disk, container restarts, memory, certificate expiry and elapsed time since the last successful off-host backup. Readiness can cache successful discovery for five minutes. Use a two-account document edit to exercise the WebSocket and WOPI path after upgrades.

## Accounts and documents

```sh
docker compose exec -T workspace node beta/server.mjs invite tester@example.com
docker compose exec -T workspace node beta/server.mjs recover tester@example.com
```

The first command prints an invitation bound to that address and valid for 48 hours. Deliver the link privately to its intended recipient. The second command issues a 30-minute, single-use password reset. Verify the person's identity before delivering a reset. Completing it invalidates their application sessions and editor access tokens. Store these links like credentials. Users can sign out through Settings.

For live editing, open a Doc, Sheet, Slide or Drawing, choose **Manage document editors**, grant access to an existing beta account and share the displayed link. The recipient can also find it under the corresponding app in the sidebar. The owner retains revision history. A file menu's **Share…** action publishes a separate review copy with its own permissions. Removing someone from the editor list revokes workspace access and WOPI tokens. Removing an editor starts a fresh live session from the saved revision for the remaining editors. The old room loses access to all future reads and writes. Copies already downloaded remain with their recipients.

Each hosted workspace account has 10 GB (10,000,000,000 bytes) for workspace files, saved versions, archives and records, including items in Trash. The server accepts individual native files up to 32 MiB and limits workspace metadata to 16 MiB per account. Published review copies have separate size limits. Browser recovery archives and administrator backups contain private user content.

## Read-only chart databases

Set `SYNCHRONOUS_REPORT_SOURCES` to a JSON array of approved SQLite views. Each entry specifies a source ID, display name, absolute database path, view, allowed columns, and the beta account IDs that can use it. Mount the reporting database inside the workspace container with read access. Use a separate reporting database for this feature.

```json
[
  {
    "id": "sales-summary",
    "name": "Sales summary",
    "database": "/data/reporting.sqlite",
    "view": "sales_summary",
    "columns": ["region", "revenue"],
    "accounts": ["beta-account-id"]
  }
]
```

Choose **Data source → Database view** in Charts. Local standalone workspaces can omit `accounts`. Use a view that filters or aggregates to the report limits of 10,000 rows, 128 fields and 2 MB. For saved beta reports, the server can keep the configured view current on a schedule while the browser is closed. Reports load the refreshed data when opened. In the standalone workspace, refresh runs while the report is open and visible.

For account-specific rows, set `accountColumn` to the view column containing beta account IDs. Keep this column out of `columns` and list the accounts allowed to connect. The server binds the signed-in account to the view query and caches scheduled results separately per account. Publishing a chart still shares the selected aggregate snapshot through its review link.

## Connected accounts and AI

Set the optional Google and Microsoft client variables in the deployment environment before offering cloud mail, files, events or OneNote. Use the HTTPS workspace host as the base for these redirect paths.

| Provider | Redirect paths |
| --- | --- |
| Google | `/api/accounts/gmail/callback`, `/api/accounts/drive/callback`, `/api/calendars/google/callback` |
| Microsoft | `/api/accounts/outlook/callback`, `/api/accounts/onedrive/callback`, `/api/calendars/microsoft/callback`, `/api/onenote/callback` |

Enable the requested Google APIs and obtain provider consent for the intended testers. Set a separate 32-byte hex key in `SYNCHRONOUS_PROVIDER_KEY` to store each account’s provider grants encrypted and renew them after restarts. Generate it with `openssl rand -hex 32` and retain it in your secret store for recovery. Without this key, users reconnect after the service restarts. Disconnecting removes the stored grant. Users can also revoke consent at their provider.

To offer shared assistant models, set `OPENAI_API_KEY` and an explicit comma-separated `SYNCHRONOUS_MODELS` allowlist. Users can also connect a personal Responses API model under **Settings → Assistant**. Synchronous verifies the model with a short tool call. With `SYNCHRONOUS_PROVIDER_KEY` configured, personal model credentials are encrypted per account and survive a restart. Otherwise the server holds the connection in memory for up to 12 hours. **Disconnect model** removes the credential. Test integrations with a disposable tenant, a consenting recipient and a test document. Keep deployment secrets in the host's secret store or restricted environment file.

**Billing** uses the Stripe customer portal. Enable the portal in Stripe, set `SYNCHRONOUS_STRIPE_SECRET`, and map each billed account's lowercase email to its existing Stripe customer ID in `SYNCHRONOUS_STRIPE_CUSTOMERS`. Use credentials and customer IDs from the same Stripe environment.

**SMS** uses Twilio Verify for phone verification and a Messaging Service for password-change alerts. Set `SYNCHRONOUS_TWILIO_ACCOUNT`, `SYNCHRONOUS_TWILIO_TOKEN`, `SYNCHRONOUS_TWILIO_VERIFY`, and `SYNCHRONOUS_TWILIO_MESSAGING`. Users must verify their number and opt in to security alerts. Users can disable alerts or remove their number in Settings.

## Back up and recover

Close active editing sessions before a maintenance window so the engine can write outstanding changes. With sufficient free space on a private backup disk, run:

```sh
./backup.sh /absolute/private/backup/workspace.tgz
```

The script stops the workspace briefly, captures the complete data volume, then starts the service again. It refuses to overwrite a backup. Encrypt the result and keep a copy off-host. Schedule it according to the beta's agreed recovery window. The archive includes account hashes, session records and sharing keys. Limit access accordingly.

On a fresh deployment, configure the same origin, build the workspace image and restore into an empty workspace data volume:

```sh
docker compose build workspace
./restore.sh /absolute/private/backup/workspace.tgz
docker compose up -d
```

Restoration verifies SQLite integrity in a staging directory. A failed validation leaves the empty volume available for a retry. It refuses an occupied data directory. Protect the TLS certificate volume and deployment secrets separately. A restored backup includes access grants as of its timestamp. Revoke sessions and shares that changed after the recovery point before reopening access.

## Release checks

`npm run test:hosted` checks account isolation, invitation redemption, session invalidation, concurrent metadata writes, ACLs, persistence after restart and TURN credential issuance. Use Node 22.13 or later. The pinned workspace image supplies Node 24.

`npm run test:hosted-office` uses Chromium, Python 3, real temporary accounts and a separate Collabora test server. Set `BETA_TEST_EDITOR_ORIGIN` to the editor's browser-accessible URL, `BETA_TEST_WOPI_ORIGIN` to the address it can reach on the test host, and `BETA_TEST_PORT` if using a port other than 19285. Configure that WOPI host in the editor allowlist. `CHROME_PATH` optionally selects an installed Chromium executable. Set `BETA_TEST_BROWSER=webkit` to run the same checks with the Playwright WebKit browser. `npm run test:turn` uses test TURN service credentials and forces two browser contexts through the relay.

Use the repository’s rebuilt Office image and set `SYNCHRONOUS_WRITER_PAGE_THEME=1` when running the live suite to include Scout selection edits in Writer, Calc, Impress, and Draw. The tests check the saved content and original file IDs. `npm run test:hosted-scout` checks the selection bridge in Chromium with a simulated editor.

After deploying, set `BETA_QA_EMAIL` and `BETA_QA_INVITE` for a new disposable account on the target domain and run `npm run test:deployed`. The test redeems the invitation, edits a document through the proxy, verifies the downloaded DOCX and checks a recalculated XLOOKUP in a downloaded XLSX. To test collaboration on the same deployment, also set `BETA_QA_PEER_EMAIL` and `BETA_QA_PEER_INVITE` for a second disposable account. The test grants that account edit access and checks that both people’s contributions appear in its export. It uses the system’s normal DNS and certificate validation by default.

Before external invitations, use the actual beta domains and two separate networks to verify sign-in, a shared DOCX edit, XLSX recalculation and save, meeting media and screen sharing. Check the target host's backup and restoration, real provider consent for any enabled integrations and actual phone browsers offered to testers.

For the meeting check, choose **Start meeting** in the signed-in workspace. Choose **Public link** for immediate entry after you start, or **Private · Host approval** to admit each guest yourself. Copy the invite from the room and open that exact link on a second device on cellular without a beta session. Turn on both cameras and microphones, then verify each person can see the other camera and hear speech in both directions.

`npm run test:hosted-meeting` checks the guest path and two-way WebRTC media with two isolated Chrome profiles and synthetic devices. With `BETA_TEST_REQUIRE_RELAY=1`, `SYNCHRONOUS_TURN_URLS` and `SYNCHRONOUS_TURN_SECRET`, the test forces both profiles through the relay and verifies the selected candidate pair.

Set `BETA_TEST_MEETING_ORIGIN` to the deployed HTTPS origin and provide `BETA_QA_EMAIL` and `BETA_QA_INVITE` for a fresh disposable organizer to run the same browser check against the public host. Use `BETA_TEST_REQUIRE_RELAY=1` to verify its configured relay. The test creates a meeting and exercises both public entry and private admission.

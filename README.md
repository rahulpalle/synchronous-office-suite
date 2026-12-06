# Synchronous (office suite)

Synchronous is a browser workspace for documents, spreadsheets, presentations, drawings, notes, projects, and calendars.

## Run locally

Install Node.js 22.13 or newer with npm, Python 3 available as `python3`, Git, and a current browser. Node.js 20 is sufficient to run the standalone workspace. The full test suite also runs hosted-beta tests that require Node.js 22.13 or newer.

```sh
git clone https://github.com/rahulpalle/synchronous-office-suite.git
cd synchronous-office-suite
npm ci
npm start
```

The repository is private, so clone with a GitHub account that has access. On first start, npm downloads the Office engine from the ZetaOffice CDN, verifies its pinned checksums, and uses Python to build the editor command catalog. The runtime is stored in `office/runtime/` for subsequent starts. The standalone workspace runs without Docker, an account, or API keys.

Open [http://127.0.0.1:8080](http://127.0.0.1:8080) and use **New** to create a file. The first Office file may take a moment to open while the editor loads. Press `Ctrl+C` in the terminal to stop the server.

If port 8080 is already in use, start the server on another port and open the matching address.

```sh
SYNCHRONOUS_PORT=8083 npm start
```

Local workspace files and history are tied to the browser profile and address, including the port. Use **Workspace settings → Download backup** before clearing browser data or moving to another profile, computer, or address.

## Use the sidebar assistant

Open the assistant in the upper right. Choose a folder or project in the workspace selector, or attach a file with **+**. Each completed action includes a link to its result. Built-in commands work without an API key.

- `Create a project called Launch with tasks Review budget, Schedule kickoff and Send invitations`
- `Add task "Approve budget" to "Launch" assigned to "Mina" due 2026-12-15`
- `Create note "Decisions": "Review the timeline", then move "Decisions" to "Launch"`
- `Schedule a meeting "Design review" tomorrow at 2 pm to 3 pm`
- `Turn this sheet into a presentation with charts`

Scheduling adds a workspace calendar entry. An email request creates an editable draft. Open **+ → Task examples** for more commands.

In **Settings → Assistant**, choose the model, set the default for workspace context, and enable or disable changes. A connected model can read files in the selected scope, draft content, and run workspace actions. Connecting a personal OpenAI model tests tool calling before saving the connection. **Settings → Connections** manages Google and Microsoft integrations. Signed-in users can change their password under **General**.

## Run tests

From the repository root, install Playwright's Chromium browser and run the suite.

```sh
npx playwright install chromium
npm test
```

For the account-based deployment with collaborative editing, see the [hosted beta setup](deploy/README.md).

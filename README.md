# Claude for Outlook

An Outlook add-in that opens a Claude task pane next to your mail.

**When you're reading a message:** Summarize, Action items, Draft reply (opens a reply already filled in), or ask any question about the email.
**When you're writing a message:** Improve draft, Make shorter, More formal (replaces the draft body after you click **Replace draft**), or ask anything.

Responses stream in live. The default model is Claude Opus 5.5; you can switch to Sonnet 5.5 or Haiku 5.5 in settings.

## How it works

- `manifest.xml` adds an **Ask Claude** button to the ribbon in read and compose windows. It works in classic Outlook, new Outlook for Windows, Outlook on the web and Mac.
- `src/taskpane/` is the task pane UI (HTML/CSS/TypeScript, bundled with webpack).
- `src/taskpane/claude.ts` calls the Claude API from the browser with the official `@anthropic-ai/sdk`. On Opus/Sonnet it turns on the server-side refusal fallback (`fallbacks: "default"`).
- There is no backend. Your API key is stored in the add-in's `localStorage` on your own device and goes only to `api.anthropic.com`. That's fine for personal use. Before giving this to other people, put a small server in between that holds the key (see "Going further").

## Hosted version (normal use)

Every push to `master` builds the add-in and deploys it to GitHub Pages at https://jewaldt27.github.io/outlook-claude/ (workflow: `.github/workflows/pages.yml`). The build also writes `dist/manifest.xml`, a copy of `manifest.xml` whose URLs point at that site. Set the `ADDIN_URL` environment variable to build for a different host.

To install the hosted add-in for your Microsoft 365 account, run `npm run build`, then:

```powershell
npx -p @microsoft/m365agentstoolkit-cli atk install --xml-path dist\manifest.xml --interactive false
```

Once it's installed, Outlook loads the add-in from GitHub Pages, so nothing has to run on your PC. To ship a change, push to `master`; Outlook picks up the new version the next time it opens the panel.

## Run it locally (development)

You need Node.js 20 or later and an Anthropic API key from https://console.anthropic.com/.

```powershell
npm install
```

First install (once):

```powershell
npm run sideload
```

`npm run sideload` sets up a trusted localhost HTTPS certificate (the first run asks you to approve it), starts the dev server at `https://localhost:3000`, and installs the add-in for the Microsoft 365 account you're signed in with. It also turns on Office's add-in debugging and runtime logging, which make Outlook show developer warnings. Turn them off afterwards:

```powershell
npx office-addin-dev-settings runtime-log --disable
```

```powershell
npx office-addin-dev-settings debugging manifest.xml --disable
```

Day to day, once it's installed, just run the server while you use Outlook:

```powershell
npm start
```

Open any email and click **Ask Claude** on the ribbon. The first time it opens, enter your API key under ⚙. To uninstall, run `npm run stop`.

### Sideloading by hand (Outlook on the web / new Outlook)

1. Run `npm run dev-server` and leave it running.
2. Open https://aka.ms/olksideload. This opens **Add-ins for Outlook → My add-ins**.
3. Under **Custom Addins**, choose **Add a custom add-in → Add from file…** and select `manifest.xml`.

## Scripts

| Script | What it does |
|---|---|
| `npm start` | Start the HTTPS server on port 3000 that the add-in loads from |
| `npm run sideload` / `npm run stop` | Install the add-in with debugging on, or uninstall it |
| `npm run dev-server` | Same as `npm start` |
| `npm run build` | Production build into `dist/` |
| `npm run typecheck` | Type-check with `tsc` |
| `npm run validate` | Validate `manifest.xml` |

Note: TypeScript is pinned to 6.x on purpose. TypeScript 7 (the native compiler) no longer has the JavaScript API that `ts-loader` uses.

## Going further

- **Deploying for others:** host `dist/` on any HTTPS host, replace every `https://localhost:3000` in `manifest.xml` with that URL, and put the API key behind a small proxy rather than in each user's browser. Then deploy the manifest through the Microsoft 365 admin center (Integrated Apps).
- **More actions:** add a button in `taskpane.html` with a `data-action` attribute and a matching case in `buildInstruction()` in `taskpane.ts`.

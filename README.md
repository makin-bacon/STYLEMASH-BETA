# StyleMash

StyleMash is a **local-only** browser tool for standardizing text formatting in Microsoft Word documents. Drag in a `.docx`/`.dotx` file, see every distinct text style and appearance it contains (whether from a named Word style or ad-hoc direct formatting), merge groups of them into clean named styles, and save the result — all without ever installing Word or uploading the file anywhere. Everything runs in your browser; the document never leaves your machine.

## Requirements

You need **Node.js** and **npm** installed to run this project. If you already have them, skip to [Install and run](#install-and-run).

### Installing Node.js

StyleMash needs a current LTS release of Node — **Node 20.19+ or 22.12+** (Node 18 is too old for the build tool, Vite 8). (An odd-numbered release like Node 21 or 23 will hit dependency issues — see [Troubleshooting](#troubleshooting).)

Check what you already have:

```bash
node --version
npm --version
```

If that fails, or shows an unsupported version, install Node with one of these:

- **macOS**: `brew install node` (via [Homebrew](https://brew.sh)), or download the installer from [nodejs.org](https://nodejs.org)
- **Windows**: download the installer from [nodejs.org](https://nodejs.org)
- **Any OS (recommended if you'll switch Node versions often)**: use [nvm](https://github.com/nvm-sh/nvm) (macOS/Linux) or [nvm-windows](https://github.com/coreybutler/nvm-windows), then run:
  ```bash
  nvm install --lts
  nvm use --lts
  ```

Confirm it worked by re-running `node --version` — you should see `v20.19` or later, or `v22.12` or later.

## Install and run

1. Open a terminal and navigate into this project folder:

   ```bash
   cd path/to/STYLEMASH
   ```

2. Install dependencies (only needed once, or whenever `package.json` changes):

   ```bash
   npm install
   ```

3. Start the local dev server:

   ```bash
   npm run dev
   ```

4. Open the URL it prints — typically **http://localhost:5173** — in your browser (Chrome, Firefox, Edge, or Safari all work).

5. When you're done, press `Ctrl+C` in the terminal to stop the server.

That's it — StyleMash is now running entirely on your machine. No account, no sign-in, no network access required beyond the initial `npm install`.

## Using the app

1. **Drag and drop** a `.docx` or `.dotx` file onto the browser window (or click to browse for one).
2. StyleMash reads the document and shows **Current styles** (middle panel), next to a **Document Preview** (left panel) of the text: every distinct text appearance it found, most common first, each with a live preview, its resolved attributes (font, size, color, bold/italic/underline/strikethrough), and where it came from (a named style, or direct formatting with no style at all).
3. **Select** one or more entries (click a row, or its checkbox — or click the text itself in the Document Preview: a plain click selects just that style, Ctrl/Cmd-click adds more) and click **Mash it** (bottom of the New Styles panel) to fold them into a single named style — pick an existing style to merge into, or create a new one.
4. Or build the target list first: use **+ New Style** in the **New Styles** panel (right) to define a style from scratch, or **+ Defaults** to populate it with a bundled set of common starter styles (headings, bulleted/numbered lists, Normal, and a few text styles). Click **Edit** on any of them to tweak its look later. Merging sets a paragraph's numbering to match the target exactly as New Styles shows it, however the text was numbered before (a numbered style or Word's numbering button): **Numbered list**/**Bulleted list** styles add numbers or bullets (the bundled headings share one outline: 1, 1.1, 1.1.1), while **Paragraph style** entries such as "Document title" and the "No Numbering" headings strip them. If the document already has a style with the same name (e.g. `heading 1`), StyleMash redefines that style instead of adding a lookalike (Word would merge the two anyway), so everything already using it changes too — the preview shows this immediately. If the same-named style is a *different* kind (Word's paragraph **Normal** vs the bundled character **Normal**), StyleMash's style gets `_User` appended instead, with underscores for spaces — `Normal_User`, `caption_User`, `Normal_Bold_User` — rather than Word's own `Normal1`-style renaming, so it's easy to tell apart in Word.
5. Only want some of the bundled defaults? Click **Customise your own style file** in the top header to pick which ones "+ Defaults" brings in, grouped into Body text styles, Heading Styles and List styles — or download the underlying reference Word file from that same panel to build your own variant in Word.
6. Prefer merging straight into a specific style? Click that style's row in **New Styles** to mark it as the target, select entries in Current styles, then click **Merge N selected here** on the target row — no dialog needed.
7. Have a second, already-clean Word file with the styles you want to standardize on? Use **Upload your own** (very bottom of the New Styles panel, beside **Clear list**) to import its style definitions as additional merge targets, tagged "from Document B". **Remove Document B** detaches it again — any of its styles you never actually merged into are removed with it.
8. **Undo** (top of the New Styles panel's footer, left of "Mash it") reverts the most recent merge or **Clear list** (the footer's very bottom row), one step at a time. Clear list never deletes a style the document already had.
9. Prefer the lights off? The switch at the bottom right of the page toggles light/dark mode (remembered between visits; the first visit follows your OS setting).
10. First time here? A short guided tour (five steps, skippable and rewindable) runs on your first visit. Click **Walkthrough** (top right) at any time to replay it, or **About** (next to it) for a written overview. (Adding `?tour` to the URL also forces it to run, handy for demos.)
11. Click **Save your file** (New Styles panel footer, just below Undo and Mash it) at any time to download the result. The file keeps its original format and filename, with `-MASHED` appended (e.g. `Report.docx` → `Report-MASHED.docx`).

**Supported formats**: `.docx` and `.dotx` only (Office Open XML). Legacy `.doc` (pre-2007 binary format) isn't supported. Headers, footers, and footnotes/endnotes aren't scanned in this version — only the main document body.

## Available scripts

Run these from the project folder:

| Command | What it does |
|---|---|
| `npm run dev` | Starts the local dev server with hot reload (main way to use the app) |
| `npm run build` | Type-checks the project and builds an optimized static bundle into `dist/` |
| `npm run preview` | Serves the built `dist/` bundle locally, to sanity-check a production build |
| `npm test` | Runs the automated test suite (Vitest) |
| `npm run lint` | Checks the code for lint issues (Oxlint) |

## Troubleshooting

**`npm install` or `npm run dev` fails with an `EBADENGINE` warning or "Cannot find native binding" error.**
This usually means Node is on an unsupported odd-numbered version (e.g. 21, 23) or an older one (18). Switch to Node 20.19+ or 22.12+ (see [Installing Node.js](#installing-nodejs) above), then reinstall cleanly:
```bash
rm -rf node_modules package-lock.json
npm install
```

**Port 5173 is already in use.**
Another process (maybe a previous `npm run dev` you forgot to stop) is using it. Either stop that process, or let Vite pick a different port automatically — it will prompt you and tell you the new URL.

**The browser shows a blank page.**
Check the terminal running `npm run dev` for errors, and check your browser's developer console (F12) for errors. Make sure you're opening the exact URL printed in the terminal.

**Word shows a "needs repair" prompt when opening a saved file.**
This shouldn't happen — please open an issue with the document (or a minimal reproduction) attached if you hit it.

## Privacy

StyleMash does all of its work client-side, in your browser. Your document is never uploaded, transmitted, or stored anywhere outside your own machine.

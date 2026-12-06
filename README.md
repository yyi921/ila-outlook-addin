# iLA for Outlook

A task pane that opens beside an email in Outlook. The user teaches iLA a task once by showing it on an email; iLA saves the steps as a process, offers that process on later emails that fit, and on **Run** builds the output file (CSV, Excel or PDF), saves a draft reply with the file attached and files the email. iLA never sends email.

This is Phase A (Manual mode). Phase B (Automatic mode) will run approved processes without the pane open; the code is laid out so that it reuses `engine.js` and `mail.js` unchanged.

```
docs/              the web files Outlook loads (host these over HTTPS)
  config.js        Entra client ID and the address of the teaching service
  engine.js        what a process is: matching, reading files, formulas, building output
  mail.js          everything iLA does to the mailbox, through Microsoft Graph
  taskpane.*       the pane: matching processes, Teach, Review, Run
  mock.js          stand-in mailbox for trying the pane in a browser
  ddta.js          the earlier DDTA-to-Lightyear function, kept but not loaded
  vendor/          SheetJS 0.20.3, pdf.js 3.11.174, MSAL 3.30.0, pdf-lib 1.17.1
api/               the teaching service (one Azure Function). Stores nothing.
package/           manifest.json + color.png + outline.png
build.py           regenerates the manifest for a base URL and zips it to dist/
tests/             engine tests and a scripted run of the pane
data/              sample DDTAs and invoice templates (git-ignored: real patron bank details)
```

## How it works

**Storage.** iLA has no database. On first use it creates a mailbox folder `iLA` with `Input`, `Draft`, `Sent` (`Sent by User`, `Sent by iLA`) and `Filed`, plus a hidden folder `Processes`. Each approved process is one item in `Processes`: `process.json` and any control files (a template, an account mapping) as attachments.

**Teach.** The pane sends the user's instruction and a cut-down view of the open email to the teaching service: sender, subject, the first 6,000 characters of the body, the first 30 rows of each sheet and the first 8,000 characters of each PDF's text. A scanned PDF with no text is sent as the file itself (up to 4 MB). Claude returns a recipe. The pane runs the recipe on the open email straight away, so the preview the user approves is the real output; if the run fails, the error is sent back for up to two corrections.

**Run.** No AI is involved. `engine.js` runs the saved recipe in the browser, so the same input always gives the same file. The order is: build the file, save the draft reply in `iLA > Draft`, stamp the email as processed, move it to `iLA > Filed`. A failure at any step says what was and was not done.

**Matching.** Each process has rules for sender, subject words, body words and attachments. The rules that are present are scored (weights: sender 30, subject 30, attachments 25, body 15) and processes are listed from the closest match down. 50% or more counts as a match; the rest appear under *Other processes*. Run is disabled when the email lacks a file the process reads. The rules can be edited on the review screen before approval.

**What a recipe can do.** Read spreadsheet or CSV rows, read PDF or body text, pick out lines of text by pattern, list attachments, pick single values from the subject, body, sender, file names, text or a cell, and write one or more output files with a formula per column. Output can be CSV, XLSX, XLS or PDF. The formula language and every recipe field are described in the system prompt in `api/src/functions/teach.js`.

**PDF output.** iLA lays out a plain A4 page itself: title, details, a table of lines and totals. It cannot copy the look of a sample document. The exception is a fillable PDF form saved as a control file: iLA fills its fields by name and the layout is exactly the form's. PDFs from the email can be added as extra pages, and one PDF can be built per attachment.

**Draft recipient.** The draft is a reply to the sender unless the process names another address (fixed, or picked out of the email). It is still only a draft.

Not yet possible: reading values from inside a scanned PDF (the file name can be used), one draft per output file, and attachments over 3 MB on the draft.

## Setup

### 1. Entra app registration (one-off)

entra.microsoft.com → App registrations → `iLA Outlook` (or New registration; supported accounts: *Accounts in any organizational directory*).

1. Authentication → platform *Single-page application* → redirect URI `brk-multihub://yyi921.github.io` (the host only; add `brk-multihub://ila.works` after the move).
2. API permissions → Add → Microsoft Graph → Delegated → `Mail.ReadWrite`. `Mail.Send` is no longer used and can be removed.
3. Expose an API → set the Application ID URI to `api://<client ID>` → Add a scope named `access_as_user`, consent by *Admins and users*. The pane uses this to prove to the teaching service who is calling.
4. Put the Application (client) ID in `clientId` in `docs/config.js`.

Each user is asked once to let iLA read and write their mail. Some organisations require an administrator to approve `Mail.ReadWrite`.

### 2. Teaching service on Azure

1. In the Azure portal create a **Function App**: runtime Node.js 20, Linux, Consumption or Flex Consumption plan.
2. Settings → Environment variables: `ANTHROPIC_API_KEY` (from platform.claude.com) and `ILA_CLIENT_ID` (the Entra client ID). Optional: `ILA_MODEL` (default `claude-opus-5-5`), `ILA_EFFORT` (default `medium`).
3. API → CORS: allow the pane's origin, `https://yyi921.github.io` (later `https://ila.works`).
4. Deploy from the `api/` folder with Azure Functions Core Tools: `npm install`, then `func azure functionapp publish <app name>`.
5. Put the address in `apiBase` in `docs/config.js`, for example `https://<app name>.azurewebsites.net/api`.

The function checks the caller's Microsoft sign-in, forwards the demonstration to Claude and returns the recipe. It logs token counts only, never email content. If Claude declines a request, a fallback Claude model answers in the same call.

To run it locally: copy `api/local.settings.example.json` to `api/local.settings.json`, add the key, and run `func start` in `api/`.

### 3. Host the web files

The pane is static files, served today from GitHub Pages (`main` / `/docs`). Check that https://yyi921.github.io/ila-outlook-addin/taskpane.html loads. Azure Static Web Apps or Blob static website hosting work equally well; only the base URL changes.

### 4. Build and install the package

```bash
python build.py https://yyi921.github.io/ila-outlook-addin
```

This writes `dist/ila-outlook.zip`. Upload it in Teams (Apps → Manage your apps → Upload a custom app) or in the Microsoft 365 admin center (Settings → Integrated apps → Upload custom apps). The button **Open iLA** appears on the ribbon of an open email within a few minutes; classic Outlook for Windows can take up to 24 hours.

If you change only files in `docs/` or `api/`, redeploy those; the package does not need re-uploading. Bump `VERSION` in `build.py` whenever the manifest changes, and keep `APP_ID` unchanged.

## Testing

```bash
node --test tests/engine.test.js      # engine: matching, Excel/CSV/PDF reading, formulas, outputs
python -m http.server 8766            # then open http://127.0.0.1:8766/tests/pane.html
```

`tests/pane.html` drives the pane through teach, approve, match and run against the stand-in mailbox and ends in PASS or FAIL. Opening `docs/taskpane.html` from a local server gives the same browser test mode by hand: describe an email, pick its attachments, and paste a recipe in place of the AI step.

## Towards Automatic mode (Phase B)

- A server loads `engine.js` and `mail.js` as they are, passing its own `getToken`.
- Every process already carries `schema` and `mode: "manual"`; switching one to automatic is a field change.
- Processed emails carry a stamp (`iLAProcessed`), so a second run can be detected.
- `engine.rank()` needs only the sender, subject, body and attachment names, so a server can match without downloading files.

# BUILD.md: vertical-google-calendar

How to rebuild this Google Apps Script app. Follows the fleet's build-doc standard (canon skill `build-standards`). Features and setup steps are in [README.md](README.md) (Japanese).

This repo is public: the script ID, owning account and web app URL of any live copy stay in the owner's private record. No secret values, no personal data.

## 1. Overview

last verified: 2026-12-16 (code)

A web app, v2.3, that shows several Google calendars side by side, with a mobile view. It can also create, change and delete events. Whether a copy is live was not checked.

## 2. Topology

last verified: 2026-12-16 (code)

One Apps Script project: `Code.gs` (server) and `index.html`, which pulls in `Stylesheet.html`, `Swipy.html` (a bundled third-party swipe library) and `JavaScript.html`.

## 3. Hosting & platform

last verified: 2026-12-16 (repo files)

Google Apps Script. The repo has no `appsscript.json`, so the time zone, runtime, scopes and web app settings come from the project itself. The code needs the V8 runtime (it uses arrow functions). No Cloudflare resource is used.

## 4. Data stores

last verified: 2026-12-16 (code)

Events stay in Google Calendar. View settings are saved per user in Apps Script User Properties, under `settings_<user address>`.

## 5. DNS & network

N/A: no zone, Access app or tunnel. Google serves the page.

## 6. Auth

last verified: 2026-12-16 (code)

Only the web app's own setting protects it; the code has no check of its own. When it runs as the deploying user, **every visitor reads and edits that user's calendars**. Deploy it for "only myself", or run it as the user who opens it.

## 7. Secrets & environment

N/A: no secret or environment variable. The only stored keys are the settings in section 4.

## 8. Payments

N/A: none.

## 9. Third-party APIs & services

last verified: 2026-12-16 (code)

Google Calendar, through `CalendarApp` and the executing account's consent. Google's Apps Script quotas apply. Swipy is bundled; its version and licence are not recorded in the file.

## 10. Build & deploy pipeline

last verified: 2026-12-16 for the check. Deployment: not run for this record

- No build step. Upload with `clasp push` or by hand (README).
- **Merging to `main` deploys nothing:** the repo has no clasp config and no deploy workflow.
- Check, run in `.github/workflows/ci.yml` on every pull request and on `main`: `node .github/scripts/check-sources.mjs --known=Swipy.html`
- Release: upload, then Deploy, Manage deployments, New version. Rollback: choose an earlier version there.

## 11. Local dev quick start

last verified: never (not tried)

The page needs `google.script.run`, so it runs only inside Apps Script. Use a separate test project and a test calendar.

## 12. Operational runbook

last verified: never

- Health: open the app and check that the calendar list loads, on a computer and on a phone.
- Logs: Executions in the Apps Script editor.
- Restore: code from git. Deleted events can only be recovered in Google Calendar.

## 13. Reconstruction checklist

last verified: never (not rehearsed)

1. Create an Apps Script project with the V8 runtime.
2. Upload the five source files under the same names.
3. Deploy as a web app with the access described in section 6. Approve the calendar permission.
4. Run the health check. Users choose their calendars again, because their settings are not in git.

## Obfuscation baseline

last verified: 2026-12-16 (source files)

| Rule | State |
|---|---|
| A: no secrets in the client | Met: none exist |
| A: gating on the server | By the web app setting only, see section 6 |
| B: minified, no author comments | **Gap.** Own HTML, CSS and JavaScript ship readable. Swipy is minified |
| B: no source maps | Met: none exist |
| B: no `console.*` | **Gap.** Two `console.error` in `JavaScript.html`, two in Swipy |

Honest limit: client code can always be read, and this source is public anyway, so minifying hides nothing here. If the repo becomes private and the app is given to others: write minified copies to a gitignored `dist/` (html-minifier-terser, comments removed, `drop_console`, `<? ?>` blocks left alone) and upload from there.

## Known gaps

1. **`Swipy.html` does not parse.** It was hard-wrapped at 80 characters, which splits words such as `typeof`. `new Swipy(...)` in `JavaScript.html` would then fail on phones, before the calendar is drawn. Fix: join its script lines without adding spaces (checked: the joined code parses), test on a phone, then remove `--known=Swipy.html` from CI. Not changed here, because it changes how the app behaves and could not be tested.
2. No `appsscript.json` in the repo, so the scopes and access setting are not recorded.

## 14. Last verified

Overall: **2026-12-16**, against commit `7295b1d`. Source files only.

| Section | Date | Not checked |
|---|---|---|
| 1 to 10 | 2026-12-16 | Any live Apps Script project |
| 11, 12, 13 | never | Everything |
| Obfuscation baseline | 2026-12-16 | The page as Google serves it |

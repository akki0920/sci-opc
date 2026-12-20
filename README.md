# opc.sciapps.ai: SCI Open Peer Coaching registration page

A single static page. No build step, no framework, no environment variables.

## Files

- `index.html`: the registration page (HTML, CSS and JS in one file, SCI logo embedded)
- `team.html`: the password-protected team dashboard, served at /team
- `Code.gs`: a copy of the Google Apps Script (it runs in Apps Script, not on Vercel; paste changes there and redeploy)
- `vercel.json`: basic security headers

## How it works

The page has no server of its own. It sends requests to a Google Apps Script web app,
which uses a Google Sheet as its database and sends Google Calendar invites from team@.
All registration logic, validation and rate limiting live in the Apps Script.

The page calls the Apps Script with `fetch` (POST, `Content-Type: text/plain`, no credentials),
so it isn't affected by visitors being signed in to several Google accounts.

## Deploy on Vercel

1. Put both files in the root of a repo (or a folder in an existing repo) and create a Vercel project from it.
   - Framework preset: **Other**. No build command. Output directory: the folder containing `index.html`.
   - Or, from this folder: `npx vercel --prod`
2. Add the domain **opc.sciapps.ai** to the project (Settings → Domains) and create the DNS record Vercel shows.
3. Open `index.html` and paste the Apps Script Web app URL (ends in `/exec`) into:
   ```js
   const API_URL = 'PASTE_APPS_SCRIPT_WEB_APP_URL_HERE';
   ```
   SCI will send you this URL. It doesn't change when SCI updates the Apps Script, as long as they
   redeploy with "Manage deployments → Edit → New version".
4. Paste the Cloudflare Turnstile **site key** (public) into:
   ```js
   const TURNSTILE_SITE_KEY = '';
   ```
   The matching **secret key** is stored by SCI in the Apps Script (Script Properties → `TURNSTILE_SECRET`),
   never in this repo. Leave the site key empty to switch the human check off.
5. Ideally, connect the Vercel project to a GitHub repo and give SCI edit access, so they can update
   `index.html` themselves and Vercel redeploys automatically.

## Team dashboard (`team.html`, served at /team)

A password-protected view of registrations per session for the SCI team. Paste the same `/exec` URL into
`API_URL` in `team.html`. The page holds no password and no data: the password is checked by the Apps Script
against the Script Property `TEAM_PASSWORD`, which SCI sets; only then does it return data. `vercel.json`
serves it at `/team` (clean URLs) with `noindex` and `no-store` headers.

## No-show emails (team dashboard)

After a session has started, the team marks each registered person **Attended** or **No-show** on the dashboard.
No-shows are counted per email across all sessions. **Message no-shows** lets the team pick a template per person,
preview every email, and send them from the account that runs the script (team@), with replies to team@.
A **standard rule** (set in Email templates) picks the template by no-show count (1st, 2nd, 3rd and later, or
"don't email"); any person's template or email text can be changed before sending. The Registered table's columns
and their order are chosen with **Columns** and shared by the whole team (Script Properties `TEAM_COLUMNS`;
the rule is in `NOSHOW_RULES`). Templates live in the **Templates** tab and every email sent is logged in the **Messages** tab; both tabs are
created automatically. Two columns, *Attendance* and *Attendance marked by*, are added to Registrations.
After updating Code.gs, run `authorizeEmail` once in the Apps Script editor to grant the email permission.

## Updating

Design or text changes: edit `index.html` and redeploy. Changes to logic, fields or emails need
a matching change in the Apps Script (`Code.gs`); new form fields must be accepted there too.

## Notes

- Fonts load from Google Fonts (Outfit). Everything else is in the file.
- If you add a Content-Security-Policy, allow `connect-src https://script.google.com https://script.googleusercontent.com`
  (Apps Script answers through a redirect to googleusercontent.com), `fonts.googleapis.com` / `fonts.gstatic.com`,
  and `https://challenges.cloudflare.com` for `script-src` and `frame-src` (Turnstile).

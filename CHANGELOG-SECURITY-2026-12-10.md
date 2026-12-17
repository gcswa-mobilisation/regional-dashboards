# Security hardening change log: 10 December 2026

**For Chey and her Claude.** Paste this whole file into Claude at the start of a session so it knows everything that changed and what the rules are now. The README.md in this repo has the standing development rules; this file is the record of what changed on 10 Dec 2026 and why.

Hardening was done by Sam (Etcher Solutions, GCS IT/safety consultant) with Claude, with James (ZOI IT, Microsoft 365 tenant admin) doing the tenant-side steps. The app still works the same way for staff. Nothing about how the data is stored changed.

---

## 1. Summary (read this first)

| Area | Before | After |
|---|---|---|
| Microsoft Graph permissions | `Mail.ReadWrite`, `Sites.ReadWrite.All`, `User.Read` | `User.Read` + `Sites.Selected` only |
| SharePoint access | Every site the signed-in user could reach | Only the one site the app was granted (`/sites/08nwregionoperations`), granted by James with "write" |
| Sign-in token storage | `localStorage` (survives browser close) | `sessionStorage` (cleared when the tab closes). Old tokens in `localStorage` are deleted on page load |
| Browser security headers | None | `Content-Security-Policy` and `referrer` meta tags in `index.html` |
| Who can sign in | Any GCSWA account in the tenant | Entra "Assignment required" is ON. Only assigned groups/users can sign in |
| Outlook draft creation | Tried to create drafts via Graph `Mail.ReadWrite` (and an MCP route) | Removed. Email is prepared with **Copy email** and **Open new email in Outlook** buttons |
| Dead buttons | "Create Outlook draft" button that failed | Removed. Replaced with the working Copy / Open in Outlook buttons |

The app is a static single-page app on GitHub Pages (`https://gcswa-mobilisation.github.io/regional-dashboards/`), signing in with MSAL Browser v3.28.1 against Entra ID (single tenant). Data lives in SharePoint lists. It is planned to move to AWS / the company GitHub / `operations.gcswa.com.au` later.

---

## 2. Code changes (in this repo)

### 2.1 `gcs-runtime.js`
- `var SCOPES = ["User.Read", "Sites.Selected"];` was `["User.Read", "Mail.ReadWrite", "Sites.ReadWrite.All"]`.
- MSAL cache config is now `cache: { cacheLocation: "sessionStorage" }` (was `localStorage`).
- On load, any leftover MSAL / `login.windows.net` / `login.microsoftonline.com` keys in `localStorage` are removed (regex-matched), so old long-lived tokens do not linger on staff computers.
- The MCP route for Outlook drafts is disabled:
  `var mcp = { callTool: function () { return Promise.reject({ code: "capability_disabled" }); } };`
  Any code that calls `mcp.callTool` for drafts gets `capability_disabled`, and the UI falls back to Copy / Open in Outlook.
- Unchanged: Graph helper `graph(method, path, body)`, list names, `DATA_COL`, `EDITORS` / `canEdit()` logic.

### 2.2 `index.html`
- Added `<meta name="referrer" content="strict-origin-when-cross-origin">`.
- Added a Content Security Policy meta tag (GitHub Pages cannot send real headers):
  ```
  default-src 'none';
  script-src 'self' 'unsafe-inline';
  style-src 'self' 'unsafe-inline' https://fonts.googleapis.com;
  font-src https://fonts.gstatic.com;
  img-src 'self' data:;
  connect-src 'self' https://graph.microsoft.com https://login.microsoftonline.com;
  frame-src https://login.microsoftonline.com;
  base-uri 'self'; form-action 'self'; object-src 'none'
  ```
  **Consequence:** anything not on this list is blocked by the browser with no visible error (check the browser console for "Refused to ..."). Examples: a new CDN script, a new external API, images from another website, an iframe/embed. To allow something new, add the exact host to the right directive here, and only if it is genuinely needed.
  `'unsafe-inline'` is kept for scripts because the app has large inline `<script>` blocks. Removing it needs the inline code moved to separate files (a future job, easier on AWS where real headers can be set).
- **Email buttons (branch `ui/email-buttons`, pull request pending merge to `main`):**
  - The personnel-list popup footer used to show "Copy email" plus a dead "Create Outlook draft" button. It now shows **"1. Copy email"** and **"2. Open new email in Outlook"** (opens an `outlook.office.com` compose deep link built by `composeLink(e)`; the user pastes the copied email into the body).
  - Wording changed from "Draft ..." / "Creates a draft ..." to "Prepare ..." / "Prepares an email ...", including the training request panel, cancel/decline checkboxes and help text.
  - Fallback messages simplified: "Email ready. Copy it, then open a new email in Outlook and paste it in."
  - The `createDraft` functions still exist and still run, but they always fail over to the Copy / Open buttons because drafts are disabled. If you ever restore drafts, that needs `Mail.ReadWrite` re-added in Entra by James and a fresh review.

### 2.3 What did NOT change
- SharePoint list names and columns, the data format, request/booking workflows, the hard-coded `editors` list in `window.GCS_CONFIG`, the redirect URI (single SPA URI `https://gcswa-mobilisation.github.io/regional-dashboards/`).
- Repo access and GitHub Pages deployment (Pages deploys from `main`).

---

## 3. Microsoft Entra / tenant changes (done in the portal, not in code)

App registration "GCSWA Regional Dashboards":
- Client ID `c7e70e32-ed49-494e-a7f1-961da54965a5`, tenant `57748ca0-bc92-41ba-9b24-cb0499aa80a4` (these are public identifiers, already in `index.html`).
- **API permissions are now only:** Microsoft Graph delegated `User.Read` and `Sites.Selected`. `Mail.ReadWrite` and `Sites.ReadWrite.All` were removed from the registration AND their admin consent was revoked.
- **Sites.Selected site grant:** James ran `New-MgSitePermission` giving this app "write" on `generalcraneserviceswa.sharepoint.com/sites/08nwregionoperations`. This is the only SharePoint site the app can touch. A user can only read/write if BOTH the app is granted the site AND that user has SharePoint permission on it (delegated access = the intersection).
- **Enterprise app "Assignment required" = ON.** Assigned: groups `AG_Regional_8.1_RW`, `AG_HR_3.1_RW`, `AG_Metro_9.1_RW`, plus a few named admin/test users. A user outside these gets error `AADSTS50105` at sign-in.
- James was also asked to confirm MFA / Conditional Access applies to the app (status to be confirmed).

---

## 4. Rules for developing from now on

1. **Do not add Graph scopes** to `SCOPES` without asking Sam/James. A new scope needs an Entra change and admin consent, otherwise sign-in will fail or the call will return 403.
2. **New SharePoint lists must be on the already-granted site** (`/sites/08nwregionoperations`). A list on another site returns 403 until James grants that site to the app.
3. **New external hosts need a CSP update** (see 2.2). Prefer self-hosting files in the repo over adding CDNs. Test with the browser console open.
4. **Do not put secrets in the repo.** No passwords, client secrets, API keys, tokens or personal data. The repo is public on GitHub Pages. The client ID and tenant ID are not secrets.
5. **Authorisation is still partly client-side.** The `editors` list and `canEdit()` only change what the UI shows. The real gate is SharePoint permissions plus Entra assignment. Never rely on the UI check to protect data.
6. **Do not store tokens or data in `localStorage`.** Use `sessionStorage` for sign-in (MSAL already does) and keep real data in SharePoint.
7. **Escape user-entered text** before putting it into `innerHTML` (the app has an `esc()` helper). Data comes from SharePoint lists that many staff can write to.
8. **To release:** work on a branch, open a pull request into `main`, merge. Pages redeploys from `main` within a minute or two. Hard-refresh (Ctrl+Shift+R) to bypass cached JS when testing.
9. **To test sign-in** you must be a member of one of the assigned groups (section 3).
10. A backup branch `backup/pre-hardening-2026-12-10` holds the code exactly as it was before hardening (commit 743dce8). Do not delete it.

---

## 5. Known open items / future work

- Merge the `ui/email-buttons` pull request (email button fix and this documentation).
- Ask James whether `AG_HR_3.1_RW` and `AG_Metro_9.1_RW` should have access to this app, and whether to keep the direct Etcher user assignment.
- Confirm MFA / Conditional Access on the app.
- **AWS move (planned):** real security headers (CSP, HSTS, X-Frame-Options) instead of meta tags; server-side access checks against the portal's ACCESS matrix instead of the hard-coded `editors` list (an API using an app-level `Sites.Selected` permission); private repo under the company GitHub; new redirect URI under `operations.gcswa.com.au` and removal of the GitHub Pages one; self-host the Google fonts; update MSAL Browser; remove `'unsafe-inline'` from `script-src`.
- Optional: branch protection on `main` (require pull request) and CODEOWNERS.

---

## 6. Troubleshooting

| Symptom | Likely cause |
|---|---|
| `AADSTS50105` at sign-in | User not in an assigned group / not assigned to the enterprise app |
| `AADSTS65001` or consent prompt | A new scope was added to `SCOPES` without Entra consent |
| Data fails to load, console shows 403 | App not granted that SharePoint site, or user lacks SharePoint permission |
| Something silently fails, console shows "Refused to connect/load ... Content Security Policy" | Host not in the CSP, see 2.2 |
| Old JS after a release | Browser cache; hard refresh |
| "Outlook drafts are turned off" or "Email ready" message | Expected. Drafts are disabled; use Copy / Open in Outlook |

## 7. Addendum, 17 December 2026 (non-security changes)
- Assigned to lists now: Mobilisation = Emma, Caitlin/Megan, Rhi/Renee; Bookings = same plus Alyssa. Planners are requesters only.
- Requester list (SharePoint "Regional Dashboard Config", `config/requesters`) regrouped into Planners and Mobe Team; Danny Rogers added.
- Existing records relabelled so data stays on the right tab (see README, "Name lists and dropdowns").
- Commute options now include FIDO and DIFO.
- Alyssa Mertens added to `editors`.
- Sign-in blocker: nested role groups (see README). Pending with James.

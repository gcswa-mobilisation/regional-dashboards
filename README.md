# GCSWA Regional Dashboards

Website for the Regional Mobilisation and Regional Bookings dashboards. Staff sign in with their GCSWA Microsoft 365 account. All requests and personnel data are stored in SharePoint (08 Northwest Region Operations), never in this repository.

Live: https://gcswa-mobilisation.github.io/regional-dashboards/

> **Read `CHANGELOG-SECURITY-2026-12-10.md` before changing anything.** It records the security hardening done on 10 Dec 2026 and the rules below in full. If you use Claude to build, paste that file into Claude first.

## How it works
- Static single-page app: `index.html` (all UI and logic), `gcs-runtime.js` (sign-in and SharePoint/Graph layer), `msal-browser.min.js` (MSAL Browser v3.28.1), `img/`.
- Hosted on GitHub Pages, deployed automatically from the `main` branch.
- Sign-in: MSAL against Microsoft Entra ID (single tenant). Config is in `window.GCS_CONFIG` near the top of `index.html` (client ID, tenant ID, SharePoint site, list names, `editors` list). These IDs are public, not secrets.
- Data: SharePoint lists on `generalcraneserviceswa.sharepoint.com/sites/08nwregionoperations` (Regional Mobilisation Requests, Regional Mobilisation Changes, Regional Booking Requests, Regional Dashboard Config), read and written through Microsoft Graph with the signed-in user's own token.

## Security setup (current state)
- Graph permissions (delegated): `User.Read` and `Sites.Selected` only. The app can only access the one SharePoint site James (ZOI IT) granted it. `Mail.ReadWrite` and `Sites.ReadWrite.All` were removed.
- Sign-in tokens are kept in `sessionStorage` (cleared when the tab closes).
- A Content Security Policy meta tag in `index.html` limits what the page can load or call: Graph, Microsoft sign-in, and Google Fonts only.
- Entra "Assignment required" is on. Only members of the assigned groups (`AG_Regional_8.1_RW`, `AG_HR_3.1_RW`, `AG_Metro_9.1_RW`) and a few named users can sign in.
- Outlook drafts are not created by the app. Email buttons are **Copy email** and **Open new email in Outlook**.
- The `editors` list only controls what the UI shows. Real access control is SharePoint permissions plus Entra assignment.

## Rules for development
1. Do not add Graph scopes (`SCOPES` in `gcs-runtime.js`) without asking Sam or James; new scopes need admin consent in Entra.
2. New SharePoint lists must be on the already-granted site, or James must grant the new site to the app.
3. Any new external host (script, API, image, font, iframe) must be added to the CSP in `index.html`, only if really needed. Prefer self-hosting files. Test with the browser console open: blocked items show as "Refused to ... Content Security Policy".
4. Never commit secrets (passwords, client secrets, API keys, tokens) or personal data. The repo is public.
5. Do not store tokens or data in `localStorage`. Escape user-entered text (`esc()`) before inserting into HTML.
6. Work on a branch, open a pull request into `main`, merge. Hard refresh (Ctrl+Shift+R) when testing a release.
7. To test sign-in you must be in one of the assigned groups.
8. Keep the branch `backup/pre-hardening-2026-12-10` (code before hardening).

## Troubleshooting
- `AADSTS50105` at sign-in: user is not assigned to the app.
- Consent prompt or `AADSTS65001`: a new scope was added without Entra consent.
- Data fails with 403: app not granted that site, or the user lacks SharePoint access.
- Silent failure with a CSP message in the console: add the host to the CSP.

## Planned: move to AWS
Real security headers, server-side access checks from the portal ACCESS matrix, a private repo under the company GitHub, the `operations.gcswa.com.au` subdomain with a new redirect URI, self-hosted fonts, and an MSAL update. Contact Sam (Etcher Solutions) before starting.

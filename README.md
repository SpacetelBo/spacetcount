# SPACECOUNT

## Netlify environment variables (Site configuration > Environment variables)
| Variable | Value | Notes |
|---|---|---|
| SECRET | (existing) | already required |
| RESEND_API_KEY | re_xxxxxxxx | Resend > API keys > Create API key (sending access) |
| MAIL_FROM | SPACECOUNT <onboarding@resend.dev> | Resend's free test sender works with no setup, but it only delivers to the email address of your Resend account. To send to anyone, verify a domain in Resend > Domains and use an address on it, e.g. SPACECOUNT <noreply@updates.spacetelllc.com> |
| BACKOFFICE_EMAIL | backoffice@spacetelllc.com | optional, this is the default. Receives count emails and admin sign-up codes |
| OTP_TO | | optional, send admin sign-up codes somewhere other than BACKOFFICE_EMAIL |
| ADMIN_EMAIL_DOMAINS | spacetelllc.com | optional, comma-separated list that limits who can request an admin account |
| ADMIN_PASSWORD | | optional, password for the built-in "Admin" login. If not set, the built-in default stops working once the first real admin account exists |

Redeploy after changing variables. No npm packages are needed for email (it uses Resend's web API).

## Daily use
- **Aged inventory tab (admin):** upload the Aged Inventory report for all stores every 1 to 2 hours. One file updates every store in it. A file with a single store updates only that store. The tab lists each store with its item count and how old its data is (older than 3 hours shows in amber).
- **Audit tab (counter):** pick a store and the store card shows the Area Manager, Regional Manager, item count and when the inventory was last updated. Then Start count. No upload is needed from the counter.
- **History tab (admin):** tick counts (or Select all / Select older than 7, 30, 60, 90 days) and Delete selected.
- **Reports tab (admin):** each year block has Hide / Show, and there is Hide all years. The choice is remembered in that browser.
- Admin tab order: Aged inventory, History, Audit, Reports, Users.

## Admin accounts
- Sign-in page > "Create admin account": name, email, password. A 6-digit code is emailed to the back office, who share it with the person. After entering the code the account is created and they are signed in.
- "Forgot password" works the same way.
- Users tab > "Admin accounts": see and remove admins.

## Deploy from GitHub
1. Create a GitHub repository and upload every file in this folder (keep the `public` and `netlify/functions` folders as they are).
2. Netlify > Add new site > Import from Git > pick the repository. No build command is needed; `netlify.toml` already sets the publish folder (`public`) and functions folder.
3. Add the environment variables above, then Deploy.

## Files
- `public/index.html` page shell and styles
- `public/app.js` sign-in, aged inventory upload, counting, results screen (admin editing), history, reports, users
- `public/report.js` formatted Excel report builder (download + email attachment)
- `netlify/functions/api.mjs` server: login, admin sign-up codes, data storage, email through Resend

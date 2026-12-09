# TSH Ambassador Hub

The public site for the Transcended Study Hub Ambassador Program, planned for `ambassadors.transcendedstudyhub.com`.

It's a static site (plain HTML, CSS and JavaScript, no build step) with a Google Apps Script backend that stores everything in a Google Sheet and sends branded emails.

## Pages

| File | What it is |
|---|---|
| `index.html` | Landing page: program, how to join, earnings, training, resources, application form, withdrawal form, FAQ |
| `terms.html` | Full Ambassador Terms and Conditions |
| `done.html` | "Done" page ambassadors reach from their email to confirm their Study Hub account |
| `account.html` | "My account": the live Study Hub dashboard inside the ambassador app shell (installable on phones) |
| `admin.html` | Admin dashboard for the TSH team (not linked from the public site; password-protected) |
| `robots.txt` | Keeps the admin, Done and account pages out of search engines |
| `manifest.webmanifest`, `sw.js` | Lets ambassadors install the hub as a phone app |
| `assets/config.js` | Settings: form endpoint, Hub dashboard URL, contact details |
| `assets/site.css` | Shared styles (TSH brand) |
| `Code.gs` | Google Apps Script backend (not served; paste into the Sheet) |

## Setup

1. **Backend.** Open the Google Sheet *TSH Ambassador Hub – Applications & Withdrawals* (Drive › TSH RESOURCES) › Extensions › Apps Script. Paste `Code.gs`, save, run `setup()` once, then Deploy › New deployment › Web app (Execute as: Me, Access: Anyone).
2. **Config.** Put the web app URL in `endpoint` in `assets/config.js`, and the ambassador dashboard link in `hubDashboardUrl`.
3. **Host.** Serve the folder on the subdomain over HTTPS (Cloudflare Pages, Netlify, GitHub Pages or any static host). Don't serve `Code.gs` or this README; they're harmless, but they aren't needed.
4. **Test.** Run `sendTestEmails()` in Apps Script, submit a test application, then open `/account.html`.

## The flow

1. An ambassador applies on the site. The application is saved to the Sheet, and an email goes to Lusa and Isaac, copying Cathy and Revelation, asking them to review it. The applicant is told it's being reviewed.
2. The team taps **Approve** on the admin dashboard (or sets Status to **Approved** in the Sheet). The applicant gets the approval email with a link to create a normal Study Hub account and a **Done** button.
3. **Done** opens `done.html`, where they confirm their Hub account. The team is emailed "Upgrade needed".
4. The team upgrades the account on the Hub admin, then taps **Upgrade** on the dashboard and enters the ambassador code (or types the code in the Sheet and sets Status to **Upgraded**). The ambassador gets a welcome email and can now request withdrawals, and the team gets an "Account ready" email.
5. Withdrawal requests go to Cathy (cc Revelation). The ambassador is told they'll hear back within 1 business day. When Cathy marks it **Paid** or **Rejected**, the ambassador and the team are emailed.

Application statuses: New → Approved → Account created → Upgraded (or Declined).

Every email sent is recorded in the Sheet's **Email log** tab.

## Admin dashboard

`admin.html` lets the team sign in and see applications, withdrawal requests and ambassadors (including payout details), and approve, decline, mark paid or reject without opening the Sheet. Every action sends the same emails as editing the Sheet.

- **Who can sign in:** the people listed in `CONFIG.ADMINS` in `Code.gs`.
- **Set a password** (once per person, in the Apps Script editor): `setAdminPassword('cathymud22@gmail.com', 'a-strong-password')`. Passwords are stored hashed; 5 wrong attempts lock that email out for 15 minutes; sessions last 12 hours.
- **Hub reminders:** "Mark paid" asks the admin to confirm they've also marked the payout as paid on the Hub admin, and "Upgrade" asks them to confirm they've upgraded the account there. Each weekday at 8am, Cathy (cc Revelation) gets a list of withdrawals still waiting.
- **Content tab:** edit the training videos (paste YouTube links), resources (paste a link or upload a file up to 15 MB; uploads go to Drive › TSH RESOURCES › Ambassador Hub uploads, viewable by anyone with the link) and approved lines. Changes are stored in the Sheet's **Site content** tab and appear on the site within 5 minutes.
- **Embed it in the Hub admin** (`admin.transcendedstudyhub.com`) with a link, or an iframe:

```html
<iframe src="https://ambassadors.transcendedstudyhub.com/admin.html" style="width:100%;height:90vh;border:0" title="Ambassadors admin"></iframe>
```

## "My account"

By default (`embedHub: false` in `assets/config.js`), `account.html` is an app-style launcher: a button that opens the live Hub dashboard, plus Withdraw, Resources, Training and Terms. To show the Hub *inside* the page instead, the Hub has to allow being embedded:

```
Content-Security-Policy: frame-ancestors 'self' https://ambassadors.transcendedstudyhub.com
```

This also means removing any `X-Frame-Options: DENY/SAMEORIGIN`. Then set `embedHub: true`, and `embedConfirmed: true` once the dashboard shows.

## Payout rules shown on the site

- Minimum withdrawal K100
- 14-day validation period
- Paid within 1 business day of a request
- K500+ paid automatically at month end
- Mobile money only, with standard fees covered by TSH

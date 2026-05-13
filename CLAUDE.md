# Project Context — tollmans-freshpaint26

Booking system for Tollman's × Freshpaint '26 Collector Tour. Users pick a guided tour slot at the Fresh Paint art fair, fill in their details, and receive a confirmation email with a calendar invite. Built with static HTML/CSS/JS on Netlify and a Google Apps Script backend.

## Hard Rules

1. All changes reach `main` via a squash-merged PR — no direct pushes.
2. AI agents (Claude Code) open the PR and stop. Do not self-merge. Share the PR URL and wait for an explicit "merge it."
3. Branch naming: `feat/`, `fix/`, `chore/`, `docs/`, `edit/` + short slug.
4. Never commit secrets, credentials, or the Apps Script deployment URL directly.
5. Read org-level `CONTRIBUTING.md` at [internet-and-sons/.github](https://github.com/internet-and-sons/.github/blob/main/CONTRIBUTING.md) before making structural changes.

## What's Here

| File | Purpose |
|---|---|
| `collector-tour.html` | Landing/booking page — slot selection |
| `payment.html` | Booking details form |
| `reports.html` | Admin view of all bookings |
| `backend/Code.gs` | Google Apps Script — handles booking logic, emails, calendar |
| `_redirects` | Netlify redirect: `/` → `collector-tour.html` |

## Architecture

```
Browser (Netlify static)
  └─ collector-tour.html  →  payment.html
       └─ fetch() POST    →  Apps Script Web App (doGet)
                               ├─ Google Sheets (bookings + slots)
                               ├─ Gmail (confirmation + admin email)
                               └─ Google Calendar (ICS attachment)
```

## Live URLs

- **Frontend:** https://tollmans-freshpaint26.netlify.app
- **Backend:** Google Apps Script (deployment URL stored in payment.html `SCRIPT_URL`)

## Deploying

**Frontend (Netlify):**
```bash
cd /path/to/project
netlify deploy --prod
```

**Backend (Apps Script):**
Open Apps Script editor → Deploy → Manage deployments → edit pencil → New version → Deploy.

## Key Config (backend/Code.gs)

```js
const CONFIG = {
  sheetId:     '...',          // Google Sheets ID
  adminEmails: ['...'],        // Who gets the admin notification
  fairLocation: 'יריד צבע טרי, תל אביב',
  senderName:  'TOLLMAN\'S × FRESHPAINT',
};
```

## Companion Files

- `CONTRIBUTING.md` — workflow specifics for this repo
- `LEARNINGS.md` — non-obvious gotchas (gitignored, local only)
- `TODO.md` — pending work (gitignored, local only)

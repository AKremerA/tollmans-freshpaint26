# Contributing — tollmans-freshpaint26

Read the [org-level CONTRIBUTING.md](https://github.com/internet-and-sons/.github/blob/main/CONTRIBUTING.md) first. This file adds repo-specific details.

## Setup

No build step. Edit the HTML files directly. For backend changes, edit `backend/Code.gs` then deploy manually via the Apps Script editor.

## Workflow

1. Branch off `main` using the org naming convention (`feat/`, `fix/`, `chore/`, etc.)
2. Make changes, commit atomically
3. Open a PR against `main` using the org PR template
4. Squash-merge after approval

**AI agents stop at the PR.** They do not self-merge.

## Frontend deploy

```bash
netlify deploy --prod
```

Requires Netlify CLI authenticated to the `tollmans-freshpaint26` site.

## Backend deploy

1. Copy changes from `backend/Code.gs` into the Apps Script editor
2. Deploy → Manage deployments → edit (pencil icon) → New version → Deploy

## What NOT to change without coordination

- The `SCRIPT_URL` constant in `payment.html` (tied to a specific Apps Script deployment)
- The Google Sheets structure (column order matters for `Code.gs`)
- Slot data in the Sheets `סלוטים` tab (live bookings depend on this)

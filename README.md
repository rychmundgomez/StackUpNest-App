# StackUp Nest — app code (private repo)

Member portal and admin dashboard, both Google Apps Script web apps backed by one Google Sheet.
The marketing site lives in its own repo and is deployed by Cloudflare Pages.

```
PORTAL/   member portal  (own Apps Script project)
ADMIN/    admin dashboard (own Apps Script project)
```

Secrets (ARKESEL_API_KEY, SPREADSHEET_ID, etc.) live in each project's Script Properties. Never put them in code.

## One-time setup (per computer)

```
npm i -g @google/clasp
clasp login
```
Turn on the Apps Script API: https://script.google.com/home/usersettings

Link each folder to its project (Script ID: Apps Script editor > Project Settings):
```
cd PORTAL && cp .clasp.json.example .clasp.json   # then paste the Script ID
cd ../ADMIN && cp .clasp.json.example .clasp.json
```

## Everyday use

```
cd PORTAL        # or ADMIN
clasp push       # upload code to Apps Script
clasp pull       # download what is in the editor (do this before editing if you changed code online)
```
Then in the editor: Deploy > Manage deployments > edit the existing deployment > New version.
Pushing alone does not change the live web app, and editing the existing deployment keeps the same URL.

## Git

```
git status
git add -A
git commit -m "describe the change"
git push
```
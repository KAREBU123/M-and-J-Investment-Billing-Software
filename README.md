# Billing & Inventory (Node.js)

JavaScript on both sides: **Express** back end + **React** front end (the original UI, unchanged).
Ported from a Google Apps Script web app that used Google Sheets as its database.

## Run
```
npm install
npm start            # http://localhost:3000
```
First start creates a **clean database** with one user: **admin@demo.com / admin** (change the password in Account).
`npm run seed` wipes everything back to that clean state; `npm run seed:demo` loads sample data instead (admin@demo.com / admin123). `npm test` runs a smoke test.
Set options with environment variables (see `.env.example`), e.g. `PORT`, `APP_TIMEZONE`, `SMTP_*`.

## How it works
| Original (Apps Script)              | Now                                                    |
|-------------------------------------|--------------------------------------------------------|
| `Code.gs` + `google.script.run.api` | `src/Code.gs` logic run by `backend/business.js`; browser calls `POST /api` (`public/shim.js`) |
| Google Sheets (25 sheets)           | Same tables/columns, stored in `data/db.json` (`backend/platform.js`) |
| CacheService sessions (30 min)      | In-memory sessions (restart = sign in again)           |
| MailApp                             | nodemailer via SMTP                                    |
| DriveApp product images             | Files in `data/uploads`, served at `/uploads`          |
| Time-driven triggers                | Daily job at `JOB_HOUR` (summary + low-stock emails)   |
| `doGet` manifest / service worker   | `public/manifest.json`, `public/sw.js`                 |

Role/branch permissions (`GATES`, RBAC) are enforced server-side exactly as before.
After editing `src/JavaScript.html`, `src/CSS.html` or `src/index.html`, run `npm run build`.

## Deploy a public demo on Render
The repository includes a `render.yaml` Blueprint for a free web service. In Render, create a new Blueprint Instance from this repository and deploy it. Render supplies a generated `ADMIN_INITIAL_PASSWORD`; find it in the service's Environment settings and sign in as `admin@demo.com`. The app uses `/tmp` storage on the free plan, so records and uploads can be erased on restart or redeploy. This is demo-only, not suitable for real billing data. GitHub Pages cannot run this app because its API needs the Express server.

## Before going live
- Passwords are stored in plain text (as in the original). Hash them (bcrypt) before real use.
- `db.json` is fine for one small business on one server; move to SQLite/PostgreSQL for heavier use.
- Serve behind HTTPS (e.g. Caddy/nginx) and back up `data/`.

# Expense planner

A small web app: upload bills (photos or PDFs), pick a project for each, and download one Excel file per project. All totals are in euros, with VAT, GST and other taxes on their own lines for finance teams.

People using it don't need any account. Bill reading runs on your server with your Anthropic API key.

## Deploy on Vercel (about 5 minutes)

1. Put this folder in a GitHub repo (for example `expense-planner`).
2. Go to vercel.com, sign in with GitHub, then choose **Add New → Project**, pick the repo and click **Deploy**. No build settings are needed.
3. In the project, open **Settings → Environment Variables** and add:
   - `ANTHROPIC_API_KEY`: your key from console.anthropic.com (API keys). Required.
   - `ACCESS_CODE`: any word, for example `hegra2026`. Optional, but recommended so strangers can't use your key.
4. Open **Deployments**, click **⋯ → Redeploy** so the variables take effect.
5. Send your friend this link: `https://YOUR-PROJECT.vercel.app/?code=hegra2026`. The code is remembered after her first visit. On her phone she can use **Share → Add to Home Screen** to get an app icon.

Every push to the `main` branch redeploys automatically.

## Run it on any other host

Any host with Node 18+ (Render, Railway, a VPS): run `node server.js` with the same environment variables (or a `.env` file, see `.env.example`). It serves the app on `PORT` (default 3000). There are no runtime dependencies.

## Files

| Path | What it does |
|---|---|
| `public/index.html`, `public/app.js` | The app screen: upload, projects, download |
| `public/excel.js` | Builds the Excel workbook (Summary, Expenses, Taxes, FX rates, Notes) |
| `public/rates.js` | Euro rates (ECB). Update the numbers and date here to refresh them |
| `lib/extract.js` | Sends each bill to the Anthropic API and returns the extracted data |
| `api/extract.js` | Vercel function wrapper |
| `server.js` | Plain Node server for non-Vercel hosting |
| `scripts/make-sample.js` | `npm install && npm run sample` writes a sample workbook |

## Notes

- Bills and projects are stored in the user's browser only. Nothing is stored on the server.
- Cost: each bill is one API call to the configured model (`ANTHROPIC_MODEL`, default `claude-sonnet-5-5`).
- Tax notes in the Excel are automated hints, not tax advice.

# Railway Site Issue Tracker

A free GitHub Pages frontend connected to your Google Sheet through Google Apps Script. This version does not upload, store, or display images and does not require Google Drive access.

## Features
- Add issues using Station Code, Issue, Issue Type and Date.
- New issues are saved with `PENDING` status.
- Mark an issue as `SOLVED`; the same row is updated in the Google Sheet.
- Dashboard counts, search, status filter and automatic refresh every 20 seconds.
- Download the current issue register as an Excel file.

## Google Sheet configuration
Spreadsheet ID: `1UXNXKf3lEq0uZdeyW7o9_gKvrZui9nP0396A08as9Bk`

The Apps Script uses the first worksheet tab. It matches headers by name (ignoring spaces and punctuation) and expects: `Station Code`, `Issue`, `Issue Type`, `Date`, `Status`. It preserves other existing columns such as `S.no`. If a required column is missing, it adds that header at the end.

## Setup
1. Open https://script.google.com/ and create a new Apps Script project.
2. Paste the contents of `Code.gs` into the editor and save.
3. Deploy using **Deploy → New deployment → Web app**. Choose **Execute as: Me**. Choose the access setting appropriate to your Google account and organisation. Copy the deployed URL ending in `/exec`.
4. Open `config.js` and replace `PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE` with that URL.
5. Upload `index.html`, `styles.css`, `app.js` and `config.js` to the root of your GitHub repository.
6. Enable GitHub Pages under **Settings → Pages**, deploying from the `main` branch and `/ (root)`.

## Permissions and access warning
The script owner must have edit access to the Google Sheet. Your manager can be given **Viewer** access to the Google Sheet. The Apps Script web app must be reachable by the website, which may require a broadly accessible deployment. In this simple version, anyone who can reach the public website/API may be able to submit issues or mark them solved. Do not treat the website as private or role-restricted. For a private work deployment, add Google-account authentication or an approved organisation-only access method before sharing it.

## Test
1. Open the GitHub Pages URL and confirm the connection indicator says `Connected • synced`.
2. Submit a test issue and confirm it appears in the first tab of the Google Sheet as `PENDING`.
3. Mark it solved and confirm the same row changes to `SOLVED`.
4. Open the site in another browser and confirm it refreshes the same data.
5. Test the Excel download.

## Notes
- This package does not read from or write to Google Drive.
- The website refreshes every 20 seconds; use Refresh for an immediate update.
- Ensure the first tab's header row contains the expected column names.

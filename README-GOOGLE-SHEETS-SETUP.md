# AR Edutech Claims V4 — Google Sheets setup

This package contains the latest responsive V4 HTML and the Google Apps Script endpoint.

## 1. Publish the latest app
1. Extract this ZIP.
2. Upload all files and folders inside it to the root of your existing `arclaimv4` GitHub repository.
3. Keep `index.html` at the repository root and keep the `icons` folder intact.
4. Commit the changes and open your GitHub Pages HTTPS URL.

## 2. Create the Google Sheet endpoint
1. Create a new Google Sheet in the Google account that should own the claims data.
2. In that spreadsheet, choose **Extensions → Apps Script**.
3. Replace the starter code with the contents of `GoogleAppsScript.gs`.
4. In the code, replace `CHANGE-THIS-TO-A-LONG-PRIVATE-PASSPHRASE` in `SYNC_TOKEN` with a long, unique passphrase. Do not send it in chat or put it in the public GitHub repository.
5. Save the project.
6. Choose **Deploy → New deployment → Web app**.
7. Set **Execute as: Me**. For the current passphrase-based implementation, set **Who has access: Anyone**. Review the security note below before deploying.
8. Deploy and complete Google's authorization prompts.
9. Copy the web app URL ending in `/exec`.

## 3. Connect the app
1. Open the published V4 app.
2. Click the cloud indicator in the header.
3. Paste the `/exec` URL and the exact passphrase you entered in `SYNC_TOKEN`.
4. Click **Save connection**, then **Sync now**.
5. On the other device, open the same app and enter the same URL and passphrase.

The script creates `Claims` and `App Settings` tabs automatically. Receipt images are saved to a Google Drive folder named `AR Edutech Claims Receipts`; the sheet stores their file IDs. The app saves locally first and attempts automatic sync after claim changes when the connection is configured; you can also press **Sync now**.

## Security note
The current simple setup deploys the script as your account and makes the web app reachable by anyone who has the endpoint URL. The passphrase is stored in each browser's local storage and sent by the app, so it is a practical access barrier, not strong Google-account authentication. Anyone who obtains both the URL and passphrase may be able to read or change synced claim data and access receipt files through the endpoint. Use a dedicated Google account/spreadsheet and do not publish the passphrase. For confidential or regulated claim records, use a Google-authenticated design with per-user authorization instead of this public-endpoint pattern.

## Before replacing your app
Use **⋯ → Backup all data (JSON)** first. Keep the backup until you have confirmed your local records and cross-device sync.

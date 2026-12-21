# Budget

A small home-screen web app for adding spending and income to a Google Sheet budget.
It works offline: entries wait on the phone and sync when the network is back.

Live: https://chs14gh.github.io/budget-app/

## Set up (once)

1. Open the budget sheet on a computer, then **Extensions › Apps Script**.
2. Replace the code with [`apps-script/Code.gs`](apps-script/Code.gs) and save.
3. **Deploy › New deployment**, type **Web app**, execute as **Me**, who has access **Anyone**. Deploy and allow access.
4. Open the app, paste the **Web app URL**, and tap **Connect**.

The Web app URL is stored only in the browser of each device. This repo holds no sheet link or personal data.
Anyone who has that URL can read and add to the budget, so keep it private.

## Add it to the iPhone Home Screen

Open the app in Safari, tap **Share › Add to Home Screen**.

## Files

- `index.html`, `style.css`, `app.js`: the app
- `sw.js`, `manifest.webmanifest`, `icons/`: offline cache and home-screen icon
- `apps-script/Code.gs`: the script that reads and writes the sheet

After changing `Code.gs` in Apps Script, use **Deploy › Manage deployments › Edit › New version** so the same URL keeps working.

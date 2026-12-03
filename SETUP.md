# IT Assets Dashboard: setup

This folder is a self-contained web page. Staff open it on your own web server, sign in with their Praxis Microsoft account, and it reads the live file **ITPortal › Site Assets › Dashboard Data › IT_Assets.xlsx** from SharePoint. Claude is not needed.

## What's in the folder

| File | What it is |
|---|---|
| `index.html` | The dashboard page |
| `config.js` | Settings: the only file you edit |
| `app.js`, `shim.js` | Sign-in, file reading and drawing code |
| `lib/` | Microsoft sign-in (MSAL), Excel reader (SheetJS) and charts (d3), stored locally so no outside CDN is needed |
| `praxis-logo.png` | Logo |

## Step 1: Pick the address (2 min)

Decide where the page will live, for example `https://intranet.praxis.ac.in/it-assets/`. It **must be HTTPS** (`http://localhost` is fine for testing). Microsoft sign-in will not work over plain HTTP.

## Step 2: Register the app in Microsoft Entra (Microsoft 365 admin, about 10 min)

1. Go to **https://entra.microsoft.com** › **Applications** › **App registrations** › **New registration**.
2. Name: `IT Assets Dashboard`.
3. Supported account types: **Accounts in this organizational directory only (Single tenant)**.
4. Redirect URI: platform **Single-page application (SPA)**. The URI is the exact page address from Step 1, e.g. `https://intranet.praxis.ac.in/it-assets/index.html`. Add both forms (with and without `index.html`) if people may open either.
5. Click **Register**.
6. On the app's **Overview** page, copy the **Application (client) ID** and the **Directory (tenant) ID**.
7. **API permissions** › **Add a permission** › **Microsoft Graph** › **Delegated permissions** › tick **Files.Read.All** › Add.
   Then click **Grant admin consent for Praxis**, so staff aren't asked to approve it individually.
8. You don't need a client secret or a certificate.

## Step 3: Fill in config.js

Open `config.js` and paste the two IDs:

```js
clientId: 'the Application (client) ID',
tenantId: 'the Directory (tenant) ID',
```

Leave the other values as they are, unless the file moves.

## Step 4: Upload the folder

Copy the whole folder, including `lib/`, to the web server at the address from Step 1. Open it, click **Sign in with Microsoft**, and the dashboard loads.

## Who can see what

- Only accounts in the Praxis tenant can sign in.
- The page reads the file **with each person's own SharePoint access**. Anyone who should see the dashboard needs at least **Read** access to the IT Portal site, or to the `Dashboard Data` folder. People without access get a clear "no access" message. To restrict who sees it, restrict that SharePoint folder.
- Nothing is stored on the web server. Data is read fresh into the browser each time the page opens. The sign-in is kept for the browser tab only.
- Keep the page on your internal site. The page itself holds no asset data, but there's no reason to make it public.

## Updating the data

Nothing changes from today: upload a new export into **Site Assets › Dashboard Data** and choose **Replace**, so it stays named `IT_Assets.xlsx`. Anyone who opens the page or clicks **Refresh** sees the new numbers, and the top bar shows when the file was last updated and by whom.

Don't rename or move the file. If you must, update `filePath` in `config.js`.

## Without sign-in

**Open Excel file** in the top bar loads any asset export from your own computer. This works even before Step 2 is done. Nothing is uploaded anywhere.

## If something goes wrong

| Message / symptom | Fix |
|---|---|
| "Microsoft sign-in is not set up yet" | `config.js` still has the PASTE placeholders. |
| AADSTS50011 redirect URI mismatch | The address in the browser must exactly match a Redirect URI in the app registration (Step 2.4), including `https`, trailing `/` or `index.html`. |
| AADSTS65001 consent required | Click **Grant admin consent** (Step 2.7). |
| "does not have access to the asset file" | Give that person Read access to IT Portal / Dashboard Data. |
| "was not found in IT Portal › Site Assets" | The file was renamed or moved: put it back as `Dashboard Data/IT_Assets.xlsx`. |
| Blank page / "library did not load" | The `lib/` folder wasn't uploaded. |

# Connect the invite to Google Sheets

Until step 3 is done, the page behaves as before (RSVP opens WhatsApp, blessings stay in the visitor's browser).

## 1. Sheet and script (about 10 minutes)

1. Create a new Google Sheet. Keep its sharing **private**: it holds guests' phone numbers.
2. In the Sheet: **Extensions > Apps Script**. Replace the contents of `Code.gs` with [Code.gs](Code.gs) and save.
3. Pick `setup` in the function list and click **Run**. Allow the permissions it asks for.
   The Sheet now has `RSVP`, `Blessings` and `Log` tabs.
4. **Deploy > New deployment > Web app**. Execute as: **Me**. Who has access: **Anyone**.
5. Copy the URL ending in `/exec`.

## 2. Bot check (Cloudflare Turnstile, free)

1. At https://dash.cloudflare.com open **Turnstile > Add widget**, mode **Managed**.
2. Add the domain where the invite will be hosted (and `localhost` for testing).
3. In Apps Script: **Project Settings > Script Properties**, add `TURNSTILE_SECRET` with the **secret key**.
   Never put the secret key in `index.html` or in git.

## 3. Switch the page on

In `index.html`, fill in `CONFIG`:

```js
apiUrl: "https://script.google.com/macros/s/…/exec",
turnstileSiteKey: "…",   // the site key, which is public
```

Do steps 2.3 and 3 together. A secret without a site key rejects every submission.

## Day to day

- **Show a blessing:** tick `Approved` in the `Blessings` tab. It appears within about a minute.
- **Edited blessings** lose the tick and need approving again.
- **Guest list:** you can pre-fill `Mobile` and `Name` in `RSVP`. Format the Mobile column as plain text.
  A guest's RSVP then updates their row. You may add your own columns.
- **Overwritten by mistake?** Every submission is kept in `Log`.
- **Changed the script?** Deploy > Manage deployments > Edit > **New version**, so the URL stays the same.
- **Limits:** 5 sends per number per hour, 200 in total per hour (`LIMITS` in `Code.gs`).

## Check it works

Open the hosted page on a phone, send one RSVP and one blessing, and look for both rows in the Sheet.

# Backend (Apps Script)

Deployed from GitHub by `.github/workflows/deploy-backend.yml`. Never edit Code.gs in the Apps Script editor.

- The Script ID lives only in the GitHub secret `SCRIPT_ID`; the workflow writes `.clasp.json` from it at deploy time.
- Script Property `SHEET_ID`: the settings sheet's ID. Never put IDs or secrets in this public repository.
- Run by hand in Apps Script: `setupAll` (once), `refreshMenu` (after editing the sheet, to show changes at once).
- Updates go out as a new version of the same deployment, so the /exec link never changes. Never make a "New deployment".

# Pharmacy Inventory System

Independent React/TypeScript PWA for shared, batch-level pharmacy inventory. It is intentionally separate from the existing portal.

## Run locally

Install Node.js 20+, then run `npm install` and `npm run dev`. Run `npm run build` for the production check. The app ships with safe demo medications only.

## Google Apps Script setup

1. Open spreadsheet ID `1X6JPSe0-p1pruDkYbg2lBoYTUzG-TlRvoGsAH0zkEK8` and open **Extensions → Apps Script**.
2. Copy both `apps-script/Code.gs` and `apps-script/MedicationSeed.gs` into the Apps Script project. Keep the seed file as code; it contains only the approved medication IDs and names.
3. Run `setup()` once. It creates missing tabs/columns, adds the 490 medications, registers the three pharmacies, initializes authentication settings and the private PIN pepper. Re-running it only appends missing records; it does not delete or overwrite existing rows.
4. Create the first administrator from the Apps Script editor by running `bootstrapFirstAdmin_('your.username','Your Name','six-or-more-digit-pin')`. Do not put this call in a deployed endpoint or commit the PIN. Delete the temporary call after running it.
5. Deploy as **Web app**: execute as yourself, access restricted to your organization. Copy the URL into a future `VITE_API_URL` environment value (do not commit it).
6. Add employees from the protected admin flow. The server returns a one-time random temporary PIN; deliver it privately, and require the employee to change it on first use.

The server uses ScriptLock, expiring reservations, audit entries, and `clientRequestId` idempotency. The browser must use normal CORS-enabled `fetch`; never use `no-cors`, which hides failures.

## GitHub Pages

1. Create a **new** GitHub repository for this directory.
2. In Actions, use Node 20: `npm ci`, `npm run build`, then upload `dist` and deploy it with GitHub Pages.
3. In the repository settings choose **GitHub Actions** as the Pages source. Do not place Apps Script URLs or credentials in source control; configure allowed values as GitHub environment variables.

## Operational notes

Draft batches stay in local storage while offline and are not marked completed until a server confirmation. The provided UI demonstrates local search, multi-batch entry, duplicate-batch prevention, confirmation flow, and PWA installation. Wire production fetch calls only after the approved Apps Script deployment and identity model are in place.

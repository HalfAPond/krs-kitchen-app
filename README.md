# KRS Kitchen App

> **Work in progress. This is the real production app from our shop in Hawesville, Kentucky, shared to show how it's built. It's still being debugged and isn't meant for anyone else to install or run.**

The KRS Kitchen App is the production tracking app for Kentucky Rebel Scum hot sauce, made by Half A Pond LLC. It lives on a shop iPad. You scan a barcode, type a weight, and the app writes one more line into an append-only ledger. It is how we know what came in, what went into which batch, what got bottled, and what shipped.

Built with Grok Bot. Travis Neff runs the shop and directs the work. Grok Bot wrote and debugged the code with him.

This public copy has had the private parts taken out. See [What was removed](#what-was-removed).

## Screenshots

All screenshots come from a local fake-data copy of the app: made-up employees, a made-up ingredient, made-up lot codes. No real recipes, names, or records.

| | |
|---|---|
| ![Home screen](screenshots/home.png) | ![Start a mash batch](screenshots/mash-start-batch.png) |
| Home screen | Start a mash batch and see open batches |
| ![Batch setup](screenshots/batch-setup.png) | ![Ingredient to batch](screenshots/ingredient-to-batch.png) |
| Batch setup: buckets, ingredients, labels | Scan an ingredient label, enter the weight on the big number pad |
| ![Bucket label](screenshots/bucket-label-print.png) | ![Section 31 menu](screenshots/section-31-menu-placeholder.png) |
| A 4x6 bucket label ready to print | Section 31 screen shell, placeholder entries only |

## What it does

- **Receive ingredients and packaging.** Scan or type the lot, weigh it, attach invoice and lot photos from the iPad camera. The server can read a lot code or receipt from a photo, and can match invoice emails (read-only Gmail) to receiving rows.
- **Make mash.** Start a batch, get a code for every bucket, change the bucket count with an audit line, combine buckets, split a bucket, send buckets to an in-house blend or to a co-packer.
- **Ingredient into a batch.** Scan the ingredient label, enter the weight on a big on-screen number pad. A mash checklist pre-fills per-bucket defaults and tracks what is still owed.
- **Bottle and label.** Log a bottling with cook and fill temperatures, hold time, and invert confirmation against targets kept in a sheet. Deviations and holds are logged, and review and sign-off flags anything still open.
- **Print labels.** 4x6 bucket labels and 4x2 ingredient labels with Code 128 barcodes. The Worker serves the PDF at a real https address so the iPad opens it in its print app. A paper batch sheet is the backup.
- **Ship and return.** Carton in shipping, carton empty, return to stock, receive from the co-packer.
- **Checks and fixes.** pH checks, open deviations, hold and release, lot used up, waste, review and sign off, correct a scan, and previous scans with search.
- **Time clock.** Ship's Clock plus a Duty Officer for who is on the floor.
- **Test Mode.** A switch that sends every write to separate TEST tabs so training never touches the real log.
- **Section 31.** A PIN-gated area for recipes and special projects. The PIN check, session tokens, and revision log are real code. The recipes are not included here.

## How it is built

```
iPad home-screen app (PWA, one big HTML file)
   |  fetch POST /api   (offline queue in IndexedDB, idempotent request ids)
   v
Cloudflare Worker  ---- checks the Cloudflare Access sign-in, allow-lists each call
   |  POST JSON + shared secret
   v
Google Apps Script web app (doPost)  ---- the real logic
   |
   v
Google Sheets: "KRS Scan Log" (append-only, 20 columns) + working tabs
```

- **iPad PWA** in `web/kitchen-app.html`. Plain JavaScript, no framework. A tiny shim (`worker/src/shim.js`) replaces `google.script.run` with `fetch`, so the same page also runs inside Apps Script.
- **Cloudflare Worker** in `worker/src/`. Serves the page, checks the Access token, and forwards only allow-listed calls. The allow-list is generated at build time from the names the screen calls that also exist on the server.
- **Google Apps Script** in `apps-script/`. `kitchen-server.gs` is the kitchen logic, `hosted-api.gs` is the JSON API with the shared secret (only its SHA-256 is stored), `scan-station.gs` is the original Scan Station script, `invoice-email.gs` handles receiving documents, `section31.gs` is the PIN gate.
- **Google Sheets** is the ledger. The Scan Log never has rows deleted. A void keeps the original row, who voided it, when, and why in a separate Void Log and marks the row VOIDED.
- **Hardware:** a Bluetooth barcode scanner (types into the focused box like a keyboard) and a Jadens 4x6 thermal label printer.

### Building

```
python3 tools/build.py
```

This writes `dist/Code.gs` (all the Apps Script files stitched into one paste-ready file) and `worker/build/` (the Worker modules and the page). Nothing is uploaded. See `config.example` for every value you would have to supply and `worker/wrangler.example.jsonc` for the Worker config.

`apps-script/scan-station.gs` contains `/*@INCLUDE ...*/` and `/*@HTML ...*/` markers, so it only parses after `tools/build.py` runs.

## What was removed

This copy is meant to show the shape of the app, not to run our shop.

- All recipes, formulas, ratios, per-bucket ingredient amounts, and batch yields. The mash checklist defaults and the Section 31 recipe screens hold one placeholder each.
- Supplier, co-packer, and staff names. The co-packer shows up as "Co-packer". Employees show up as "Employee One" and "Employee Two".
- Product names. Sauces show up as "Sauce A", "Sauce B", and "Sauce C".
- The type-ahead seed lists (suppliers and items copied from our binders).
- Real lot numbers, spreadsheet and Drive IDs, the Apps Script URL, Cloudflare account and Access settings, domain names, email addresses, and every key or secret.
- Process authority values. Cook, fill, hold, and invert targets are read from your own sheet, and the one built-in invert number is a placeholder.
- Tests, the old installer, backups, and build scripts that talk to our Cloudflare account.

## About the look

The interface is an LCARS-style homage to late-1980s science-fiction control panels. The code and layout are our own. The header uses the official KRS mark.

## Status

Still being debugged on the shop floor. No support, no install guide, no promises.

## License

Not chosen yet. See [LICENSE-NOT-CHOSEN.md](LICENSE-NOT-CHOSEN.md). Until then, all rights reserved.

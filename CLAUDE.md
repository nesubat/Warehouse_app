# Warehouse_app — notes for Claude Code

Local Flask app (Windows, Microsoft Excel via xlwings) that turns retail distribution spreadsheets into packing
sheets, sorted courier labels, packing labels and courier CSVs. Floor staff print what it makes, so a quiet wrong
answer costs real money: **check, report with the Excel row and column, and refuse to generate** rather than guess.

Full plain-language guide to every file: `docs/CODE_GUIDE.md`. Feature list: `README.md`.

## Run and test
- `python app.py` → http://127.0.0.1:5001 (`set WAREHOUSE_DEBUG=1` for Flask's reloader/debugger; never in production)
- `pip install -r requirements.txt -r requirements-dev.txt`, then `python -m pytest -q` (runs without Excel)
- `python tests/fixtures.py OUT_DIR` writes a sample horizontal Final file + Signature Links file to try by hand
- `autostart.py`: Windows logon task that pulls main (only when on main, clean, fast-forward), pip installs when
  requirements.txt changed, and runs app.py in the background (`install` / `status` / `restart` / `stop` / `uninstall`)
- The hook in `.claude/settings.json` lints each edited `.py` and runs the tests; fix what it reports before moving on

## Where things are
Code is grouped by feature under `engine/`; `app.py` (routes) stays at the top and imports from it
(`from engine.courier.courier_export import …`). Paths to `data/` and the app folder come from `engine/core/paths.py`.
- `engine/core/` shared: `core_math.py`, `app_log.py`, `paths.py`, `data_transfer.py` (Back up & Move), `log_view.py`
  (the Logs page reads `logs/warehouse.log` as runs), `progress.py` (the loading overlay's bar: `progress.stage` / `tick`),
  `env_file.py` (loads `.env`: `WAREHOUSE_HELP_URL` -> nav Help link), `project_record.py` (`project_record.json`: tools used, job),
  `app_process.py` (which process serves the port, for `autostart.py restart` / `stop` and `free_port`).
- `engine/packing_sheets/matrix_engine.py` Packing Sheets (xlwings). Writes Final file (a "Code for Pack <name>" column at the start of
  each selected pack), Packing Sheet, and Signature Links (a tab of store codes per tab, `Divider Barcodes`,
  `Label Plugin`). `engine/packing_sheets/subgroup_engine.py` adds "Code for pack <name>: 1-5" columns.
- `engine/label_shuffler/pdf_engine.py` Label Shuffler (codes A, B … Z, AA order, divider sheets, audit report).
- `engine/packing_labels/packing_label_generator.py` vertical files → packing labels (`parse_packing_data`, `generate_packing_labels`).
- `engine/packing_labels/horizontal_distribution.py` + `horizontal_labels.py` horizontal files → the same pack groups → labels in
  packing-sheet order (audit page per pack, divider per code). Item Reference `03T1P2QWXK Store` (serial + this Generate's code). Each label starts
  with a box per packing-sheet code (`code_cells`: header in the job number's place, code in the quantity's).
- `engine/courier/`: `courier_import.py`, `courier_export.py` consignments and the Open360 / OpenFreight CSVs;
  `packing_specs.py` sizes and weights per Packing Spec.
  `courier_services.py` the service list and each group's logo (`data/courier_services.json`; all logos in
  `data/courier logos/`: `<group id>.png` cut by `logo_sheet.py`, dropped ones `logo-<hash>.png`); Stitch Labels puts the logo in the label's slot.
- `engine/addresses/`: `address_book.py`, `address_match.py`, `address_import.py` (bulk update), `address_reference.py`
  (official G-NAF / LINZ data), `nz_regions.py` (NZ regions -> the courier portal's codes, AUCK …; Update in bulk
  learns new ones into `data/nz_region_codes.json`), `collectors.py` (who collects from the warehouse and their courier-region colour; Kyle's
  red on yellow, Gessie blue, 'client' green are standard; script.js section 30 copies its rules, change both together).
- `engine/packing_labels/label_stitcher.py` puts courier labels on packing labels by the code in their Item Ref; a bulk
  pack's (`BULKPACK1QWXK`, its own CSV entry) is set aside 4-up, never stitched.
- Bulk packs (a pallet or a bigger box; the code still says `pallet`): a file's Bulk packs column (merged cell = one bulk
  pack, holding its spec) -> `courier_export.mark_pallets` (preview switches win), one CSV entry each (`bulk_entries`);
  their packs' labels say BULK PACK 1 and count packs ('2 x' is one, no watermark). In the preview a bulk pack's rows
  are in its card (`con_row(c, in_bulk)` macro), not in the table. Users see "bulk pack", never "pallet".
- `engine/acr_labels/acr_labels.py` ACR labels (Generate Labels' second group, `/acr-labels`): Zebra 4.09 x 5.71" labels
  from a horizontal file whose column A names the rows; an ACR code merged across columns is one label of them all.
- `engine/cut_stack/impose.py` Cut & Stack (`/cut-stack`): a PDF imposed N to a sheet in cut-and-stack order, a guide
  sheet first, crop marks with the guillotine settings.
- `app.py` routes. Packing Labels, horizontal labels and Courier Import share `_distribution_page(mode)`.

## Rules that keep labels right
- Never address cells by fixed row/column: find rows and columns by header text and pattern (layouts drift).
- Every unit in a distribution grid must land on exactly one label; reconcile totals and say where they differ.
- Code order is `(len(code), code)` everywhere (Packing Sheets, Shuffler, labels). Don't invent another.
- Item References must stay unique within a job and match what Stitch Labels parses (`label_stitcher.find_code`).
- Changing barcode text, references or label order changes what's printed: add or update a test in `tests/`.
- Signature Links tabs that aren't store codes are listed in `engine.core.core_math.NOT_STORE_TABS`; add new ones there.

## Security (applied; keep it that way)
- Local app on 127.0.0.1. Actions are guarded by `same_origin_only` in `app.py`; don't add GET routes that change
  things without adding them to `ACTION_GETS`. No `debug=True`, no `host="0.0.0.0"` without a login in front.
- JSON inside `<script>`: `|tojson` or `script_json()`, never `json.dumps(...)|safe`. In JS, `textContent` for data
  from files; `innerHTML` only with `esc()`.
- Uploaded files: `secure_filename`, check the extension, keep them inside `UPLOAD_FOLDER`. XML from xlsx files is
  parsed with defusedxml. SQL values always as `?` parameters.

## Style
- UI copy is plain, short and tells the user what to do next. Reuse the existing classes in `static/styles.css`
  (`.pl-csv-option`, `.blueprint-card`, `.metric-badge` …) so new screens look like the rest of the app.
- Comments explain *why*, in plain language, as in the existing code.

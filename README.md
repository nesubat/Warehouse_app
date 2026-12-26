# 📦 Packaging Automation Suite

The **Warehouse Automation Suite** is a robust, local Flask-based web application designed to automate complex warehouse packaging and distribution workflows. It streamlines the process of calculating item allocations, generating iterative packing sheets, sorting PDF shipping labels based on dynamic signature codes, and producing printable packing labels with a ready-to-import courier consignment file.

📖 **How the code works:** see the [Code Guide](docs/CODE_GUIDE.md) — every file explained in plain language, plus the full rules the Generate Labels tool applies.

---

## ✨ Key Features & Modules

### 1. 📊 Matrix Engine (Create Packing Sheets)
*   **Automated Allocation:** Upload raw Excel distribution lists and dynamically scan for active tabs.
*   **Custom Coordinate Mapping:** Visually map start cells, job IDs, and store columns via the frontend.
*   **Signature Generation:** Mathematically calculates unique packing signatures and outputs a clean, side-by-side Matrix layout alongside the original data.
*   **Job numbers in more than one pack:** the Blueprint Previews list each one and the packs it's in ("J476699-01 is in Spring Sale | Pack 1, Easter | Pack 1") before you generate; the download page lists them again and the Packing Sheet's Job numbers tab marks them red. Generate still goes ahead.
*   **File names carry the job number itself:** `Packing Sheet_J481189.xlsx` and `Signature links_J481189.xlsx`, as the dashboard shows the job (not `J481189-01`); a job number cell with something else in it is used as written.

### 2. ✂️ Sub-Group Engine (Iterative Processing)
*   **Targeted Sub-divisions:** Break down parent packing groups into smaller, specific item ranges (e.g., items 1-5, 6-10).
*   **Stackable Stages:** Fully iterative workflow. Generate `Stage 1`, and then use `Stage 1` as the baseline to seamlessly generate `Stage 2` without overwriting historical data.
*   **Smart Layouts:** Automatically handles Right-to-Left column insertions in source files and Side-by-Side matrix layouts in master packing sheets using `xlwings`.

### 3. 🖨️ PDF Label Shuffler
*   **Signature Matching:** Upload raw PDF store labels and automatically sort them to perfectly match the Excel Signature Code groups.
*   **Divider Injection:** Optional toggle to insert visual divider pages between different packing groups to assist floor workers.
*   **Installer Barcodes:** Tick "This campaign is being sent to an installer" on a tab in the Distribution Mapper, and every divider sheet for that tab carries a Code 128 barcode for each job number in that code's bag, captioned with its kind and quantity (e.g. `J476699-09 K1 x 1`).
*   **Safe Duplicate Handling:** If the Signature Links file has duplicate store names, nothing is deleted — open the file, fix it, and click "Recheck File" to continue instantly, without re-uploading.
*   **Job number for a new project:** a project started on the Label Shuffler asks for its job number (e.g. `J476523`); it can't go on without one, and the dashboard shows it on the project's card.
*   **Audit Report:** Every shuffled PDF starts with a report page listing any missing/unmatched stores (grouped by code, auto-laid-out into columns) and flagging any code group where a store name repeated unexpectedly, so a mis-sorted batch is never silently trusted.

### 4. 🏷️ Generate Labels & Courier CSV (Label Maker for Vertical Distribution)
*   **One Label per Box:** Each merged **Packing Spec** cell becomes one A4-landscape packing label: a 107 × 150 mm space for the courier label, the Packing Spec in a bold black panel, the store and address, `LABEL X OF Y` / `PAGE X OF Y` counters, and one rounded box per item.
*   **Barcodes:** Every item box carries a Code 128 barcode of its job number. A job number used on several rows gets one kind per row — `J477161-26 K1`, `K2`, `K3`… in reading order, K1 being its first row in the first tab — the same idea as the Distribution Mapper's divider barcodes.
*   **Drag-and-Drop Cell Layout:** Choose the order of image, description, dimensions, job number, quantity, material, install and notes inside each box. Each block keeps its own style wherever it's placed, and text wraps and shrinks so nothing ever spills outside the box.
*   **Thorough Checks Before Printing:** Missing job numbers or packing specs, a pack with mixed addresses, store names or Install flags, a store with conflicting addresses, missing images — each reported with its Excel row and column. Errors lock Generate until fixed; warnings don't. Spelling differences such as capitals, punctuation and Street/St are ignored.
*   **Messy Addresses Made Standard:** Installer addresses typed into one cell (e.g. `Steven Priestley - Wilson Storage, 68 Ricketts Road, Mount Waverley, Vic, 3149 - ATL`) are split into receiver, contact, address lines, suburb, state, postcode and Authority To Leave (`Wiley Park, 2195, NSW, Australia`, postcode before the state, too). An Install = Y pack is never sent under the store's name: its receiver is the name or Attn person in the address cell (or the Receiver Name column), so one installer's packs for several stores are one consignment; with no name anywhere the preview asks for one. The item references still name the store.
*   **Collect from warehouse:** every consignment in the preview has a **Collect from warehouse** box. It ticks itself only when the address says Kyle collects (`Kyle collect from warehouse`, `Kyle to collect`); tick any other by hand and type who collects (a name the file gives is filled in). Collected packs are left out of the courier CSV; each label's courier region names who collects, the store and **PACK 1 OF 3**, filled with that person's colour. Kyle is always yellow, Gessie blue and any name with "client" green, on every computer; other names keep a colour of their own on each computer. The Address Book page lists the names and their colours.
*   **Bulk packs:** a bulk pack is a pallet or a bigger box that several stores' packs travel in. A **Bulk packs** column in the distribution file (a merged cell over the stores that go together, holding the bulk pack's own Packing Spec such as `Pallet1200800500` or `CS700600300`) puts those stores' packs in one bulk pack straight away. Each bulk pack goes in the courier CSV as **one entry of its own** (its size, cubic, item type and weight from that spec, the receiver and address of its first consignment with a complete address); its courier label goes on the bulk pack and Stitch Labels sets it aside, 4-up after the packing labels, never stitched. In the preview each bulk pack has a card above the consignment table with that entry (its **Service**, **Packing Spec** and **Weight** can be changed) and its consignments' rows, which aren't listed again in the table: tick any and **Split** to take them out (each is sent on its own again), **▸** shows a consignment's packs. They all go to the bulk pack's one address, so the rows have no ✏️ or ATL of their own: the card's own ✏️ and ATL change the courier CSV entry's receiver, Attn and address. A consignment at a bulk pack's address but not in its cell is suggested on the card itself: **Add to BULK PACK 1**, or **Keep separate**, which sends it on its own (each of its packs its own courier CSV row and courier label, stitched as usual) and stops the suggestion. People at one address in no bulk pack are suggested too, also when the address has no postcode yet. Every consignment row in the table has a **Bulk pack** switch. On, it goes in a bulk pack (its own, or its address's when someone there already is) and a picker beside it says which: pick another to put it with those rows (any address), or **New bulk pack**. Several people at one address (another receiver or Attn; the address written alike, merged across rows, or a typo apart) are kept together under an amber banner suggesting a bulk pack, with **Combine into a bulk pack** / **Split all**. The packs in a bulk pack have no courier CSV rows of their own, and their packing labels' courier box is filled in the bulk pack's colour with **BULK PACK 1 · PACK 3 OF 6** and, smaller, where the whole bulk pack goes: the receiver, Attn and full address of its courier CSV entry (the pack's own store stays under the box), so packers can put the packs together whenever they were packed. A bulk pack holding different addresses says so in the preview and on the job report. Packs are counted, not boxes: a `2 x` pack in a bulk pack is one pack with one label and no BOX 1 OF 2 watermark (a `2 x` pack sent on its own keeps both labels and the watermark). Bulk pack colours are strong with white text, never a collector's; Collect from warehouse wins over a bulk pack; Stitch Labels expects no courier label for the packs in one. A postcode column headed **P/C** is read as the postcode.
*   **Item numbers on the labels:** an item's number (an **Item Number** / **Item No.** column in vertical files, an Item Number row in horizontal ones, or a row with no label holding a different whole number under every item) prints alone in a grey box of its own on each item box (**12**), as plain to see as the job number and the quantity. The tab's card says which row it came from.
*   **Filters like Excel's:** State, Country and Packages filters over the consignments, each a list of tick boxes with counts and (Select all). The State filter has **Courier areas** above the states: **Flash-NSW** and **StarTrack FPP · 1 package** (consignments of a single package). Packages: 1 package, 2 or more, or collected.
*   **Postcodes from verified addresses:** when the courier-verified addresses give a suburb one postcode (BRISBANE → 4001), consignments in that suburb get it straight away, and the state too when it's missing (tagged in the preview); the official data isn't asked about them. When verified addresses give the suburb different postcodes, each is a one-click choice.
*   **Suggestion order:** the same store's saved address first; the official data's street suggestions only when the address book has none for that store (or after Keep as is on it).
*   **📍 Map** by each receiver in the Address Book and in the consignment preview opens Google Maps searched for that store and address in a new tab.
*   **Address-book streets for the same store only:** a saved address is offered for a consignment only when its receiver has the same name (not just a similar one).
*   **Addresses with gaps:** a suburb with no postcode gets its postcode filled in from the official G-NAF data when the suburb is one place with one postcode (tagged **Postcode filled**; ✏️ → Reset to Excel undoes it). A suburb in several states needs the state written with it; one New Zealand has too (Albany, Richmond) needs the state; several postcodes, or no state to decide, is left to you with the reason under the address and the official data's **Use …** fix (`No postcode: WILEY PARK NSW is 2195` → **Use WILEY PARK NSW 2195**), even with nothing saved in the address book. A city with no postcode of its own (Hervey Bay) is offered its suburb's. A country written after the suburb (`Albany NZ`, `Lower Hutt NZ 5010`) is read as the country, so New Zealand addresses aren't checked as Australian. LINZ has no NZ postcodes, so those come from the address book only.
*   **Courier Consignment CSV:** Packs going to the same address for the same person (receiver and Attn) are combined into one consignment; someone else at that address is a consignment of their own, under their own name (or goes in the address's bulk pack). Consignments are numbered in the distribution file's order (#1 is its first store), each with its **S.No** from the file under the number, so the preview, the job report and the CSV follow the distro. Carton size, cubic, weight and item type come from the Packing Spec (`OB1370170170` → 137 × 17 × 17 cm). Ready for import into the courier portal.
*   **Review Before Generating:** A consignment table lets you fix any address (✏️), pick a courier service per consignment from a dropdown (most-used first), and filter by state to apply a service to many at once. Fixing an address (✏️ Save or a one-click **Use …**) keeps the service picked, **Keep separate** and **Keep as is**. Search looks only at what the table shows (not the edit form's labels, other receivers' saved addresses offered as options, or a service list's other choices), so it finds the consignments it names and no others.
*   **Address Book:** Every address sent to the courier is saved automatically, along with how it was spelled in Excel, so the next file with the same spelling gets the clean (or corrected) address offered under the row (📇 Address book … **Use** / **Keep as is**). A store whose Excel address isn't the one saved for it gets its saved address (verified first) offered too, with what differs highlighted. The saved addresses also act as a suburb directory: a missing or unchecked state, postcode, country or suburb is offered from other saved addresses in that suburb (📇 Saved addresses: Postcode 3222 … **Use 3222**), and changes only that field — useful for New Zealand, where the official data has no regions or postcodes; the preview always starts from the Excel address and nothing is filled in by itself. A **To check** list above the consignment table ranks everything in three tiers, one line per problem with its rows or consignments under it: **Needs attention first** (the file's major problems such as a Packing Spec with no quantities, packing specs with no size — with a link straight to that spec on the Packing Specs page — no address, and the official G-NAF / LINZ data saying a suburb, state, postcode, country or street isn't on record), **Worth a check** (other checks, address-book options and hints) and **For information** (addresses new to the address book, saved on Generate). A click goes to the row; nothing blocks Generate that didn't before. Search, add, edit and delete on the 📇 Address Book page (☑ Select ticks several to delete at once; shift-click ticks a range); suggestions appear as you type in the consignment edit form. Stored locally in `data/address_book.db` and built to stay instant at 50,000+ addresses.
*   **Verified Addresses:** After uploading a consignment CSV to the courier portal, download the verified addresses (CSV or Excel, any column layout — only the address columns are read) and add them with **⬆ Update in bulk** on the Address Book page. Each row is matched to the address it corrects (by item reference across all projects, or receiver name), every change is shown for review (old → new, highlighted) before it's saved, and applied addresses are marked ✓ Verified.
*   **Packing Specs:** The 📐 Packing Specs page holds the size, weight and item type the courier CSV uses for each Packing Spec. OB, CS, Pallet and FP codes carry their size in millimetres (OB1701701200 → 17 × 17 × 120 cm; FP120170 → 12 × 17 × 5 cm, the third size set on the page). Named specs (A4 box, SRA3, P7 jiffy bag…) use the values entered on the page, and new specs found in a file are listed there to fill in. Every carton's weight (a Pallet code starts at 200 kg) can be changed in its box in the consignment preview.
*   **Export details (OpenFreight, outside Australia):** commercial value, descriptions, origin, contents qty and $AUD, and tariff code (HS 4911.10 by default) are filled in for international deliveries; edited per job in the preview, with Save as default / Reset to default.
*   **Courier CSV choice:** Open360, OpenFreight (the older courier CSV) or both, chosen above the project name for every job (Generate refuses without one); both carry the same Item References, so labels from either stitch by code. Each consignment can have its own service; the report lists them all, and merging keeps the kept address's service (asking first when they differ).
*   **TIG Open360 CSV:** Generate also writes the consignments in TIG Open360's 46-column bulk-upload format (`… - Open360.csv`), one row per label in the distribution file's order, with the Consignment Reference as its Shipment Reference and an Item Reference `01T1QWXK Store`: the label's serial (count in its tab, T + tab, also printed on the packing label as `01T1. Store`), a random code of its own (different on every row: `01T1QWXK`, `02T1HBRM` …), then the store. Serial + code is what Stitch Labels matches, so labels of another job or an earlier Generate never land on the wrong packing label. All selected tabs go into one CSV, and the packing labels PDF has a divider page between tabs.
*   **Stitch Labels:** From the dashboard, upload the courier portal's label PDF and every courier label is placed on its packing label's courier region, matched by the unique code in its Item Ref, as a sharp 600 dpi image so barcodes still scan; portrait, landscape and sideways labels all come out upright. Output: `Complete Labels <n> - <job> - <project> - <time>.pdf` (packing labels alone: `Packing Labels Only <n> - …`).
*   **Packs of several boxes:** a Packing Spec like `2 x OB170170170` (also `2x`, `2 xOB`, `2 OB`) makes one packing label per box, each with a diagonal "BOX 1 OF 2" watermark; the Open360 row has Item Quantity 2, and stitching puts each box's courier label on its own box.
*   **Courier logos on the labels:** each packing label's first page has an empty logo slot right under the courier label region, its full width (about 107 × 16.4 mm, for strips of about 6.3 : 1); the Packing Spec is in a small black box at the foot, beside the LABEL / PAGE chips. Stitch Labels fills it with the logo of the service the label is booked with, read from the project's courier CSV as saved (Open360 last). The Stitch page lists the job's courier CSVs (one changed after Generate is marked): pick the one with the current services, or attach a CSV changed elsewhere (kept beside the others, nothing replaced). Its services pick the logos, and any consignment whose address in it differs from the packing labels is listed in the stitch result and the log. A logo goes only on packing labels that got a courier label (it names the courier of the label beside it). Each logo goes into the PDF once and is reused on every page.
*   **Nothing goes missing quietly:** after Finalise, every packing label still without a courier label is listed in red with its page in the Complete Labels PDF (and in the PDF's report), so it can be found and booked.
*   **Stitch in two steps:** every courier label is read and matched first (a fraction of a second). All matched: the Complete Labels PDF is made at once, with Download and Open file. Otherwise straight to matching by hand, where Save changes only saves and Finalise stitches once. Every stitch keeps its own Complete Labels file, and courier labels that come in batches build up: a new stitch builds on the latest one (or another picked under **Build on**, or starts fresh), keeps everything it placed and fills what it still lacks; the Stitch page lists each stitch with what it placed and what's still without a courier label. A pack that gets a second courier label in a later batch (booked again) is shown with both labels on the matching page: use the new one or keep the earlier one before Finalise.
*   **Column mapping in the preview:** fields the rules found are green chips (hover: the Excel header and cell; click: pick another column), ones set by hand blue; only the fields still to map are listed, the required ones in red. Remembered per file and tab in the browser.
*   **Project names:** at most 50 characters on every project page, so every file of a project still opens in Excel (the name is in the folder and every file name).
*   **Refresh-proof pages:** every upload page reopens where it was after a refresh (no resending the form), the upload isn't deleted by it, and files picked but not sent yet stay in the upload box. A picked file is copied when it's picked, so saving it in Excel before pressing Scan no longer ends in "This site can't be reached".
*   **One receiver at different addresses:** a store's (or installer's) consignments at different addresses sit next to each other in the preview, across all tabs, marked "look like one place" or "really differ": pick the address to keep and Merge into one. Merging (and Keep separate) happens on the page at once; it goes to the server with Generate (or Update Previews). The Keep list starts on a complete address; one with no postcode is marked, and a group with no address at all says to give one an address first.
*   **Flash-NSW in the State filter:** shows only the consignments in Greater Metro Sydney (Flash Couriers' area, by postcode), so **Apply to shown** gives a Flash service to just those. The postcode ranges are `REGION_FILTERS` in `engine/courier/courier_services.py` (Australia Post's Sydney metro: check them with Flash).
*   **Matching by hand:** Courier labels the codes didn't match are paired from the address printed on them and shown side by side with their packing labels (full addresses), grouped by receiver; equal counts at an address are matched in order. ✓ each pair (it joins into one box and the next ✓ comes under the pointer), ✕ to split, ↶ Undo on hover, Match all 100% for the sure ones; labels still to match sit beside their closest packing label with a ✓ (or Other… to pick one), and dragging still works; Save re-stitches in the background and remembers the matches. Labels still unmatched can be added 4-up at the end in cut-and-stack order, or left out; page 1 of every PDF is a job report with the job number and what needs a look.
*   **Label Map:** A hidden JSON file records which PDF page each label (and each box of a multi-box pack) is on, where it's headed and its code (serial + the row's code), so Stitch Labels can place each courier label onto its packing label.
*   **Store, Receiver and Attn (both tools):** a Store Name column names the label and the Item Reference, a Receiver Name column is who the courier delivers to, and an Attn column is the contact; they can be the same or different. No Receiver Name: the receiver comes from the address cell, else it's the store. No Store Name: the receiver's name stands in for it.
*   **Items under the address:** in the consignment table each consignment's items (Item Reference, spec, size, weight box) sit under its address, three to a row, with the address in a larger font.

### 4b. 🏷️ Generate Labels: Horizontal (Label Maker for Horizontal Distribution)
*   **Same page, other layout:** Generate Labels → **Horizontal**, for files with a row per store and a column per item, packs under merged headers (the Packing Sheets layout).
*   **Packing-sheet codes as headers:** the "Code for Pack …" columns Packing Sheets adds (and Sub-Group's "Code for pack 1: 1-5") are read like job numbers, each store's code in its cell. No code column: codes come from the Signature Links file, else are worked out exactly as Packing Sheets does.
*   **Signature Links as the plugin:** Packing Sheets now writes a **Label Plugin** tab into the Signature Links file (rows, store column, packs, stock columns per tab). Upload it with the distribution file (e.g. from the shared drive) and the header rows fill themselves in; tick the tabs to use (no tab starts ticked, as on Packing Sheets). The dividers Generate Labels makes have no barcodes (each item on the labels has its own); the Label Shuffler's dividers still carry the installer barcodes. The Label Shuffler skips the tab.
*   **Signature Links decide the grouping:** attached, its codes group the labels. They're checked against the quantities and the file's own code columns, and any difference (or a store it doesn't list) is a ⚠ warning in the preview and on that pack's audit page; Generate goes ahead. With Signature Links the packing spec box says just `PACK 2`: the codes are in the label's code boxes.
*   **Blueprint Previews first:** each tab's layout as Packing Sheets shows it (last column, last row, stores, the Packing Spec columns and each pack's columns, e.g. "1 spans from M to R"), before the Data Previews, to check the packs' ranges. A job number in more than one pack (in one tab or across tabs) is listed at the top, as on Packing Sheets.
*   **Packing Sheet and Signature Links made too:** scanned without a Signature Links file (not from a Packing Sheets project), Generate also runs Packing Sheets on the file with every pack and puts its Packing Sheet and Signature Links into the labels project, whatever the label order. A Final file sent without its Signature Links isn't coded again; Excel failing doesn't stop the labels (the result page says so).
*   **Label order (horizontal files):** group each pack's labels by allocation (code A, B, C … on the label, with or without a divider before each code), or don't group: the sheet's store order, no dividers (each label still has its code boxes).
*   **Packing-sheet order:** an audit page per pack (labels, boxes, codes and units to check against the packing sheet, where the codes came from, and anything to check), then code A, B, C … with the Label Shuffler's divider sheet before each (switchable), stores in sheet order. Standard A4 packing labels.
*   **Code boxes on every label:** each pack's packing-sheet code is its own item box, first on the label: the code column's header ("Code for Pack 2", or a sub-group's "Code for pack 2: 1-2") where a job number goes, and the store's code (A, B, C …) where the quantity goes. No barcode, and never counted as units.
*   **Item Reference:** the store's number in its tab, T + the tab, P + the pack, then a random code of this Generate: `03T1P2QWXK Chadstone`, in both courier CSVs and the label map, so Stitch Labels matches by it. The packing label shows the serial (`03T1P2.`). The code is new on every Generate, as for vertical files, so a courier label of another job, or of an earlier Generate of this one, can't land on these labels. Projects made before the codes (`03T1P2 Chadstone`) still stitch: their labels' store names are checked as well.
*   **Checks:** quantities that aren't numbers, packs marked x with quantities, a code column that no longer matches the quantities (no Signature Links), units on no label, TOTAL row differences — each with its Excel row and column; errors lock Generate.
*   **Units that would go missing are refused:** two packs with the same name or the same pack number, quantities in a row with no store name, quantities in a column with no job number (or a job number outside every pack header), and stores added below the Label Plugin's last store row (run Packing Sheets again). Anything else in a quantity cell (`TBC`, `-2`, `1.5`) goes on the label as written; only blank, `-` and `0` are empty. Each names its cells; fix the file and upload it again. A label is never overwritten by another one.
*   **Pack audit:** Labels, Boxes, Codes and Items (the pack's item columns), the Packing Specs as badges like the preview's (`OB600100100 × 7`), where the codes came from, and what needs a look.
*   **One name, two places:** a store or receiver at different addresses gets a heading with **Merge into one** and **Keep separate** (for different places that share a name: the heading and the file's warning about it go). Every address shows its country code (AU too).
*   **Item cards named like the labels:** each carton in the consignment table reads as the packing label prints the store under the courier logo (`145T2P1. Rebel Karrinyup`: the store's number in its tab, T + the tab, P + the pack). Vertical files keep `Label 1 - Store`.
*   **Working through To check:** it counts the consignments still to check out of all that needed it (`3 of 8 consignments still to check`, also on the table's bar), and once a fix (Use, Keep as is, ✏️ Save) leaves a consignment with nothing to check, the page moves on to the next one; when it was the last one, the page stays where it is.
*   **ATL in one click:** under each receiver in the consignment table, an **ATL** switch is green when on and grey when off; a click turns Authority to leave on or off without opening ✏️ (the ✏️ tick box shows the same). It doesn't count the address as checked.
*   **Item boxes line up:** every block chosen for the item box takes the same height in every box of the tab, even where an item has no value for it, so job numbers, barcodes and quantities sit on the same line across the label (the live preview does the same).
*   **A cell layout per tab:** each selected tab has its own Mapped Headers / Customize Cell Layout / Live Preview (its rows of the file differ from another tab's), and its labels are drawn with that tab's layout. Each live preview shows that tab's first package group, so every tab can be checked.
*   **The To check count goes with you:** the consignment count ("176 consignments: 8 of 46 still to check") sits on the floating Open Excel box too; a click goes to the To check list.
*   **Job numbers in more than one pack** are listed before generating (Blueprint Previews) and again on the download page, as on Packing Sheets.

### 4c. 🏷️ Generate Labels: ACR labels (Zebra)
Generate Labels has two groups: **Packing labels** (above) and **ACR labels**, labels for the Zebra GK420d (4.09 × 5.71″ stock) from a horizontal file whose column A names the rows.
*   **Rows:** Job Number, ACR Code (or Portal ID), Size, Quantity, Description, Item Number, Bulk and Artwork, found by their names in column A, in any order. From column B on, a column per item; a value merged across columns counts for each of them.
*   **A column on its own:** one label per unit (`Qty: 1`): Job N, size, description, Item No, the artwork in colour, then the ACR SKU under it, and Qty.
*   **Quantities with a unit:** `7 sets` makes 7 labels of `Qty: 1 set` (Bulk Y: one of `7 sets`). A part amount (`2.5`) is one label of it all, listed to check. Blank, `Remaining` or 0: no labels, counted in a folded "columns with no labels" line (open it to see which).
*   **ACR code merged across columns:** one label carries them all, side by side as in the sheet (turned sideways on the page), the ACR SKU across the bottom. More than 4 columns go in rows shared evenly (5: 3 and 2, 7: 4 and 3), every column the same width, a shorter row centred. The group's smallest quantity is how many labels: B 6, C 12, D 24 → 6 labels of B 1, C 2, D 4. A quantity that doesn't split evenly is spread out (10 over 6: 2, 2, 2, 2, 1, 1) and listed to check; the labels are still made.
*   **Bulk Y:** one label with the whole quantity. **Quantity merged across a group's columns:** that quantity for each, said once on the label (Qty under the artwork, above the ACR SKU), as a shared job number is.
*   **📂 Open Excel / 🔄 Update Previews** (bottom right, as on the other pages): change the file in Excel and read it again; changes not saved yet are saved first, and Generate closes the Excel window before the file moves into the project.
*   **Tabs:** the first tab laid out for ACR labels is read on upload; picking another tab reads it at once, and a tab that isn't for ACR labels only says so (the file stays, pick again).
*   **Page numbers** small at each label's bottom right; a preview lists every group and its labels before Generate (a quantity merged in the sheet is merged in the table too, "once on the label"); **Open in Cut & Stack** prints several to an A4 / A3 sheet. An ACR labels project's dashboard card has a **✂️ Cut & Stack** button for the same: it opens the Zebra labels PDF by its generated name (`ACR Labels N - …`), so it works again after every Cut & Stack (each saved as a new `Cut and Stack N` beside it).

### 4d. ✂️ Cut & Stack
Upload a PDF, choose the sheet (A4, A3, SRA3, A5, Letter, Tabloid) and how many pages go on each: the pages are imposed so the printed stack, cut into its piles and stacked pile 1 on 2 on 3 …, reads page 1, 2, 3 … in order.
*   **At 100% with a gap** (2 mm by default) when the pages fit; otherwise the page says so and shows the choices, each as its first sheet: scaled down to fit, butted together at 100%, or fewer to a sheet.
*   **Guide sheet first:** each position's pile number, printed and cut with the stack so every pile has its number on top, and the guillotine settings in cutting order, as big as the sheet allows (up to 11 pt, in a margin or across the first row, whose numbers then shrink below it; never over another text).
*   **Crop marks** on every sheet, each with its distance from the sheet's left / top edge in mm, in bold. The numbers are exact in the file; a printer can shift the print 1–2 mm, so test-cut the first sheet and follow the marks where they differ.
*   **Saved in a project with its PDF** (and any earlier uploads of it: every upload ends up in its project). The project's dashboard card has a **✂️ Cut & Stack** button that opens the page with that PDF again, to redo it on another sheet or with more or fewer to a sheet.
*   **Quick on big files:** the marks are drawn once and every sheet is a copy of them, and each page keeps only its own fonts and images (a 175-page label file: 42 s before, under a second now).

### 5. 🚚 Courier Import (Generate Courier Import File)
*   **The courier CSV straight from an address list**, no packing labels: one row per store / receiver with its address, and one column per pack group headed **1, 2, 3 …** (or P1, P2 …). Each store's cell under a pack holds that pack's Packing Spec (`OB600100100`, `Box`, `2 x OB600100100` for two boxes).
*   **x / X (or blank) under a pack:** that store doesn't get that pack; it isn't counted for it.
*   **Not pack columns:** numbered columns that hold only numbers (item quantities), and a number heading several columns at once (a merged cell over a pack's items).
*   **Item Reference:** `T<tab>P<pack> Store`, e.g. `T1P2 Corio Village` = pack 2 of the first selected tab for Corio Village. Open360's Item Reference and OpenFreight's Reference both carry it.
*   **Same page and steps as Generate Labels:** tabs and header rows, Column mapping (address columns plus Attn, Address 3 and one chip per pack column, with a row to add another pack column by hand), the consignment table with the address book, ✏️ edits (country and service too), merging one receiver's addresses, a service per consignment, weights, export details, the Open360 / OpenFreight choice, a 50-character project name, refresh-proof pages.
*   **Consignment Reference:** the job (J + 6 digits) found above the header row (`J466307-11` → `J466307`), else in the file name; type it in if there's none.
*   **Output:** a project folder with the Excel file and the chosen CSV(s); the success page counts the items and consignments and lists any item left out for having no address. The dashboard tags these projects 🚚 Courier Import (nothing to stitch).

### 6. 📍 Address Data (official AU / NZ addresses)
*   **Sources:** G-NAF (Geoscape, data.gov.au, CC BY 4.0, released quarterly) for Australia; LINZ NZ Addresses (data.linz.govt.nz, CC BY 4.0, updated weekly) for New Zealand: either the Shapefile export downloaded from the LINZ website (`lds-nz-addresses-SHP.zip`, put in `data/reference_downloads/`, no key needed) or downloaded by the app with a free LINZ API key. LINZ has no postcodes, so NZ postcodes aren't checked; suburbs and towns are (a town finds all its suburbs, and macrons don't matter: Takaka = Tākaka).
*   **Kept on this computer:** `data/address_ref_au.db` (about 180 MB: 17,581 localities, 2,644 postcodes, 767,000 streets, 10.6 million street numbers) and `data/address_ref_nz.db` (about 27 MB: 3,221 suburbs/localities, 81,000 streets, 1.8 million street numbers; loads in about 5 minutes). The G-NAF zip (1.9 GB) stays in `data/reference_downloads/` until a newer release replaces it. Loading G-NAF takes about 6 minutes; the old data stays in use until the new one is complete.
*   **Updates when you choose:** the 📍 Address Data page (from the Address Book) checks for newer releases on request, downloads and loads in the background with a progress bar, and shows a reminder after 30 days. Downloads resume after a dropped connection.
*   **Lookup:** suburb + postcode + state together, the street in that suburb, and the number on that street; with suggestions ("Richmond is 3121; 3122 is Hawthorn", "Mount Waverly is spelt Mount Waverley") in about 5–15 ms. Street types written any common way (Rd, Ave, Blvd, Hwy …) and spacing differences (Glenhuntly / Glen Huntly) are read alike. The page has a lookup tester and a check of the whole address book (your 32 entries: 30 fully verified in 0.4 s).
*   **New Zealand regions** go to the courier as the portal's codes (Auckland, AUK -> AUCK; Canterbury -> CANT …), whatever the file writes. Update in bulk keeps them current: a verified NZ address with another code for its region teaches the app that code (`data/nz_region_codes.json`, in Back up & Move too).
*   **In the consignment preview (both tools):** each address is checked against the address book first (an entry the courier portal verified settles it; a saved one that isn't verified is checked too, but the official data's view is then only a grey note), then against the official data. Soft on purpose: only the part that differs (suburb, state, postcode, country, street) is underlined in amber, with the reason under the address ("3122: RICHMOND VIC is 3121; 3122 is HAWTHORN"), one-click fixes ("Use RICHMOND VIC 3121") and **Keep as is**. A street not on record is a grey note; a street number not on record only shows on hover. Mismatches are listed after "No address" and "Check address", counted above the table, and listed on the job report; nothing blocks Generate. An NZ address saved as AU is spotted ("Looks like a New Zealand address"). A suburb typed into an address line instead of Suburb (at the end of the line, even with the state and postcode after it, or as its own part between commas) is offered as **Use EVERTON PARK QLD 4053 (out of Address Line 1)**, which moves it into Suburb; this works when Suburb and Postcode are both empty too.
*   **In the address book:** every entry is checked against the official data once after each update of it (in the background, no timers); an entry added, edited or first saved by a Generate is checked once when saved. Entries that don't match are listed first, in amber, with the same fixes, Keep as is, and a **⚠ Needs a look** filter. Only the bulk update from the courier portal's processed CSV marks an address ✓ Verified; matching the official data doesn't.
*   **Suggestions while typing** (✏️ form and Address Book editor): saved addresses the courier verified first, then other saved addresses (whole addresses), then the official data field by field: a suburb fills suburb, state and postcode; a postcode lists its suburbs; a street lists the suburb's streets (with "✓ number on record"); with no suburb yet, a street name offers whole addresses. ↑ ↓ Enter. A **Clear address** button empties the address fields (receiver and contact stay).

### 7. 💾 Back Up & Move Data
*   **Export** any of the address book (with verified marks, Keep-as-is choices and learned Excel spellings), packing specs, the courier services with their logos, export details, the service code order and the address data settings (the LINZ API key) as one `warehouse-data-<date>.zip`: one thing or everything.
*   **Import** that zip in another copy of the app: it lists what's inside to choose from; the address book and packing specs can be **merged** (adds what's missing, keeps verified marks) or **replaced**; settings are replaced. The current files are copied to `data/backups/before-import-<time>/` first. Imported addresses are checked against the official data.
*   The `data` folder isn't in git, so this is how a fresh clone gets your data. The official address data isn't included (about 200 MB): load it again on the Address Data page.
*   From Home, the Address Book and the Packing Specs page.

### 7b. 🚚 Courier services (Address Book page)
*   **The service list** offered in the preview and written in the courier CSV is `data/courier_services.json`: services grouped by carrier (DHL, FEDEX International, Flash Couriers, Startrack Premium/Overnight, Startrack Road Express, TNT OVERNIGHT, TNT International, Toll Priority …), others on their own. Add, edit, move or delete services and groups on the Address Book page, or add one on the fly in the preview with **+ Add service**.
*   **One logo per group:** every logo is kept in `data/courier logos/`. A file named after a group's id (`dhl.png`, `toll-priority.png` …, cut from the logo sheet by `python -m engine.courier.logo_sheet SHEET.png`) is that group's logo; drop a PNG on a group's card to use another (saved there too, named by its content), or remove it. A service always shows its group's logo: move it to another group and it takes that one's; on its own it has none until one is dropped. A logo file no group uses any more is deleted, and Back up & move carries only the logos in use, each once. Back up & move exports and imports the list with every logo in use.

### 8. 🗂️ Project Dashboard & File Management
*   **Home:** the tools are square tiles in a grid (1–4), above Recent Projects. The nav's Home link goes to the very top; Dashboard stops with "Recent Projects" just below the bar.
*   **Colour by feature:** each project card's left edge and tag take the colour of the tool it was made with, as on its Home tile: blue 📊 Packing Sheets, orange 🖨️ Labels Shuffled, purple 🏷️ Generate Labels, green 🚚 Courier Import. A project that used two (Packing Sheets, then the Label Shuffler) shows both tags, and its band is split equally between the two colours.
*   **Navigation:** Home, Dashboard, Address Book, Packing Specs and Logs are on every page; a tool's own link (📦 Generate Labels, 🚚 Courier Import, 🧵 Stitch Labels …) shows only on that tool's pages.
*   **Persistent Sessions:** Jobs are organized into dedicated, timestamped project folders (e.g., `ProjectName_Job-J476523_260803_1430`). The dashboard shows each project's job number itself (J476523, never J476523-01 or -001), read from the spreadsheet by Packing Sheets; a project made on the Label Shuffler asks for its job number when it's created.
*   **Native Integration:** Open generated Excel, PDF or CSV files directly in their native Windows applications from the browser.
*   **Courier Projects:** Projects with a courier CSV list it in its own group and show a **🧵 Stitch Labels** button in place of "Create Sub-Group" (Courier Import projects show a 🚚 Courier Import tag instead: they have no labels to stitch).
*   **Packing Sheets projects:** 🏷️ **Generate Labels** makes the horizontal labels from the project's Final file and its Signature Links file (with Stage files from Sub-Group, a short list asks which Final file) and saves them **in that project**: no new project to name, the packing sheets files stay as they are, and the card then has Stitch Labels too. Changed the Final file with Open Excel on the page? That copy is kept in the project as `Used for labels - <Final file> - <time>.xlsx`, so the project shows what the labels came from. Each run's files get their own names (never over an earlier run's) and each run is stitched on its own. If Generate fails, only that run's files are taken back; the project stays. 🖨️ **Label Shuffler** opens the shuffler with the project chosen, so its Signature Links file is used. The Generate Labels page (Horizontal) offers the same: **Or use a Packing Sheets project**.
*   **What each project was made with:** every tool notes itself in the project's `project_record.json` (Packing Sheets, Sub-Group, Label Shuffler, Generate Labels, Courier Import, Stitch Labels, the other courier CSV), with when and the files it made. The card's colours and buttons come from it; a project from before is read from its files.
*   **The other courier CSV:** Generate Labels and Courier Import keep what both courier CSVs are made from (`<job> - <project>.courier.json`). A project with only one of them gets a 🚚 **Create OpenFreight CSV** / **Create Open360 CSV** button: made in that project in a moment (same rows, Item References, service codes and weights), listed in the label map for Stitch Labels, and the dashboard opens at the project's courier CSVs with the new file marked. It never writes over a CSV already there. If the project's courier CSV was changed after Generate (edited in Excel, or attached on the Stitch page), a warning on the card says the new CSV won't have those changes: **Make it anyway** or **Cancel**. A CSV saved by Excel is still recognised.
*   **Auto-Cleanup:** A built-in "Zombie Sweeper" automatically clears out empty directories and deletes projects older than 7 days to preserve disk space.
*   **No Leftover Uploads:** Leaving a page after scanning a file but before generating deletes that upload (closing it in Excel first if it's open). Anything missed is swept up the next time the app starts, once it's a day old.

---

## 🤖 Working on it with Claude Code
*   `CLAUDE.md` describes the project; `.claude/settings.json` offers the plugins Claude Code Setup, Frontend Design, Security Guidance and Anthropic's Agent Skills when the folder is opened, and runs `.claude/hooks/after_edit.py` (lint + tests) after each edit.
*   `.claude/skills/distribution-files/` explains the distribution file layouts to Claude.
*   Tests: `pip install -r requirements-dev.txt`, then `python -m pytest -q` (no Excel needed).

## 🛠️ Technology Stack

*   **Backend:** Python 3, Flask, Werkzeug
*   **Data Processing:** Pandas, OpenPyxl
*   **Excel Automation:** xlwings (Runs Excel invisibly in the background for advanced formatting)
*   **PDF:** PyMuPDF (reading and re-ordering label PDFs, drawing packing labels)
*   **Address Book:** SQLite with FTS5 full-text search (built into Python, no server)
*   **Frontend:** HTML5, CSS3, Vanilla JavaScript, Jinja2 Templating

---

## 🚀 Workflow Overview

```mermaid
flowchart TD
    A[📊 Create Packing Sheets] --> B[Upload Distribution Excel<br/>drag & drop or browse]
    B --> C[Map Coordinates<br/>Start Cell · Job ID · Store Col]
    C --> D[Matrix Engine<br/>Master Packing Sheet + Metadata]
    D --> E{Need a finer<br/>breakdown?}
    E -- Yes --> F[✂️ Create Sub-Group<br/>pick baseline Stage + item ranges]
    F -- invalid item # / typo --> F2[❌ Aborts with error shown on screen]
    F -- valid --> D
    E -- No --> G[🖨️ Label Shuffler<br/>upload raw PDF labels]
    G --> H[Auto-sorted by Signature Code<br/>+ optional dividers]
    H --> I[📥 Download from Dashboard]

    P[🏷️ Generate Labels] --> Q[Upload packing-spec Excel<br/>choose tabs + header row]
    Q --> R{Checks pass?}
    R -- errors --> R2[❌ Row/column list shown<br/>fix the Excel, update previews]
    R2 --> Q
    R -- yes --> S[Arrange cell layout<br/>review consignments, pick service codes]
    S --> T[Label PDF + Courier CSV<br/>+ label map]
    T --> I
```

---


## ⚠️ Important System Requirements & Best Practices

* **Microsoft Excel:** Local installation of Microsoft Excel is strictly required because `xlwings` uses Excel's native engine to render complex grid modifications.
* **Local Directory:** Run this application strictly from a local directory (e.g., `C:\Warehouse_app`). **Do not run inside cloud-synced folders** (OneDrive, SharePoint, Dropbox), as cloud engines lock newly created Excel files and crash cleanup routines.
* **Data Hygiene:** The application is built to automatically detect true sheet boundaries. However, keeping input files trimmed of unused rows/columns is recommended for maximum processing speed.
* **Save before generating:** When you click Generate (on any tool) or Recheck, the app closes every copy of that spreadsheet open in Excel — in any Excel window, including Protected View — **without saving**, so it always works from the saved file. Make sure you've saved your changes first.
* **Save before leaving:** The same applies when you leave a page without generating — the upload is closed in Excel without saving and deleted. Fix the file, save it, then scan it again.
* **Generate Labels spreadsheets (vertical):** **Packing Spec**, **Job Number** and **Install** columns are required. Merge the Packing Spec cells across all rows that go in the same box — that merge is what defines a box. Every row needs a Job Number. Install is `Y` for a box going to an installer; `N` or blank means it goes to the store.

---



## 🚀 Installation & Setup

### Using VSCode

### 1. Clone the Repository
```bash
git clone https://github.com/nesubat/Warehouse_app.git
cd Warehouse_app 
```
### 2. Create and activate a virtual environment
```bash
python -m venv venv 
venv\Scripts\activate
```
### 3. Install dependencies
```bash
pip install -r requirements.txt
```
> Note: the PDF library is installed as `pymupdf`, not `fitz` — `fitz` on PyPI is an unrelated placeholder package. The code imports it as `import pymupdf as fitz` (`fitz` is just PyMuPDF's legacy import alias), so it still reads `fitz.` everywhere even though the installed package is `pymupdf`.

No secret key is needed. An optional `.env` file in the app folder (next to the .exe in a built copy) holds this computer's settings, one `KEY=value` per line; it stays out of git:
```
WAREHOUSE_HELP_URL=https://your-help-page
```
`WAREHOUSE_HELP_URL` adds a round **?** Help icon at the far right of the nav bar, opening in a new tab. Only an `http://` or `https://` address is used; without one (or with anything else) there's no Help link. Restart the app after changing `.env`. An address written without `https://` (`www.example.com/help`) gets it. At start the app says whether the Help link is on and, if not, why (in its terminal and on the Logs page): restart it after changing `.env`.
### 4. Run application
```bash
python app.py 
```
The app will be available in your browser at http://127.0.0.1:5001

On start-up the app stops anything already using port 5001 (for example a copy of the app left running in another terminal), so you never get an "address already in use" error.

### Start by itself at Windows logon (auto-start, with updates)
`autostart.py` sets up a Windows scheduled task: every time you log in, the app updates itself from GitHub's `main` branch, installs its requirements when they changed, and starts in the background (no console window). If it stops, it's back within a minute.

```
venv\Scripts\python autostart.py install     set it up, update and start now
venv\Scripts\python autostart.py status      on? running? which version of the code?
venv\Scripts\python autostart.py update      just update (git pull of main + requirements)
venv\Scripts\python autostart.py restart     stop, update, start again
venv\Scripts\python autostart.py stop        stop and pause auto-start
venv\Scripts\python autostart.py uninstall   remove it
```

- **The update is careful:** it only pulls when this copy is on `main` with no changes of its own, and only as a fast-forward, so a copy someone is working on (another branch, unsaved changes, local commits) is left exactly as it is, and `logs\server.log` says why. Offline, or pip failing: the app starts with what it has.
- The app's output goes to `logs\server.log`; what it does is on the Logs page as before.
- It needs `git` on the PATH and the `venv` set up as above. It starts at logon (Excel needs a logged-in desktop), not at boot.
- Anyone who can push to `main` changes what this PC runs at its next start: merge to `main` only what's ready to use.

### Create an .exe file
```bash
pip install pyinstaller
pyinstaller --onefile --name "WarehouseApp" app.py
```

### Logs

Each step of Packing Sheets, Sub-Group, the Label Shuffler, Generate Labels, Courier Import, the address book, Packing Specs and Stitch Labels is logged with counts and timings: INFO lines in the terminal, and everything (each courier label page, each address-book fill) in `logs/warehouse.log`, with full tracebacks for failures. Set `WAREHOUSE_LOG_LEVEL=DEBUG` for the detail in the terminal too. `data/` and `logs/` stay out of git.

**📜 Logs page** (in the nav on every page): the same log, read as runs, newest first and live. Each Generate, preview, stitch or address check is one entry with its result; open it for when and how it ran, every step (each problem with its Excel row and column), what the app was doing just before, and, when it failed, the error and where in the app it stopped (the full trace one click further). Filter by part of the app, day, "needs a look" / problems, or search.

**Progress while it works:** every loading overlay (Generate Labels, Courier Import, Packing Sheets, Sub-Group, Label Shuffler, Stitch Labels and its matching page's Finalise, the dashboard's buttons) shows a progress bar, the step it's on, the time so far and every line the run writes: labels counted as they're drawn, Packing Sheets by tab, Sub-Group by tab, the Shuffler by page of each PDF, Stitch by courier page read and by courier label rendered. If Generate stops on a check (a problem in the file, a service code), the page says so and what to fix. **When a task behind the overlay fails for any other reason** (Generate, Courier Import, Packing Sheets, Sub-Group, the Label Shuffler, Stitch and its Finalise), the browser goes to the Logs page with that run opened and marked: the error, where in the app it stopped, what it did just before, and **← Back to the page** to try again. Coming back to a page with the browser's Back button clears its loading screen, and a pop-up whose form starts a task closes when it's sent.

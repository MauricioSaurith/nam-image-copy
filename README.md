# NAM Image & Copy Report

Crosses SSR (PIM), Cataligent and Inventory by Article ID and gives each article one **Action Needed**.

## Open it
Double-click `Open NAM Report.command` in the project folder. It serves this folder on `http://localhost:8766`, always the same address, so the browser finds the stored report again.

## Data and privacy
- Files are read in the browser and never sent to a server.
- The crossed data is kept in this browser's local storage (IndexedDB) for `localhost:8766`.
- Remove it with **⋯ → Delete all data stored in this browser**.

## Daily use
1. **Upload files**: select the three `.xlsx` files. They are identified by their columns, so file names and column order do not matter. If a required column is missing, the app names the file and column and processes nothing.
2. **Reopening without uploading**: every date rule is recalculated with today's system date. This covers Days to Launch, Overdue, Risk Due Date and Launch Imminent. The header shows the *Report date* (today) and *Data loaded* (when the files were uploaded).
3. **Launch Date Changed**: each upload is compared with the previous one. The Old → New detail is in the tooltip and in the *Launch Date Change Detail* column.
4. **Report tab**:
   - Filters for Month, Year, Campaign, Sport, Label, Action Needed, Image Status, Copy Status and Production Location, plus a ▾ filter on every column.
   - Quick action presets.
   - Search box.
   - Launch Imminent threshold (default 10 days).
5. **Selection**:
   - Row checkboxes and **Select all filtered**, which covers every filtered row, not only the visible ones.
   - **Copy IDs** copies one ID per line with no header.
6. **Download Excel**: choose filtered rows or all rows. The file has three sheets:
   - **Report**: colored group header, frozen panes, autofilter, real dates and status colors.
   - **Info**: report date, files used, totals and counts by Action Needed.
   - **Rules**: the rules applied.
7. **Dashboard** and **Rules** tabs.

## Files
- `index.html`, `styles.css`, `app.js`: the interface.
- `engine.js`: all rules (sections 4–6) and the rules text used by the app and the Excel.
- `xlsx.js`: Excel reader and writer, no libraries.
- `adidas-logo.png`: copied from the project logo, padding cropped.

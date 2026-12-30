<!--
HOW TO ADD A NEW UPDATE ON GITHUB:
1. Click the pencil (Edit) icon in the top-right on GitHub.
2. Add a new section right below this comment using:
     ## Month Day, Year — Short Title
     ### Tool Name
     - What changed in plain English
3. Click "Commit changes" — the Changelog page updates automatically!
-->

## December 30, 2026 — Major Site & Tool Upgrades

### General / Site-Wide
- Moved all Word, Excel, and PDF templates directly into the site instead of pulling live from Google Docs (faster generation and fewer network/permission errors).
- Added drag-and-drop file uploads, consistent Reset/Clear buttons, and progress bars across tools.
- Cleaned up the Home page layout with even card heights, fixed icon spacing, and a dedicated **Billing Tools** section.

### Parent Child Reference Tool
- Automatically cleans dashes, spaces, and capitalization when pasting part numbers (also supports comma/tab-separated pastes).
- Much faster lookups on large part lists.
- Added a **Copy Results** button so you can copy/paste straight into Excel without downloading—while keeping leading zeros intact (e.g. `02004217`) and carrying over row highlights.
- Added live result counts and a color legend (yellow = multiple child options, blue = Gibco alternate).
- Improved Excel export formatting: clean column headers, auto-sized widths, and cells with no match are left blank instead of filled with "No Child".

### Signage Tool
- Added two new templates: **Safety with email** and **Safety no email**.
- Added an instant **live sign preview** that updates as you select a template, enter Customer/Stockroom/Email, and upload QR codes.
- Selecting a "no email" template automatically greys out the **Shared Email** field (and warns if a "with email" template is left blank).
- Duplicate stockroom names now auto-number cleanly in the ZIP instead of overwriting each other (e.g. `Main Hub.docx`, `Main Hub (2).docx`).
- Added live **QR Preview** thumbnails, a **Swap QR 1 & QR 2** button, and drag-and-drop upload (accepts PNG, JPG, or WebP).

### BIN Tool
- Fixed unused label slots on the 24-label sheet—empty spots are now completely blank instead of printing leftover *Unity Lab Services* logos.
- Added **Skip First N Labels on Page 1** so partial label sheets can be reused easily.
- Added optional custom output filename and an **auto-shrink font** toggle so longer BIN names fit cleanly on one label.
- Added live BIN/page/blank-slot counts, duplicate detection with a **Remove Duplicates** button, and fixed multi-page table alignment.

### Aisle Sign Tool
- Added a live **17-line counter** with an overflow warning so signs don't spill onto page 2.
- Added a **Duplicate** button on each sign card (and new signs remember your last-selected template).
- Added an **Output Format** choice: individual `.docx` files in a ZIP, or a single combined multi-page Word document per template style for faster printing.

### Site Document Tool
- Fixed the **Reset** button blanking out the template dropdown.
- Unified naming to *Site Document Tool* and added Enter-key download.

### Company Creation Request
- Pre-filled **Country** with `US` (can still be typed over for international sites).
- Added a **Paste Admins List** helper to bulk-add internal admins directly from Outlook or Excel.
- Added a one-click **Copy Email** button for `InventoryManager.Support@thermofisher.com`, email validation warnings, and a **Reset** button.
- Fixed an Excel repair warning that occurred when 0 admins were entered.

### ULSIM Sign-In QR Tool
- Masked the password field by default with a **Show/Hide** toggle and added a warning for accidental leading/trailing spaces.
- Added an option to include the username underneath the QR code.
- Added a white quiet-zone border around downloaded QR codes so scanners read them cleanly on any background or printed material.
- Added **Copy Image** and **Print** buttons.

### Billing Tools (RGN, CRL, ABB)
- Added an instant on-page **Billing Summary Preview** table when you upload an Excel report so you can verify invoices, subtotals, grand totals, and skipped rows before downloading.
- Fixed invoice pairing and calculation bugs (no longer relies on splitting filenames, consistent row filtering between cover pages and detail PDFs, and fixed hardcoded column lookups).
- Added calendar date pickers with selectable date format (`MM/DD/YYYY` or `YYYY-MM-DD`), consistent progress bars and **Clear** buttons, and a **Flatten cover page form fields** option so totals display and print cleanly in all PDF viewers.

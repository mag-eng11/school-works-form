# Data Plan

## Context provenance
- `هاذي مهمه جديدة ابيك تحول هاذا الشيت الى فرونت ان احترافي وترفعه على رابط مستقل وتعطيني الراب` (verbatim user request; the sheet becomes a standalone professional Arabic front-end)
- Parent handoff: file `workspace/user/files/upload-ed281729.xlsx` inspected by parent; required: school data, tolerant instant search across contractual + additional items showing category/unit/price, add/remove items, edit quantity, attach photos per item with preview, save/restore the form, tidy export/print. Do not invent items or prices; copy them from the file as-is.
- User context (standing): Arabic (Saudi dialect) UI; works on photographic technical school reports, so per-item photos and a print-ready form matter.

## Tested sources
### User spreadsheet `workspace/user/files/upload-ed281729.xlsx`
**Used by**: build-time catalog extraction into a typed catalog module (49 contractual + 35 additional items, verbatim descriptions/units/prices); no runtime fetch.
**Test command**: `python3` with openpyxl 3.1.2, `load_workbook(..., data_only=True)`, dumping each sheet's non-empty cells, counts, defined names and data validations.
**Sample output**:
- Sheets: `نموذج العمل`, `البنود التعاقدية `, `البنود الاضافيه`.
- `نموذج العمل`: title نموذج أعمال المدرسة; fields اسم المدرسة / الرقم الوزاري / الزون / الحي; general search box (اكتب البند هنا - بحث عام) with إضافة بند; table columns البند، تصنيف الأعمال، الوحدة، الكمية، الصور; rows A7:A56 (50 rows); category/unit auto-filled by INDEX/MATCH from the chosen item; search list `ItemList` = contractual descriptions C3:C51 only in the original sheet.
- `البنود التعاقدية`: header #, التصنيف، وصف البند، الوحدة، الكمية، السعر الافرادي; 49 items — الاعمال المدنيه 37, اعمال كهرباء 7, اعمال ميكانيكا 5; every item has unit + unit price (e.g. #1 بلاط الموقع العام, ²م, 170; #2 دهانات واجهات, ²م, 40).
- `البنود الاضافيه`: title الاعمال الاضافية - IFM; header م، وصف البند، الوحدة، الكمية، السعر الافرادي; 35 rows incl. sub-items (1.1/1.2 توصيلة مياه 21000/26000 مقطوعيه; 28.1/28.2 إتلاف مواد سائلة/صلبة 170 لتر/كيلو جرام) and 3 unnumbered priced rows (مواسير UPVC, غرفة تفتيش, مانهول); 2 heading rows without unit/price (1 توصيل مبنى المدرسة بشبكة مياه الشرب; 28 التخلص واتلاف المواد الكيمائية) treated as non-selectable group headings in search results.
**Processing**: extract all rows verbatim (description text untouched, including long specs; only whitespace/newline cleanup for display), tag source (تعاقدي/إضافي IFM), keep sheet number as text (1.1, 28.2), unit and unit price as-is; additional items get category «أعمال إضافية IFM» from the sheet title since that sheet has no category column. Search normalizes Arabic (إ/أ/آ→ا, ة→ه, ى→ي, strip diacritics/tatweel) and matches all query tokens against description+category+number, ranked by earliest match. No currency symbol is added because the sheet states none.

## Long-term data behavior
- **Refresh policy**: none; catalog is fixed from the user's file. Saved forms are user records in ctx.db; photos in ctx.blobs (only blob keys in DB).
- **Growth**: user creates/saves multiple named forms (school fields + up to 50 item rows mirroring the sheet + photos per row); list, reopen, duplicate-free edit, delete with confirmation.
- **Ordering**: forms newest-updated first; item rows keep user order (move up/down optional if cheap), photos in upload order.
- **Time semantics**: created/updated instants rendered viewer-local; no event dates in the sheet, none invented.

## Rejected approaches
- **Tried**: mirroring the sheet exactly (search contractual only, no prices in form).
  **Why rejected**: parent handoff explicitly requires searching both catalogs and showing category/unit/price; line totals + grand total follow from quantity × unit price already in the file.
- **Tried**: window.print() button.
  **Why rejected**: does not work inside the sandboxed iframe; instead a clean print view (print CSS) plus CSV export (Excel-openable, UTF-8 BOM) for download.

## School suggestions (added 2026-12-30)
- User request: typing the school name shows matching suggestions immediately; pressing a school auto-fills الرقم الوزاري والزون والحي (example: «الثانويه التاسعه عشر» → «الثانوية التاسعة عشر - مسارات»).
- Source `workspace/user/files/upload-2476dd70.xlsx`: sheet «جدة» 1,157 school rows (min.no / school name / zone such as G3, G2A; the sheet has 1,158 non-empty rows including its header) + sheet «الثغر» 5 schools with detailed zones (G2- الصفا والسلامة, G3- الجوهرة والفضيلة) = 1,162 schools embedded in `client/src/schools.ts`. Only name/ministry number/zone were taken; other columns in the file were not embedded.
- District (الحي) is absent from that file, so it is joined by ministry number from «دليل مدارس جدة» `workspace/user/files/upload-b24eb140.xlsx` (sheet «جميع المدارس مرتبة», 1,397 schools): 1,132 of 1,162 matched, 30 stay blank for manual entry, never invented. Verified joins: M3934426 الثانوية التاسعة عشر - مسارات → G3, حي الثغر; مجمع الثغر الثانوي M532541 → G2- الصفا والسلامة, حي الخالدية.
- Search is tolerant (hamza/taa-marbuta/alef-maqsura folding, Arabic-Indic digits, punctuation, any word order, trailing-ه variants), ranked exact-phrase first; fields stay manually editable after auto-fill and unknown school names can still be typed freely.

## Formatted Excel export + data layer (2026-12-30)
- User: the Excel download looked unformatted/ugly (it was CSV) and asked to fix it and connect form saving to a database or prepare it for connection.
- Export is now a real formatted `.xlsx` generated in `client/src/exportExcel.ts` (hand-written OOXML, no new package — exceljs/xlsx-js-style installs conflicted with pinned tree): RTL, title + school meta header, navy header row, alternating rows, borders, wrapped descriptions, numeric quantity/price/total with `#,##0.00`, live formulas per line (`IF(OR(...),"",G*H)`) and grand total (`SUM`), export date, A4 landscape fit-to-width print setup with repeating header row, freeze panes + filter, photo thumbnails embedded (≤3/row) plus a photo-count column. Verified by generating a 6-row file from real catalog items, inspecting with openpyxl (formulas/RTL/images/print setup) and rendering via LibreOffice to PDF/PNG.
- Saving was already connected to the Space database (`ctx.db`) + blob storage; it is now behind a `FormRepository` interface in `server/src/repository.ts` so an external database can replace the engine without UI/action changes. Env vars for that future implementation are documented in `README.md` / `.env.example` (no secrets in repo; `.gitignore` added). Verified save→get→list→delete through the actions in the sandbox.

## Audit fixes (2026-12-30, second round)
- Independent 4-agent audit + chief re-audit against the original sheet: catalog data/prices/units match 84/84 (contract 480,535; additional priced 472,860; 2 headings unpriced). No description/price/unit was changed.
- Fixes: strict parseQty («1,000»=1000, «12abc» rejected, decimals/Arabic digits kept); export validates quantities like save; server rejects rows drifting from the catalog (catalog moved to `server/src/catalog.ts`, single source for client+server); Excel embeds ALL photos as TwoCellAnchor (Move and Size with Cells), aspect-preserved/centered, row grows, corrupted photo warns; export layout per spec (5 sheets نموذج العمل/قاعدة البنود/البنود الاضافيه/تسعيرة الشركة/طريقة الاستخدام, columns A–I with I hidden, header row 6, data from 7, school A3/B3:C3/D3:E3/F3:H3, total formula G5, RTL, A3 landscape, repeating header, 2-decimal prices, ministry number as text); replace item inside its row keeping position/quantity/photos; row cap 50→200; search «م²» finds «²م» and exact item number ranks first; add-quantity resets after adding; deleting a saved photo needs confirmation.
- BLOCKED (documented in the export's «طريقة الاستخدام» and in `workspace/your_files/BOQ-Audit-Report.xlsx`): `School-Photos.xlsx` was never attached, and the «شركة مجموعة المجال العربي 567,432» pricing does not exist in the source sheet — not invented. No final approval claimed while BLOCKED.
- Re-tested: all 84 items searched/added/calculated programmatically; 84-item export sample generated and inspected with openpyxl (sheets, positions, formulas, G5, A3, 6 TwoCellAnchor photos incl. 5 on one row) and rendered via LibreOffice; server save/tamper-reject/replace verified through the actions in the sandbox.

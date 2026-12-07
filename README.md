# ZSD_MASS_SO_UPLOAD – Mass spare-parts sales order upload

> Μαζική δημιουργία παραγγελίας πώλησης ανταλλακτικών (όπως VA01) από αρχείο Excel: στήλη A κωδικός υλικού, στήλη B ποσότητα. Τα στοιχεία επικεφαλίδας δίνονται στην οθόνη επιλογών.

## Overview

`ZSD_MASS_SO_UPLOAD` creates **one sales order per run** from an Excel file. Header data (order type, sales area, sold-to party, etc.) is entered on the selection screen. Items come from the Excel file:

| Column | Content |
|---|---|
| A | Material number |
| B | Quantity |

The program validates every line before calling the BAPI. If any line has an error, **no order is created**: the user fixes the file and runs again, so you never end up with half an order. A test-run flag (on by default) runs the BAPI in simulation mode without saving.

Results are shown in an ALV with one row per Excel line: traffic-light status, Excel row number, material, description, quantity, sales unit, item number, sales document and message.

## Contents

| Object | Type | Description |
|---|---|---|
| `ZSD_MASS_SO_UPLOAD` | Program (PROG) | Excel upload, validation, BAPI call, ALV log |

## Selection screen

| Parameter | Label | Mandatory | Notes |
|---|---|---|---|
| `P_FILE` | Excel file | ✔ | F4 opens a file dialog |
| `CB_HEAD` | First row is header | | Default on |
| `P_AUART` | Sales Doc. Type | ✔ | |
| `P_VKORG` | Sales Organization | ✔ | |
| `P_VTWEG` | Distribution Channel | ✔ | |
| `P_SPART` | Division | ✔ | |
| `P_KUNNR` | Sold-To Party | ✔ | Checked against KNVV for the sales area |
| `P_KUNWE` | Ship-To Party | | Empty → determined from the sold-to party |
| `P_WERKS` | Deliver.Plant | | Empty → determined by SAP (customer-material info, KNVV-VWERK, MVKE-DWERK) |
| `P_BSTKD` | PO Number | | Customer reference |
| `P_VDATU` | Req. deliv.date | ✔ | Default today; sent to header and schedule lines |
| `P_ZTERM` | Payment terms | | Sent only if filled; otherwise taken from the customer |
| `P_AUGRU` | Order reason | | Default `S01` (01 Stock Order) |
| `CB_TEST` | Test run | | Default on – BAPI `TESTRUN = 'X'`, nothing is saved |

## Flow

1. **`read_excel`** – reads columns A–B with `ALSM_EXCEL_TO_INTERNAL_TABLE` and groups cells into one line per Excel row (keeps the real Excel row number).
2. **`convert_lines`** – material: trim, upper case, `CONVERSION_EXIT_MATN1_INPUT`; quantity: Greek format support (`1.250,5`), must be > 0.
3. **`check_materials`** – checks in MARA (exists, not flagged for deletion), MVKE (sales view for the sales org/channel), MARC (only if a plant was entered); reads MAKT description and sales unit.
4. **`build_order_items`** – items 10, 20, 30… Duplicate materials are merged into one item and the duplicate line is marked yellow.
5. **`create_sales_order`** – stops if any line has an error; builds header, partners (AG, optional WE), items and schedule lines and calls `BAPI_SALESORDER_CREATEFROMDAT2`. Quantity goes to the schedule line (`REQ_QTY`), not the item.
6. **`map_bapi_errors`** – hides the generic messages (V4 219 "not saved", V4 248 "Error in SALES_ITEM_IN") and shows the real cause on the matching line, or on all lines when it has no item reference.
7. Commit (`BAPI_TRANSACTION_COMMIT`, `WAIT = 'X'`) or rollback, then **`display_alv`** (`CL_SALV_TABLE`).

## Usage

1. Prepare an Excel file: column A material, column B quantity (row 1 may contain headers).
2. Run `ZSD_MASS_SO_UPLOAD`, fill in the header data and keep **Test run** checked.
3. Check the ALV. Fix any red lines in the Excel file.
4. Uncheck **Test run** and execute again → the order number appears in the ALV and status bar.

## Text symbols

All texts are written in the code as `'text'(nnn)`, so the program works without maintaining text elements in SE38. Selection texts are set at `INITIALIZATION` via `%_<PARAM>_%_APP_%-TEXT`. To create the text pool, use SE38 → Text elements → *Compare*.

| No. | Text |
|---|---|
| 001 | No lines found in the Excel file |
| 002 | Error reading the Excel file |
| 003 | Customer is not defined in this sales area |
| 004 | Material number is empty |
| 005 | Invalid material number: |
| 006 | Invalid quantity |
| 007 | Quantity must be greater than 0 |
| 008 | Material does not exist |
| 009 | Material is flagged for deletion |
| 010 | Material has no sales view for this sales org/channel |
| 011 | Material does not exist in the delivering plant |
| 012 | Duplicate material - quantity added to item |
| 013 | The file contains errors - sales order not created |
| 014 | Test run completed without errors |
| 015 | Sales order created: |
| 016 | Sales order not created |
| 017 | Status |
| 018 | Excel row |
| 019 | Message |

## Dependencies

- Standard only: `BAPI_SALESORDER_CREATEFROMDAT2`, `BAPI_TRANSACTION_COMMIT/ROLLBACK`, `ALSM_EXCEL_TO_INTERNAL_TABLE`, `CONVERSION_EXIT_MATN1_INPUT`, `CL_SALV_TABLE`, `CL_GUI_FRONTEND_SERVICES`
- Tables read: KNVV, MARA, MVKE, MARC, MAKT
- No Z-objects, no custom DDIC

## Setup

- No SM59 / STRUST / customizing needed.
- Create a transaction code (SE93) if users should run it without SE38.
- The user needs the normal sales order authorizations (the BAPI performs the standard VA01 checks).

## Notes / limitations

- One sales order per run; all items share the same delivering plant (if entered) and requested delivery date.
- `ALSM_EXCEL_TO_INTERNAL_TABLE` uses OLE: **foreground only**, Excel must be installed on the user's PC, max 50 characters per cell.
- Quantities: a comma is treated as the decimal separator (`1.250,5` → 1250.5). A dot without a comma is also treated as decimal (`1.250` → 1.25).
- **Material listing**: if listing/exclusion is active for the order type, materials not listed for the customer (VB01) are rejected by SAP with "Material … is not listed". This is a master-data issue, not a program error.
- Sales unit shown in the ALV is informational (MVKE-VRKME or MARA-MEINS); the BAPI uses the material's default sales unit.

## Known issues / To improve

- [ ] Program is still in package `$TMP` – move to a transportable Z package before go-live.
- [ ] Ambiguous quantity format `1.250` (thousands vs decimal) – consider integer-only quantities or a format check.
- [ ] No upload of a unit of measure; Excel quantities are always in the default sales unit.
- [ ] Ship-To Party (`P_KUNWE`) is not pre-validated; errors surface only from the BAPI.
- [ ] Material listing is not pre-checked; the BAPI rejects unlisted materials (by design – depends on customizing).
- [ ] Program title in SE38 is generic ("Πρόγραμμα") – set a meaningful title.

## Compatibility

SAP ECC 6.0 EHP7, SAP_BASIS 7.40 (SP17). Uses 7.40 syntax (inline declarations, `@` host variables); no 7.50+ features.

## Author

Dimitris Kyriakou – SAP ABAP Developer

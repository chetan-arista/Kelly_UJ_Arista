# Kelly: EDI label builder (Chrome extension)

Turns a **Pick Ticket Inquiry** and an **Export by UPC** report into the
**EDI Ticket and Label Template** (`UPC REQ <PO> <M.D.YYYY>.xlsx`). It runs entirely offline,
has no dependencies, and needs only the `storage` permission.

## Install
1. Open `chrome://extensions` (or `edge://extensions`) and turn on **Developer mode**.
2. Click **Load unpacked** and select this `kelly` folder (or the unzipped `Kelly-v<version>.zip`).
3. Click the **K** icon in the toolbar. Kelly opens as a fixed popup under the icon. Pin it via the puzzle-piece menu so it's always visible.

## Use
1. Click either box and select **both reports at once** (Ctrl+click) in the file picker. Each file is recognised from its column headings, so the order doesn't matter.
   *Drag & drop:* the toolbar popup closes as soon as you click outside it (true for every Chrome extension), so files can't be dragged into it. Click **↗** to open Kelly in a full tab, where you can drag files in from File Explorer.
   *Closed by accident?* Loaded files and edits are kept for the browser session. Reopen the popup and carry on. **Start over** clears them, and nothing is kept after Chrome closes.
2. Review the header fields (all editable), the checks panel, and the preview.
   **Date** defaults to today. Click the field or the 📅 button to pick another date from the calendar, or use **Today** / **Tomorrow**. A "not today" tag shows when it's changed. The date goes into cell F2 and the file name.
3. Click **Download .xlsx** (or press Ctrl/Cmd+S). If any check is an error, the button asks for a second click before downloading.
   After the file is saved, the button shows **✓ Saved** and the whole panel clears for the next order. A green line confirms which file was saved. Sender details in Settings are kept. If the download is blocked (missing field, or an error waiting for the second click), nothing is cleared.

## Settings (⚙)
- **Default sender details:** Contact / Phone# / Email (cells F3–F5). These are your team's contacts and aren't in either report, so they're stored here and pre-filled on every template.

## Field mapping
| Output | Source |
|---|---|
| Company Name | Pick Ticket: Division Name |
| Trading Partner | Pick Ticket: Cust Name (trailing " -" removed) |
| PO# | Export by UPC: Customer PO |
| Date | Today (editable) |
| * STYLE | Export: Style |
| * COLOR | Export: Color (the code, e.g. TITLE — matches the reference template) |
| * SIZE | Export: Size |
| UPC NUMBER | Export: UPC Code, matched to Pick Ticket: UPC # |
| * QTY | Pick Ticket: PT Qty |
| * MSRP | Export: MSRP in the Customer's Currency |
| STYLE DESCRIPTION | Export: Style Description |
| Price After Savings, Savings %, *DEPT | Left empty, with formatting kept for manual entry |

Contact, Phone and Email are sender defaults. Set them in Settings; edits on the Review screen are remembered.

## Checks performed
- **One sheet per PO, or nothing.** If the Pick Ticket Inquiry has more than one PO, or its PO is not the Export by UPC's PO, Kelly stops. A red panel shows which POs each file contains and what to export instead, and no sheet is created.
- One label row per UPC on the pick ticket. If a UPC appears on several pick-ticket lines, the quantities are added together and a warning is shown.
- **Error** if a pick-ticket UPC is missing from Export by UPC (MSRP unknown).
- **Error** if the line quantities don't add up to the pick ticket's total row.
- **Error** if an MSRP or quantity is missing or not a number.
- **Warning** if style, size or color differ between the reports, or a UPC has an invalid check digit.
- **Note** listing order UPCs that were not picked (these are left out).
- Leading zeros in UPCs and POs are preserved, and UPCs are written as text.

## Template
`assets/template.xlsx` is the original template with its data removed. Row 8 is an empty
"prototype" row that sets the formatting of every data row. To change the format, edit
that file in Excel. Keep the header cells (B2–B5, F2–F5) and the column order A–J.

## Sharing with colleagues
`Kelly-v<version>.zip` (next to this folder) contains only the files the extension
needs. Unzip it and use **Load unpacked** on the unzipped folder, or upload the zip to the Chrome Web Store.

## Development
`node tests/run-tests.mjs` runs 26 tests: mapping on the sample reports, edge cases (duplicate UPCs,
lost leading zeros, PO/total mismatches, subtotals, CSV input, special characters, bad files)
and performance (a 5,000-line order end to end in about 1 s). It writes a sample output to `tests/out/`.

# Revolut Monthly Spending

A local Python app that turns a monthly Revolut Excel statement into a spending report. It adds purchases to a yearly Excel workbook and remembers vendor tags between imports.

## Run on Windows

From the project folder in PowerShell, use Python 3.11 or newer.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

Choose a statement and a report folder, then select **Review transactions**. Close the report in Excel before saving another import to it.

## Monthly workflow

1. Open the app and choose a Revolut `.xlsx` statement using the file picker.
2. A single processing window opens and stays open for the entire import. It shows one transaction at a time, with its date, original description, signed amount, and currency. It prefills saved tags for known vendors.
3. For an outgoing transaction, select or create one required main tag and any number of additional tags. For a new description, each selected tag has an unchecked **Remember for this description** checkbox. **Save and continue** queues the transaction with all selected tags and saves the checked tags as defaults for future matches. The first run starts with an empty tag list.
4. **Drop transaction** skips the current transaction and advances. **Split** starts a stash or adds the current transaction to an open stash. Incoming transactions offer **Drop transaction** and **Split**.
5. Finish or cancel any open split before committing the import. The app saves the selected rows and refreshes the spending charts.

## Revolut statement

The October 2026 sample has one worksheet named `in`. It includes `Type`, `Completed Date`, `Description`, `Amount`, `Currency`, and `State`, along with other account fields. The sample uses RON and contains card payments, top-ups, and transfers.

Use the sign of `Amount` regardless of transaction type or state. Negative amounts can be saved individually, dropped, or added to a split. Positive amounts appear in the queue so incoming money can be dropped or used in a split. Skip zero amounts. Use the completion date, falling back to the start date when it is blank. Account balances and separate fee fields are outside the report.

## Split transactions

1. Select **Split** to widen the processing window to the right and move the current transaction into the split stash. The next transaction appears in the main pane. Collapse the panel whenever you like, or continue processing to collapse it automatically.
2. Keep processing transactions while the stash remains open. A visible **Split stash** button shows the item count and reopens the right panel. **Add to split** moves the current transaction into the same stash and advances the queue. Ordinary saves and drops can continue between additions.
3. The panel lists each stashed transaction with its signed amount and shows the net amount. Use one currency per split. A removed item returns to the processing queue. Canceling the split returns all its items to the queue.
4. Choose one main tag and any additional tags for the split. Enter a description or keep the first stashed transaction's description. **Finish split** queues one Excel row with the date of the first remaining item and the combined amount. The tag choices apply to this row.

Calculate spending as the negative of the sum of the original signed amounts. For example, a payment of −120 RON and a reimbursement of +40 RON produce a single spending row for 80 RON. Fully reimbursed splits show zero. A net credit is saved as a negative spending amount and reduces the totals. The individual source rows stay linked to the combined row for duplicate detection.

## Yearly workbook

Create a workbook such as `spending-2026.xlsx` and add month sheets as needed, named `January` through `December`. Route each row by its report date, including when a statement spans months or years. Preserve existing month sheets and append new entries to the appropriate sheet.

| Column | Content |
| --- | --- |
| Date | Transaction date or the first remaining split item's date, stored as an Excel date |
| Description | Original Revolut description or the split description |
| Amount | Spending amount, net of incoming amounts for a split |
| Main Tag | One required spending category, such as Coffee, Food, Beer, or Transport |
| Additional Tags | Any extra tags, such as Takeaway or Work Lunch |
| Currency | Statement currency, such as RON |

Individual transactions each occupy their own row. Each finished split occupies one row. Additional tags help filter rows.

## Spending charts

Add two analysis sheets to each yearly workbook. The charts and totals use saved transaction rows and update after an import.

- **Monthly Spending** has a month selector and two bar charts. One shows spending by main tag and the other shows spending by additional tag. Each transaction contributes its full amount to its main tag and to each additional tag assigned to it. Label the additional-tag chart to explain that its bars can overlap in what they count.
- **Month Comparison** compares monthly spending totals and monthly spending by main tag across the year. Use one series for the overall total and a separate chart for the category breakdown so the total is counted once.

For workbooks with multiple currencies, use a currency selector on each analysis sheet so that each view displays amounts in a single currency.

## Vendor tags and repeat imports

- Match vendor descriptions after trimming and collapsing whitespace and ignoring case. Keep the original description in the workbook.
- Remember the main and additional tags independently. If only additional tags are remembered, prefill those on the next match and require the user to choose a main tag. Split tags apply to the combined row only.
- Prefilled defaults start checked. Uncheck a tag to keep it on the current row and stop prefilling it for future matches.
- Use one extra sheet named `Vendor Tags` to store the tag list and each vendor's main and additional tag defaults. Both lists start empty. When creating a workbook for a new year, copy the sheet from the most recent earlier workbook in the same output folder if one exists.
- Every tag can have an optional user-selected color. Offer a clickable color picker when creating or editing a tag. Use the main tag's color on the transaction's **Main Tag** cell and show each additional tag's color on its chip in the app. Use assigned colors in the corresponding chart where Excel supports them.
- Provide a **Manage vendor tags** screen to update defaults for future imports. Existing transaction rows keep their assigned tags.
- Make repeat imports safe. Because the sample has no transaction ID, use a fingerprint built from the source transaction fields and count repeated occurrences within the statement so that two identical purchases in one export both count. Identical purchases in separate, partially overlapping statements may be ambiguous.
- Validate statement headers and required fields before writing. Show the row number and field when an eligible transaction cannot be read.

## Desktop interface

Use a minimalist desktop layout with a statement picker, import progress, and a short completion summary. The processing window keeps transaction details and tag controls visible together. Show the main tag as a single selection and additional tags as removable chips. Disable **Save and continue** and **Finish split** until the corresponding main tag is selected. Use visible focus indicators and keep keyboard focus inside the processing window while it is open.

Every action has a clickable control. Existing tags can be picked with the mouse. Creating a tag requires typing its name, and its creation and selection controls are clickable.

| Shortcut | Action |
| --- | --- |
| Ctrl+O | Open the statement picker |
| Tab / Shift+Tab | Move between controls |
| Up / Down | Move through tag suggestions |
| Enter | Select the highlighted suggestion or activate the focused button |
| Ctrl+Enter | Save and continue, finish the split when focused in its panel, or finish the import |
| Ctrl+Shift+D | Drop the current transaction and continue |
| Ctrl+Shift+S | Start a split or add the current transaction to it |
| Ctrl+Shift+V | Expand or collapse the split stash |
| Esc | Close the suggestion list, or open the cancel confirmation when the list is closed |

Confirm cancellation before discarding the current import's unsaved transactions, split stash, and tag changes.

## Implementation scope

Use a local Python desktop app and `openpyxl` for Excel. The yearly workbook stores the spending report and the vendor tagging data. The source statement stays intact.

The first version is ready when the October sample can be processed in one continuous window, saved vendor tags are prefilled, and individual saves each create one row. An outgoing payment and an incoming reimbursement can be added to the same split while processing other transactions, and finishing the split creates one tagged row for the net amount. Dropped rows are absent from the workbook and charts. Reimporting the same statement adds zero copies of saved rows, including split components. Importing another month creates its own sheet, reuses the saved tags, and updates the comparison. Changing the month selector updates both monthly charts. The processing window and split panel support both clickable controls and keyboard navigation.

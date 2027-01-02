# PlanMyTax Bank Import
Download the tool from
https://www.planmytax.com/doku.php/winsoft

**Bank statement → Tally vouchers.** PlanMyTax Bank Import is a Windows utility that turns the rows of a bank statement (pasted from Excel, or opened from an Excel / text file) into **Receipt**, **Payment** and **Contra** vouchers for **Tally**. You can either save the vouchers as a Tally **XML** file, or **push them straight into the open Tally company** over Tally's HTTP port.

Version: *Alpha 1.0* &nbsp;|&nbsp; Platform: **Windows**

---

## Table of contents

1. [Features at a glance](#1-features-at-a-glance)
2. [Requirements and installation](#2-requirements-and-installation)
3. [Validity of this version](#3-validity-of-this-version)
4. [A quick start in 10 steps](#4-a-quick-start-in-10-steps)
5. [The main window](#5-the-main-window)
6. [The grid and its columns](#6-the-grid-and-its-columns)
7. [Working in the grid (keyboard and mouse)](#7-working-in-the-grid-keyboard-and-mouse)
8. [Opening, closing and running balance](#8-opening-closing-and-running-balance)
9. [Opening, saving and templates](#9-opening-saving-and-templates)
10. [Magic Fill and Magic Fill Rules](#10-magic-fill-and-magic-fill-rules)
11. [Fill Suspense](#11-fill-suspense)
12. [Bill allocation](#12-bill-allocation)
13. [Connecting to Tally and fetching ledgers](#13-connecting-to-tally-and-fetching-ledgers)
14. [Generate XML](#14-generate-xml)
15. [Push to Tally](#15-push-to-tally)
16. [Import Status](#16-import-status)
17. [How each voucher is built](#17-how-each-voucher-is-built)
18. [Settings file and log file](#18-settings-file-and-log-file)
19. [Troubleshooting](#19-troubleshooting)
20. [Support, donation and disclaimer](#20-support-donation-and-disclaimer)

---

## 1. Features at a glance

- Spreadsheet-style **grid**: type, paste from Excel (cells, rows or columns), undo / redo, fill down / right, insert / delete rows, range selection.
- **Dual** view (separate *Withdrawal* and *Deposit* columns) or **Single** view (*Amount* + *DR/CR*).
- **Magic Fill Rules**: fill the *Vch Type* and *Ledger Name* automatically from the narration or amount.
- **Fill Suspense**: put a suspense ledger in every row that still has no ledger.
- **Fetch Ledgers** from Tally: ledger names are suggested as you type, and ledgers that do not exist in Tally are shown in **red**.
- **Opening balance**, calculated **Closing balance**, and an optional **Running Balance** column.
- **Bill allocation** (Agst Ref / New Ref / On Account / Advance) for Receipt and Payment vouchers.
- **Confirmation dialog** before every XML / push, showing company, bank ledger, dates, voucher counts and the net effect.
- **Push to Tally** with a progress window and a Cancel button.
- Remembers companies, banks, rules, fetched ledgers, window positions and options in a single `BankImport.ini` file.
- Works with Tally 7.2 up to TallyPrime 9.0, on Windows 7 to Windows 11 (x64).
- Indian-style number grouping (`12,34,567.00`) in amounts and balances.
- No Excel installation is needed to open or save `.xlsx` files.

---

## 2. Requirements and installation

| Item | Requirement |
|---|---|
| Operating system | Windows 64-bit (x64) - see the compatibility list below |
| Tally | Any version in the compatibility list below (only needed for *Push to Tally*, *Fetch Ledgers* and *Import Status*) |
| Excel | **Not required** |

### Compatibility

**Tally**

| Product | Versions | Year |
|---|---|---|
| Tally 7.2 | 7.2 | 2005 |
| Tally 8.1 | 8.1 | 2006 |
| Tally 9.0 | 9.0 | 2006 |
| Tally.ERP 9 | All releases, versions 1.0 to 6.6.3 | 2009 to 2020 |
| TallyPrime | All releases, versions 1.0 to 7.2.1 | 2020 to 2026 |
| TallyPrime 9.0 | 9.0 | 2027 |

**Operating system (x64)**

| Windows | Year |
|---|---|
| Windows 7 | 2009 |
| Windows 8 | 2012 |
| Windows 10 | 2015 to 2022 |
| Windows 11 | 2021 to 2027 |

The program creates `BankImport.ini` (and, only if something goes wrong, `BankImport.log`) in the same folder, so use a folder where you can write files.

---

## 3. Validity of this version

This version of the program works **up to 31 December 2027**. After that date the program will not start; it shows a message asking you to download the updated program from GitHub and then exits. Please download the latest release from this repository: <https://github.com/ca-ravi-kiran/bank-import>.

---

## 4. A quick start in 10 steps

1. Start the program. Enter the **Company** name (as it appears in Tally) and the **Bank Name**, which is the **bank ledger name in Tally**. Click **Save Bank** to remember them.
2. Choose the view: **Dual Amount** (Withdrawal / Deposit) or **Single Amount** (Amount + DR/CR) with the **View** button.
3. Click **Template** to get an empty Excel file with the right column headings, paste your bank statement into it, and open it with **Open…** - or simply copy the rows from your statement and paste them into the grid with **Ctrl+V**.
4. Type the **Opening** balance if you want the closing balance to be calculated.
5. Click **Fetch Ledgers** (Tally must be running) so ledger names can be suggested and checked.
6. Set up **Magic Fill Rules** once (for example *Narration Contains "Charges" → Payment, Bank Charges*), then click **Magic Fill**.
7. Click **Fill Suspense** to give every remaining empty ledger a suspense ledger (for example `Suspense A/c`).
8. Review the grid. Ledgers shown in **red** do not exist in Tally.
9. Click **Generate XML** (save a file and import it in Tally) **or** **Push to Tally** (send directly).
10. After importing, use **Import Status** to see Tally's own result.

---

## 5. The main window

### Top row

| Control | Purpose |
|---|---|
| **Company** | The Tally company name. Drop-down of the companies you saved earlier; partial text is completed as you type. If left empty, Tally imports into whichever company is currently open. |
| **Bank Name »** | The bank ledger name **exactly as in Tally**. Drop-down of saved banks for the selected company. |
| **Save Bank** | Saves the company and bank name combination. |
| **Delete Bank** / **Delete Company** | Removes the saved bank / company from the program's list. |
| **View: Dual Amount / Single Amount** | Switches between the two amount layouts (see section 6). |
| **(^_^) CA Ravi Kiran** | Opens the *Contact* dialog (mobile number and social links). |

### Button row

| Button (shortcut) | What it does |
|---|---|
| **Open…** (Alt+O) | Opens an Excel file (`.xlsx`, `.xlsm`, `.xls`) into the grid. |
| **Save As…** (Alt+S) | Saves the grid as an `.xlsx` file (or a `.tsv` / `.txt` file if you type that extension). |
| **Template** (Alt+T) | Saves an empty Excel template with the headings of the current view. |
| **Import Status** (Alt+I) | Shows the result of the last import from Tally's import log. |
| **Disclaimer / Help / Donate** (Alt+E / Alt+H / Alt+D) | Information dialogs. |

The underlined letter on each button (and on the **Company**, **Bank Name** and **Bill Allocation** labels) is its Alt shortcut; the underlines are visible as soon as the program starts.

### Action row

| Button (shortcut) | What it does |
|---|---|
| **Push to Tally** (Alt+P) | Sends the vouchers straight to Tally. |
| **Generate XML** (Alt+G) | Creates a Tally XML file. |
| **Fetch Ledgers** (Alt+L) | Reads the ledger names from Tally. |
| **Magic Fill** (Alt+M) | Applies the Magic Fill Rules to empty cells. |
| **Magic Fill Rules** (Alt+R) | Opens the rules window. |
| **Fill Suspense** (Alt+F) | Fills every empty Ledger Name with a suspense ledger. |
| **Auto-fit** (Alt+A) | Fits every column width to its contents. |
| **Clear Data** (Alt+C) | Clears the grid, the Opening balance (and therefore the Closing balance). |

### Options on the right

| Option | Meaning |
|---|---|
| **Decimals** (0 or 2) | Number of decimals written to the XML and shown in balances. |
| **Port** | Tally's HTTP port (Tally's default is **9000**). |
| **Bill Allocation** | Shows / hides the bill columns (*Adj. Method*, *Bill No.*, *Bill Due Date*). |
| **Row Highlight** | Highlights the row of the active cell in light yellow. |
| **Running Balance** | Adds a calculated **Balance** column at the end of the grid. |
| **Opening / Closing** | Opening balance (type it) and Closing balance (calculated, read-only). |

### Status bar

A single line, left to right, separated by `|`: the latest message, the size of the selection, the **Sum** and **Count** of the selected numeric cells, then **Entries**, **Withdrawal**, **Deposit**, **Opening** and **Closing** totals.

The window position and size are remembered the next time you start the program.

---

## 6. The grid and its columns

Columns marked with `*` are mandatory. The first column (`#`, grey) shows the row number; clicking it selects the whole row, and clicking a column heading selects the whole column.

| Column | Meaning |
|---|---|
| **Date\*** | Transaction date, for example `31/03/2026`. Dates that cannot be read are reported with the cell reference. |
| **Narration 1**, **Narration 2** | Narration text. Both are joined to form the voucher narration. |
| **Withdrawal (DR)\*** | *Dual view only.* Money going out of the bank. |
| **Deposit (CR)\*** | *Dual view only.* Money coming into the bank. |
| **DR/CR** | *Single view only.* `DR` = withdrawal, `CR` = deposit. A pasted `Dr.` / `Cr.` is converted to `DR` / `CR`. |
| **Amount** | *Single view only.* The amount. |
| **Vch No.** | Voucher number (optional; leave empty for Tally's automatic numbering). |
| **Vch Type\*** | `Receipt`, `Payment` or `Contra`. |
| **Ledger Name\*** | The other ledger of the voucher (party, expense, income, suspense …). |
| **Adj. Method** | `Agst Ref`, `On Account`, `New Ref` or `Advance` (bill allocation). |
| **Bill No.** | Bill / reference number for the allocation. |
| **Bill Due Date** | Credit period / due date for the bill. |
| **Balance** | *Running Balance only.* Calculated, cannot be edited. |

Amount, Withdrawal, Deposit and Balance cells are shown in Indian number format. Cells with a fixed list (DR/CR, Vch Type, Adj. Method) accept only the listed values and offer them as suggestions.

---

## 7. Working in the grid (keyboard and mouse)

The shortcuts below are the same as in the in-program **Help** dialog.

**Move**

| Keys | Action |
|---|---|
| Arrow keys, Tab, Enter | Move between cells |
| PgUp / PgDn / Home / End | Page / start / end |
| Ctrl + Arrows | Jump to the edge of the data |

**Select**

| Keys / mouse | Action |
|---|---|
| Shift + Arrows, Shift + Click, Drag | Select a range |
| Click a row number / column heading | Select the whole row / column |
| Ctrl + A | Select all |
| Ctrl + Space / Shift + Space | Select the column / row |

**Edit**

| Keys | Action |
|---|---|
| F2 or double-click | Edit the cell |
| Just type | Overwrite the cell |
| Enter or Tab | Accept the edit |
| Esc | Cancel the edit |
| Alt + Down | Pick from the list (DR/CR, Vch Type, Adj. Method) |
| Down arrow, then Enter or Tab | Accept a suggestion (ledgers, companies, banks, list columns) |

**Clipboard and other**

| Keys | Action |
|---|---|
| Ctrl + C / Ctrl + X / Ctrl + V | Copy / cut / paste. You can paste Excel cells, a whole row or a whole column. A single copied value is pasted into **every** selected cell. |
| Delete | Clear the selected cells |
| Ctrl + D / Ctrl + R | Fill down / fill right |
| Ctrl + Z / Ctrl + Y | Undo / redo |
| Ctrl + `+` / Ctrl + `-` | Insert / delete a row |
| Right-click | Menu with the same actions |

Hovering over a row number or a column heading highlights it; the row number and column heading of the active cell are highlighted as well.

---

## 8. Opening, closing and running balance

- Type the **Opening** balance. When you leave the box it is shown in Indian style with two decimals (`1234567.5` → `12,34,567.50`).
- **Closing = Opening + total Deposits − total Withdrawals.** The Closing box is read-only and also appears in the status bar.
- Tick **Running Balance** to add a **Balance** column showing the balance after every row.
- **Clear Data** clears the grid and the Opening balance; the Closing balance is cleared with it.

---

## 9. Opening, saving and templates

**Open…** reads an Excel file into the grid. The program matches the columns by their headings (or by position, if there are no headings). If no valid dates are found in the first column it warns you that the file does not look like a compatible bank import file, and you can click **Template** to see the expected layout.

**Save As…** writes the visible columns to an `.xlsx` file (Excel is not needed). Amounts are saved as numbers.

**Template** saves an empty `.xlsx` with the headings of the current view (Dual or Single).

> Tip: bank statements differ, so the easiest workflow is often to copy the rows or columns from your statement and paste them into the grid with **Ctrl+V**.

---

## 10. Magic Fill and Magic Fill Rules

Click **Magic Fill Rules** to open the rules window. Each row is one rule:

| Column | Meaning |
|---|---|
| **Data Field** | `Narration`, `Amount`, `Withdrawal (DR)` or `Deposit (CR)` |
| **Criteria** | For *Narration*: `Contains`, `Starts With`, `Ends With`, `Equals`. For amounts: `Equals`, `Greater Than`, `Less Than`, `Greater Than Or Equal To`, `Less Than Or Equal To`. |
| **Value** | The text or number to compare with |
| **Vch Type** | Voucher type to fill when the rule matches |
| **Ledger** | Ledger to fill when the rule matches |

Click **Save & Close** to keep the rules (they are stored in `BankImport.ini`).

**Default rules** (used only until you save your own rules):

| Data Field | Criteria | Value | Vch Type | Ledger |
|---|---|---|---|---|
| Narration | Contains | Cash | Contra | Cash |
| Withdrawal (DR) | Greater Than | 0 | Payment | |
| Deposit (CR) | Greater Than | 0 | Receipt | |
| Narration | Contains | Charges | Payment | Bank Charges |

**How Magic Fill works**

- It only fills **empty** cells - anything you have typed is never overwritten.
- Rules are applied **from top to bottom**. For every row, each matching rule fills the *Vch Type* and *Ledger* cells that are still empty, so put the more specific rules (such as *Contains Cash*) **above** the general ones (such as *Withdrawal > 0*).
- Narration rules look at *Narration 1* and *Narration 2* joined together; text matching is not case-sensitive.
- Before running, the rules are checked; an incomplete or invalid rule is shown to you so you can fix it.
- When it finishes, the message tells you how many cells were filled. **Ctrl+Z** brings the old values back.

---

## 11. Fill Suspense

**Fill Suspense** asks for a suspense ledger name (as per Tally, for example `Suspense A/c`) and puts it in every row whose **Ledger Name** is still empty. The name is remembered and shown in the confirmation dialog. You can then correct those rows later in Tally, or in the grid before generating the XML.

---

## 12. Bill allocation

For **Receipt** and **Payment** vouchers you can allocate the amount against a bill:

- **Bill No.** - the bill / reference name.
- **Adj. Method** - `Agst Ref`, `New Ref`, `On Account` or `Advance`. If a Bill No. is given and the method is empty, `New Ref` is used.
- **Bill Due Date** - the credit period / due date.

Bill allocation is **not** applied to Contra vouchers. Untick **Bill Allocation** to hide these columns if you do not need them.

---

## 13. Connecting to Tally and fetching ledgers

To use *Push to Tally*, *Fetch Ledgers* and *Import Status*, Tally must be running with your company open and **configured as a server**:

1. In Tally: **Help → Settings → Connectivity → Client/Server configuration**.
2. Set **TallyPrime acts as: Server** (or *Both*) and note the **Port** (default **9000**).
3. Enter the same port in the **Port** box of this program.

**Fetch Ledgers** reads all ledger names of the selected company and stores them in `BankImport.ini`. After that:

- *Ledger Name* cells **suggest ledgers as you type** (press Down, then Enter or Tab to accept).
- Ledger names that **do not exist in Tally** are shown in **red**.
- Fetch again after you create new ledgers in Tally.

Before generating the XML or pushing, the program lists any ledgers that are missing in Tally and asks whether you want to continue, because Tally rejects vouchers whose ledger does not exist.

---

## 14. Generate XML

1. Click **Generate XML**.
2. The data is checked (see the list of checks below). The first problem found is reported and the offending cell is selected.
3. A **confirmation dialog** shows what is about to be created.
4. Choose where to save the XML file.
5. In Tally import it with **Import → Data** (Vouchers).

**Checks made before the XML is created**

- Bank Name (Bank Ledger) is not blank.
- There is at least one row of data.
- Every row has a valid **Date**, a **Vch Type** and a **Ledger Name**.
- The **Ledger Name** is not the same as the Bank Ledger.
- An invalid **Bill Due Date** or **Adj. Method** is reported.
- In Single view the **DR/CR** column must be `DR` or `CR`.
- An amount must be given, and a row cannot have both a Withdrawal and a Deposit.

### The confirmation dialog

Shown before **Generate XML** and **Push to Tally**, with sections separated by lines:

- Company, Bank Ledger and Suspense Ledger (with the number of suspense entries)
- Start Date and End Date
- Voucher Count, with one line per voucher type (`Payment Voucher, 12 Number, Amount 1,23,456.00`)
- Net Effect (amount, **Inflow** or **Outflow**)
- Options: Decimals and Bill Allocation
- For a push: the Tally port, and a warning that pushing the same data again creates duplicate vouchers

Click **Yes** to continue or **No** to go back.

---

## 15. Push to Tally

1. Make sure Tally is running with the company open and the port matches (section 13).
2. Click **Push to Tally** and confirm.
3. A **progress window** shows the batch being sent (vouchers are sent in batches of 25) with a **Cancel** button. Cancelling stops after the current batch.
4. At the end a summary shows Tally's own totals: **Created, Altered, Ignored, Errors, Cancelled**, together with the first few error messages Tally reported.

> **Important:** pushing the same data twice creates **duplicate vouchers**. If a push stops half-way, check **Import Status** (or Tally's day book) before pushing again.

If the Company box is empty, the vouchers go into whichever company is currently open in Tally. If a company name is given, it must be open in Tally.

---

## 16. Import Status

**Import Status** shows the result of the last import as written by Tally in its `tally.imp` file. The first time, you are asked to locate `Tally.exe` (or its shortcut); the location is remembered. If the status shown is not the one you expected, answer **No** to choose the path again.

---

## 17. How each voucher is built

For every non-empty row one voucher is created:

| Vch Type | Withdrawal (DR) | Deposit (CR) |
|---|---|---|
| **Payment** | Ledger **debited**, bank **credited** | - |
| **Receipt** | - | Ledger **credited**, bank **debited** |
| **Contra** | Bank **credited**, the other ledger debited | - |

- The voucher date and effective date are the **Date**; the narration is *Narration 1* and *Narration 2* joined.
- A negative Withdrawal or Deposit is treated as the opposite entry.
- Amounts are rounded to the chosen **Decimals**.
- Each voucher gets its own unique ID, so Tally treats it as a new voucher (action *Create*).

---

## 18. Settings file and log file

All settings are kept in **one file**, `BankImport.ini`, next to the program. It is tidied automatically and contains, in order:

| Section | Content |
|---|---|
| `[Settings]` | View (Dual / Single), Decimals, Port, Bill Allocation, Row Highlight, Running Balance, Suspense ledger, window positions, Tally import-log path |
| `[Companies]` | Saved companies |
| `[Bank:<company>]` | Saved banks per company |
| `[Rules]` | Magic Fill Rules |
| `[Ledgers:<company>]` | Ledgers fetched from Tally |

You may edit the file in a text editor (it is saved as UTF-16) or delete it to reset the program to its defaults. `BankImport.log` is created only when the program has to record an internal error.

---

## 19. Troubleshooting

| Problem | What to do |
|---|---|
| *"Could not connect to Tally on port …"* | Start Tally with the company open, enable the server in **Help → Settings → Connectivity**, and make sure the **Port** box matches. |
| Tally says a ledger does not exist / vouchers are rejected | Create the ledger in Tally, then **Fetch Ledgers** again. Names must match exactly (red cells show the missing ones). |
| Push shows *Errors* or *Ignored* | Read the messages in the summary; open **Import Status** for Tally's full log. |
| Vouchers were created twice | Pushing the same data again creates duplicates; delete the extra vouchers in Tally. |
| *"This file is not in a compatible format"* | Use **Template** to get the expected columns and paste your data into it. |
| Dates are not recognised | Correct the date in the cell named in the error message (it is selected for you), for example `31/03/2026`. |
| The program shows an expiry message and exits | The version is valid up to 31 Dec 2027; download the updated program from GitHub. |
| The program shows an unexpected error | Note the message and send it, with `BankImport.log` if present, to the support address below. |

---

## 20. Support, donation and disclaimer

- Contact details and links (facebook, instagram, youtube, linkedin, github, x.com) are available from the **CA Ravi Kiran** button inside the program.
- If you find the utility useful you may voluntarily contribute through the **Donate** button (UPI QR code shown in the program).

**Disclaimer.** This software is provided *"AS IS"*, without any express or implied warranties. Users are solely responsible for verifying the generated vouchers and the data in their accounting software. Always take a **backup of your Tally data** before importing, and check the imported vouchers.

# GST2Tally: GSTR-2B / 2A (JSON or Excel) to Tally purchase entries

Runs offline. The only connection it makes is to Tally (normally on the same PC, port 9000).

------------------------------------------------------------------------------
## A. INSTALLING ON ALL STAFF PCs
------------------------------------------------------------------------------

### Updating an existing installation
Replace `gst2tally.py` with the new one, run Build_EXE.bat again, then copy the new
`GST2Tally_Setup\GST2Tally.exe` over the old one in the shared folder. Staff icons keep working.
From version 5, settings live in `Default_Settings.json` (copy it into the shared folder) and the
company comes from Tally. Delete old client files whose ledger names match the standard.

### Step 1: Build the program once (on your own PC)
1. Install Python 3.10+ from python.org and tick **"Add Python to PATH"**.
2. Unzip this folder, e.g. to `D:\GST2Tally_Source`.
3. Double-click **Build_EXE.bat** (needs internet once).
   It creates a folder **GST2Tally_Setup** containing `GST2Tally.exe`.
   Staff PCs do **not** need Python.

### Step 2: Your office's standard ledger names (Default_Settings.json)
- **The company name is never typed.** The tool asks Tally which company is open and uses it.
  If several companies are open, it shows a list to choose from.
- `Default_Settings.json` holds the ledger names your office uses in every client's books:
  purchase by rate, purchase return by rate, rate-wise Input IGST / CGST / SGST, cess and round off.
  Set it once.
- **New client with your standard ledger names:** nothing to do. Open the company in Tally and import.
- **Client whose ledger names differ:** put a file in the `clients` folder named exactly like the
  Tally company (e.g. `clients\Mohan Traders.json`) holding ONLY the names that differ. See the
  `_EXAMPLE` file. Everything else still comes from Default_Settings.json.
- If a ledger is missing in a company, that voucher is marked CHECK with the ledger's name.
  Create it in Tally (or add the client file) and run again.
- Optional party map: `party_map.csv` (all clients) or `clients\<company>_party_map.csv`, mapping a
  GSTIN to a ledger name where the name in Tally differs from the GST trade name.

**Safety check:** the tool reads whose GST file it is (GSTIN, trade name and legal name) and shows
it next to the Tally company before posting. If the names don't match, it prints a WARNING.

### Step 3: Install on each PC (choose one method)
Copy **GST2Tally_Setup** to the PC (pen drive or network) and double-click **Install.bat**.

| Option | What it does | Best when |
|---|---|---|
| **1. Install on this PC** | Copies to `C:\GST2Tally` and adds a desktop icon | Each staff member has their own clients |
| **2. Shared folder** | Leaves the program on the server share and only adds a desktop icon | Recommended for an office: one set of client settings, one log, and updates in one place |

For option 2, first copy GST2Tally_Setup to a shared folder (e.g. `\\SERVER\Data\GST2Tally`)
that staff can **write** to, then run Install.bat **from that shared folder** on each PC.

Re-running Install.bat (option 1) to update the program never overwrites Default_Settings.json,
client files or the party map.

### Step 4: Tally on each PC (one time)
TallyPrime: **F1 Help > Settings > Connectivity > Client/Server configuration** set
*TallyPrime acts as* = **Both** and *Port* = **9000**, then restart Tally.
If Tally runs on another computer (e.g. a Tally server), set `"tally_url": "http://<that PC's IP>:9000"`
in the client settings, and allow port 9000 in that PC's Windows Firewall.

### Notes
- Windows SmartScreen or antivirus may warn the first time a new .exe is run
  ("More info > Run anyway"). If the antivirus blocks it, add `GST2Tally.exe` to its exclusions.
- If staff use different Windows logins on the same PC, the desktop icon is created only for
  the user who ran Install.bat. Run it once under each login, or copy the icon.

------------------------------------------------------------------------------
## B. DAILY USE (for staff)
------------------------------------------------------------------------------
1. Download GSTR-2B (or 2A) from the GST portal as **JSON or Excel**.
   For purchase data from any other source, fill `Purchase_Template.xlsx`.
2. **Drag the file onto the GST2Tally desktop icon** (or double-click the icon and drag the
   file into the window).
3. Choose **1 = Preview**. The company open in Tally is used (a list appears if several are open).
   Review.xlsx opens; it is saved in the same folder as the GST file:
   - READY: will be posted
   - CHECK: problem found, not posted (reason shown)
   - SKIPPED: left for manual entry or already posted (reason shown)
4. Open the client's company in Tally, run again and choose **2 = Post to Tally**.
   The tool checks that the company is open, then shows how many vouchers it will post, into
   which company and for which months. It posts only when you type **Y**.
   You can book all entries on one date (e.g. 30-11-2026). Press Enter to use invoice dates.
   The supplier's invoice no. and date always go in the Supplier Invoice No./Date fields.

------------------------------------------------------------------------------
## C. HOW IT WORKS
------------------------------------------------------------------------------
**JSON or Excel?**
- **GSTR-2B JSON is best.** It has tax rate-wise detail for each invoice.
- **GSTR-2B Excel** has no rate column. The tool works out the rate from tax / taxable value.
  An invoice with two rates comes out at an odd rate (e.g. 14.18%) and is marked CHECK.
- **GSTR-2A Excel** (the file exactly as downloaded from the portal) and the template have a
  Rate column, so they work fully. Do not edit or re-save the portal file; just drag it on the icon.
- **Whole-year 2A file:** if the file has several months, the tool lists them with the number
  of documents and asks which month(s) to import. Enter for all.
- Amendment sheets (B2BA, CDNRA), ISD and import sheets are ignored. Enter those manually.

**Entries made**
- B2B invoices are posted as Purchase vouchers: purchase ledger (by rate) and input tax Dr, party Cr.
  An invoice with several rates (e.g. 0%, 5% and 12%) becomes ONE voucher, with a purchase line
  and rate-wise tax lines for each rate.
- When Tally is open, every ledger the voucher uses is checked against the company first. If one
  is missing, that voucher is marked CHECK with the ledger's name, so nothing half-posts.
- Supplier credit notes are posted as Debit Note vouchers, as a New Ref bill. 2B does not give
  the original invoice no., so adjust against the invoice later if needed.
- Party ledger: from the party map, then a matching GSTIN in Tally. Otherwise a new ledger is
  created under Sundry Creditors with GSTIN and state.
- If invoice value and taxable + tax differ by up to `round_off_limit` (Rs 5 by default, in the
  client settings), the difference goes to Round Off. Larger differences are marked CHECK, and
  the remark says whether the value is more (possible exempt items) or less (wrong value reported).
- Invoices where the supplier has not yet filed GSTR-1 are posted but marked in the remarks.
- Preview also looks at Tally if it is open: it matches parties by GSTIN and shows bills already entered.
- Skipped: reverse charge, ITC not available (e.g. Sec 17(5)), supplier debit notes.

**No double entries**
Before posting, it reads the Purchase and Debit Note vouchers already in Tally and skips any bill
with the same party and supplier invoice no. This catches entries posted from any staff PC and
entries typed in by hand. It also keeps a log per company in the `logs` folder, recording when
and by which Windows user each entry was posted.

**Before relying on it**
- Test on a **copy / test company** first.
- 2B has no HSN and doesn't say goods or services. Purchases that belong in Repairs, Rent or
  Fixed Assets should be corrected in Tally after import.
- Masters.xml and Vouchers.xml are also saved beside the GST file. You can import them
  manually through Tally's Import menu if needed.

Advanced (command line): `GST2Tally.exe file.json --post --company "Parthavi Enterprises" --period Nov-26 --date 30-11-2026`

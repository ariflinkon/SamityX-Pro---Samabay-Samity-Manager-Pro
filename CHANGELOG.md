# Changelog — SamityX Pro

## 2.2.0 (2026-12-15) — refresh and notification bell in the header, Drive backup and licence under System, today's collected list
সংক্ষেপে: উপরের নীল বারে রিফ্রেশ বাটন (পেজ ভেঙে গেলে আবার ঠিকভাবে আঁকে) ও ঘণ্টা (নোটিফিকেশন); গুগল ড্রাইভ
ব্যাকআপ ও লাইসেন্স এখন "সিস্টেম" মেনুতে; ড্যাশবোর্ডের শেষে "আজ যাদের কিস্তি আদায় হয়েছে" তালিকা (১০ জন, চাপ দিলে ২০)।
Needs GeckoX Excel Kit 1.7.0. schemaVersion stays 5 (no data change).
- **Header refresh** (↻, kit `Home_Repair`): builds the whole Home page again (header, menu, quick links,
  cards, charts, lists) and reloads the figures. Data is not touched.
- **Notification bell** (kit 1.7, `App_Notifications`): field collections waiting for the Admin (with the
  total), other requests waiting for approval, cash / bank not reconciling, the **Google Drive backup**
  (done today / not yet / failed / not connected, with the e-mail and the last backup time; for the
  Admin also "backup is off"), today's dues, the licence (kit) and this computer's last backup (kit). The
  red count shows the items that need attention. The Google Drive line under the cards is gone (it is
  in the bell now). Ledger figures come from the last dashboard refresh (hidden cells AG9:AG11).
- **Menus:** "Google Drive backup" moved from Society to System; "Licence" moved into System too (after
  Settings, Users, Backup, Export, Restore, Data check). The old Licence item of the left menu keeps the
  user guide and is called "Help" (সহায়তা).
- **Collected today** under "Instalments due today": one row per receipt and loan (principal, interest,
  penalty and the loan's savings part), newest first, same columns (no., loan no., member no., name,
  mobile, amount), total on its title band. 10 rows; "Show more (up to 20)" / "Show fewer" when more
  than 10 were collected (redraws only the lists). Void receipts and field collections still waiting
  for the Admin are not counted. A Collector sees the own area's members only.
- Tests: `Test_HomeV22` (menus, collected list and its layout, more / fewer, bell lines, refresh).

## 2.1.0 (2026-12-14) — cash ↔ bank transfer, Admin approval of field collections, Google Drive backup
সংক্ষেপে: নগদ ও ব্যাংকের মধ্যে টাকা সরানোর আলাদা পপআপ; মাঠকর্মীর আদায় অ্যাডমিন অনুমোদনের পরই হিসাবে ও
ড্যাশবোর্ডে যায়; সমিতির নিজের জিমেইলের গুগল ড্রাইভে প্রতিদিন নিজে থেকে ব্যাকআপ।
**schemaVersion 4 → 5** (two new tables, eight new settings; `Mig_V5`). Needs GeckoX Excel Kit 1.6.0 and, for
the Drive backup, the licence server with the Google Drive broker (GeckoX-License-Panel PR #8).
- **Cash ↔ bank transfer** (Accounts > "Cash ↔ bank transfer", `frmCashBankTransfer`; not the officer
  transfer `frmTransfer`): three kinds — Cash → Bank (deposit), Bank → Cash (withdrawal), any two cash /
  bank / bKash / Nagad / Rocket accounts. From and to lists come from `App_RefList("cashacc")`, each shows
  its balance on the transfer date; the same account twice is refused; a ⇄ button swaps them. Date,
  amount (with amount in words), cheque / slip number and narration. More than the source holds asks
  first. Posting: `Post_CashBankTransfer` → one Contra voucher (CV-): Dr destination, Cr source,
  SourceModule `CashTransfer`; reversed in the voucher screen like any voucher. Checks
  (`Post_TransferProblem`): both accounts active cash/bank, different, amount > 0, month not locked
  (plus the normal back-date limit). Cash book, bank book, trial balance and the dashboard's cash / bank
  cards follow at once. Permission `VOUCHER`, writes need a usable licence.
- **Field collections wait for the Admin** (Settings > rules: `FieldEntryApproval`, on by default;
  `FieldApprovalAccountant`, off). A Collector's collection — one-member screen or the bulk entry sheet —
  is checked like a real receipt (`Rcpt_Post ..., checkOnly:=True`; wrong amounts or closed accounts are
  reported at once) and saved in `tblPendingReceipts` / `tblPendingReceiptLines` with Status Pending.
  No voucher, receipt, loan payment or savings deposit is written, so the dashboard, cash book, trial
  balance, loan schedules and savings balances do not change. The officer sees: "তথ্যটি অনুমোদনের জন্য
  অপেক্ষমাণ (Pending) তালিকায় জমা হয়েছে। অ্যাডমিন অনুমোদন করলে ড্যাশবোর্ডে যুক্ত হবে।" The bulk sheet
  marks the rows "Waiting for approval <no.>" and never sends a row twice. The Admin's own entries post
  at once. A "new voluntary savings" line opens the account only when approved.
- **Approvals screen** (`frmApprovals`, `modWorkflow` kind `COLL`, `modFieldApproval`): field collections
  are listed with date, member no. and name, who sent them and the breakdown. Tick several items to
  approve or reject them together. Clicking a collection shows its lines; the Admin can correct a line
  amount (the audit log keeps old → new and the reason; `OrigAmount` keeps the officer's figure).
  "Approve all collections" approves the whole list after one question with the count and total.
  Approve = the normal receipt (`Rcpt_Post`) on the collection date, `CollectedBy` = the officer, status
  Approved, `ApprovedReceiptID`, `ReviewedBy/At`, audit log, dashboard refreshed. Reject needs a reason and
  never touches the ledger. Approving, rejecting and correcting collections is Admin only.
- **Home**: the "Waiting for approval" card adds "field n" in red when field collections wait.
- **Google Drive backup** (Society > "Google Drive backup", Admin; `modCloudBackup`, `frmCloudBackup`):
  connect once (the browser opens Google's page through the licence server; sign in with the society's
  Gmail, allow, then "Check connection"), then a backup runs by itself once a day: 20 seconds after
  sign-in, or at closing if that did not happen. The file is copied to `%TEMP%`, uploaded straight from
  the PC to the society's Drive folder "SamityX Pro Backups" (multipart up to 5 MB, resumable above),
  the temp copy deleted and the oldest backups past `GDriveKeepCount` (30) removed. No internet: the
  reason goes to `GDriveLastStatus`, nothing pops up, the next start tries again. "Back up to Drive now"
  and "Disconnect" on the same screen; a line on Home shows the Gmail and the last backup (green when
  today's is done). No Google secret is in the workbook: the licence server (device-signed calls
  `gdrive_init`, `gdrive_token`, `gdrive_disconnect`) keeps the permission and gives a one-hour access
  token. Scope `drive.file`: the program only sees the files it made. New settings: `GDriveBackupEnabled`,
  `GDriveKeepCount`, read-only `GDriveEmail`, `GDriveFolderId`, `GDriveLastBackupAt`, `GDriveLastStatus`.
  The local daily backup (`BackupFolder`) keeps running as before.
- Tests: `Test_CashTransfer`, `Test_FieldApproval` (pending changes nothing, correction, approve,
  reject, approve all, new voluntary account, Home badge) and smoke flows for the two new screens.

## 2.0.0 (2026-11-28) — new look: sidebar menu, simple step-by-step popups
সংক্ষেপে: বাম পাশে আইকনসহ মেনু, নতুন ড্যাশবোর্ড, আর প্রতিটি কাজের পপআপে উপরে ধাপগুলো লেখা থাকে; সবুজ বোতাম = সংরক্ষণ।
schemaVersion stays 3: no table, column, licence or calculation rule changed; old files open as before.
Needs GeckoX Excel Kit 1.5.0.
- **Blue-green theme** (product.json `theme`, `"homeStyle": "sidebar"`): navy #0B2A5B, blue #1565C0,
  green #22C55E, page #EEF3FA.
- **Fonts** (product.json `bnFont` / `enFont`): Bangla uses **SolaimanLipi** (shipped in
  `assets\fonts`, put next to the workbook as `fonts\` by the build and installed for the current
  user on first start, no admin rights needed; if it cannot be installed: Nirmala UI, then Nikosh);
  English uses **Segoe UI**.
- **Home**: dark-blue sidebar with icons (Home, Members, Savings, Loans, Collection, Field work,
  Partners / Colony / Traders when used, Accounts, Society, Reports, Settings, Licence). A click shows
  that section's tasks as cards with an icon and one plain sentence each, in the order the work is done
  (loan: step 1 application, step 2 approve and pay out, step 3 collect). Header with the date, the
  signed-in user (language, change PIN, sign out) and the version.
- **Dashboard**: Quick links; 12 figure cards in rows of 4 (a click opens that work); six charts:
  collection and expense (12 months), loan ageing, **savings and loan growth** (balance at each of the
  last 12 month-ends), **member growth** (active members at each month-end), last 7 days collection vs
  disbursement, and this month's collection mix; today's due instalments with a total. The cash/bank
  warning shows only when the books do not balance. The old row of big buttons (Add member, New
  collection, New loan, Reports, Backup, Settings) is gone: the same tasks are in the sidebar and Quick
  links.
- **Menu order**: new **Savings** section (savings account, share account) split from Members; Loans
  follow the work (application, approve and disburse, loan list, insurance fund); "Staff" is now
  "Staff list" (salary has its own card).
- **Popups**: every form has a banner with its icon, name and a one-line guide of the steps (e.g. loan
  application: 1 find the member, 2 loan details, 3 guarantors, 4 press the green button); the main
  button is green, reject / close account / write-off / reverse are light red, the close button sits on
  a light footer band. Loan application: Check, Save and Close moved to the footer next to "Approve
  and disburse now"; the guarantor tabs show the open tab in dark blue.
- **Big, even popups**: every work popup (member, savings, share, collection, loan application, loan
  disbursement, approvals, salary, settlement, transfer, voucher, year end, bill generate) is now
  980 x 534 pt, which fits a 1366 x 768 screen, with numbered white cards (1, 2, 3 for the order of the
  work), the same row spacing everywhere and the buttons on the footer band. Lists got wider columns.
- **Savings profit (মুনাফা) made clear**: general (voluntary) and compulsory savings now earn profit
  every month at the account's rate, added to the balance (one voucher per month; the month that just
  ended is posted on the first start of a new month, or with the button "এ মাসের মুনাফা যোগ করুন"); the
  member withdraws it like any savings. Before, these accounts got no profit unless "Monthly" was
  chosen by hand. FDR profit is paid in cash with "মুনাফা উত্তোলন (নগদ)"; DPS profit comes at maturity
  (or monthly when chosen). Picking an account shows a box that says how and when that member gets
  profit and how much has been added so far.
- **Closing a loan made clear**: new card Loans > "Pay off and close a loan" (step 4). It opens the
  collection popup for pay-off: find the member, the button "পুরো ঋণ শোধ" adds one line with the full
  pay-off amount (principal left + interest due), save, and the loan is closed. The same button is in the
  normal collection popup. The receipt popup says "ঋণ … পুরো শোধ হয়ে বন্ধ হয়েছে" for a loan the payment closed.
- **Approve now follows the committee setting**: when the committee is off in Settings, "এখনই অনুমোদন ও
  বিতরণ করুন" in the loan application is ticked from the start, so nothing waits for committee approval;
  when the committee is on it starts unticked.
- **Receipt popup**: after a receipt, one popup with Print, Save PDF, WhatsApp and imo, Back and Home
  (no more yes/no question and no buttons drawn on the receipt page). WhatsApp opens the chat with the
  member's mobile (from the member record, can be changed) and a short message; the PDF is saved in
  `PDF\` next to the workbook and copied, so it is attached with Ctrl+V. imo has no link to a number:
  the app opens and the PDF is copied for pasting.
- **Member marks**: the collection popup shows under the member's name whether they have a loan (how
  many, principal owed) and/or savings (how many accounts, total); the list shown when a search finds
  several members marks each one [ঋণ] / [সঞ্চয়].
- **Savings total**: the savings popup shows the total balance of all the member's open accounts under
  the list.
- **Text that was cut**: long button captions wrap or get a slightly smaller font instead of being cut
  (e.g. "সদস্যপদ বাতিল ও নিষ্পত্তি"); member popup buttons are taller; the loan eligibility result opens
  in its own message window; the savings profit box is larger and resets its font for each account.
- **Guide page and user manual**: the Guide page lists the 2.0 steps and has two buttons: the online
  user manual (`manualUrl`) and the copy that ships next to the workbook (`Manual\index.html`, from
  `docs\manual`). The manual is new: modern HTML with screenshots of 2.0, search, dark mode and print.
- **Fixes**: the New member popup was cut at the bottom (the payment box sat below the page); loan
  quick tiles stayed visible when the society does not lend (loans turned off).

## 1.12.0 (2026-11-28) — new app look, PIN sign-in, own folders
সংক্ষেপে: SamityX Pro এখন Excel-এর মতো নয়, একটি রঙিন অ্যাপের মতো দেখায়; লগইন হয় ৪ অঙ্কের পিন দিয়ে।
schemaVersion stays 3: no table, column, licence or calculation rule changed; old files open as before.
- **Name and folder**: the product folder is `products\SamityXPro`; the product name is "SamityX Pro"
  everywhere (window texts, docs, build files). The licence product code stays `SAMITIPRO` / `SMT`.
- **Theme A "green-gold trust"** (product.json `theme`): teal-green #0F766E header, gold #D4A017 accent,
  page #F4F7F5. Every kind of work has its own colour on Home tiles, cards and form headers: savings
  green #16A34A, loans blue #2563EB, instalments orange #EA580C, overdue red #DC2626, members teal
  #0D9488, meetings purple #7C3AED, accounts slate #475569.
- **App-like window** (DEMO and RELEASE; not DEV): the ribbon, formula bar, status bar, sheet tabs,
  headings, gridlines and scroll bars are hidden while SamityX Pro is the active workbook and come back
  when it closes or another workbook is active. Every page has a round **Home** button (not printed).
  **All tasks** (Home) lists every former ribbon button by section.
- **PIN sign-in** (rules as in TeleX Pro): a colourful PIN screen with the users' names and a big number
  pad; 4-digit PIN; 5 wrong PINs lock that user for 1 minute; change your own PIN (ribbon/All tasks
  "Change password"); the Admin resets a user's PIN; a forgotten PIN is reset with the printed recovery
  code. Users from the password era enter their old password once and then choose a PIN. Adding a user
  or resetting a PIN asks for the Admin's own PIN first. The PIN is stored like the password (salted,
  iterated SHA-256) in the same columns.
- **Home dashboard**: five big coloured cards (total members, total savings, running loans, today's
  collection, overdue instalments; a click opens that work), then one-click tiles for the daily work:
  find member, savings deposit, instalment collection, **print receipt** (new), **overdue list** (new),
  new member, loan application, meetings, voucher, approvals. The detailed cards and charts follow.
- **Top menu bar** (Home, under the header): every main title of the old ribbon tab (Home, Members,
  Collection, Field work, Partners, Colony / Traders, Loans, Accounts, Society, Reports, System, Licence)
  as small, divided items like a website menu. A click opens a popup under the title with all of its
  tasks (one click opens a task). Nothing of the old ribbon is lost; titles follow the society type as
  the ribbon did.
- **Fixes after the first look**: the top bar is centred and is laid out again at once when the society type or language changes (titles of the old type are hidden, no gaps); the "All tasks" tile is gone (the top bar has every task); the daily-work tiles follow the work: new member, find member, savings, loan application, approval, collection, receipt, overdue list, bills / trader sheet, voucher, meetings, reports, backup, settings; long Bangla message texts get more height so the last line is not cut.
- **Text that did not fit**: field labels in Settings and record forms and the licence screen texts (reason, reset info, support line) now use a slightly smaller font or two lines instead of being cut. A new dev-only check (`modUiCheckTests.UiCheck_Run`) measures every label of every form; it reports none after this fix. Home cards checked against the demo samity: 12 members, savings 1,50,220, loans 1,00,567, overdue 3 members / 5,842 - the same as the ledger functions.
- **Language switch keeps the page**: switching Bangla / English (or saving Settings) refreshes texts and menus and stays on the page that was on screen (it could jump to another page). Checked on Home, Members and Guide.
- **Larger Bangla text**: forms and messages 13.5 pt (was 12), Home tiles 14, top bar 12.5, big cards 14 / 24, detail cards 11.5 / 17, due list 11. A label whose caption is longer than its box gets a slightly smaller font when the form opens, so nothing is cut (the dev form check reports no cut text).
- **Home cards as one strip**: the five big cards are joined into one solid strip (no gaps, no border or shadow per card), each part in its own colour, with one soft shadow under the strip. The overdue figure is smaller and compact ("3 জন | ৳5,842") so it stays on one line. The detail cards (active members ... pending approvals) sit on a light green-grey panel so the data section stands apart from the menu.
- **New staff / collector could not be saved** ("Table features aren't available because the sheet is protected"): the delayed re-protection of a sheet could run while Excel was still adding the table row. The protect timer now waits while code writes tables or redraws the dashboard (`gDataBusy`), and adding rows unprotects once more and retries if the sheet was protected in between. Applies to every form, since all of them add rows the same way. Checked on the protected demo file: two collectors and a meeting saved.
- **No Excel / VBA error text in forms**: an Excel error in a form now shows a plain Bangla sentence with a code (details go to the audit log); the product's own Bangla messages are unchanged.
- **Record forms (staff, meetings ...)**: the grey field area, grey labels and the Save button take the theme colours.
- Dashboard charts are refreshed right after their data changes.
- **Popup headers fixed**: the coloured header band of the forms was turned transparent by the grey-label rule (the white title then showed faintly on the light background). The rule now only touches field labels, so the green / task-coloured band is back as before.
- **Home cards**: all five figures use the same size (17 pt).
- **Workflow check** (dev-only `modSamitiFlowTests.UiCheck_Workflow`): runs the daily work of a society type with errors caught per step (nothing appears on screen). Micro-credit / partnership (MFI) and colony with demo data on protected sheets: field worker added, new member, member given to the field worker, savings deposit with receipt, loan application, guarantor, approval, disbursement, instalment collection with receipt (outstanding 10,000 -> 9,000), partner investment (+10,000 capital), trial balance equal and cash/bank reconciled, overdue list and receipt print. Compulsory savings of an active member cannot be withdrawn (rule works).
- **Loan application, savings rule**: Settings › Rules "SavingsLoanRatioPct" = 0 now turns the minimum-savings rule off for every loan type (a loan type's own MinSavingsPct, 25% for the general loan, kept asking 25%). Otherwise the loan type's percentage applies, else the setting (`Loan_SavingsRatio`). Same rule for the savings lien at disbursement.
- **Loan application, calculation shown in plain Bangla**: principal + service charge per instalment, total service charge with the yearly rate, total to repay, guarantors, and the savings paid with each instalment on its own line (it is the member's savings, not repayment). The field is named "savings with each instalment (optional)". Checked: 10,000 in 5 monthly instalments at 12% a year = 2,000 + 100 = 2,100 each, charge 500, repay 10,500; with 3,000 savings each payment is 5,100; a member without savings can apply when the setting is 0, and the loan is approved and disbursed.
- **Print pages (receipts, reports)**: the page itself opens (no Excel print preview) with "Back" (to the page it was opened from), "Print" (Excel's print dialog) and "Save PDF" (file name asked, PDF opens after saving). The buttons are not printed.
- **Words**: loans say "interest" (সুদ) instead of "service charge" (rate, interest due / paid, receipt line, reports, account names of new files); savings say "profit" (মুনাফা). Colony monthly service-charge bills keep their name.
- **Savings profit shown plainly** while opening an account: general / compulsory (rate a year and the profit on the amount for a year), DPS (instalment x number = deposits, profit, amount at maturity, same formula as the maturity value), FDR (deposit, rate, profit each time and in total, amount at maturity).
- **Menu names match the screens**: "Savings account & deposit", "Loan application", "Loan approval & disbursement", "Collection & receipt", "Reprint a receipt", "Share account".
- **Committee, meetings and decisions can be switched off** (Settings › Rules "CommitteeEnabled", off by default): when off, the committee / meeting / decision menus are hidden and loan approval, share transfer, reschedule / write-off and the year end do not ask for a decision number. When on, the decision number is picked from the list of recorded decisions (or typed).
- **Managing committee member**: the member is picked from a list (no., name, mobile) instead of typing a number that was not found; the meeting chair likewise.
- **Finding a member** by number, mobile or now also by name (when one member fits) everywhere a member is typed, e.g. the member guarantor of a loan. The guarantor box explains it and that guarantors are saved with the application.
- Fixed: ticking "approve now" with the committee off tried to focus the hidden decision box (run-time error); the year end asked for the AGM decision when the committee is off.
- **Managing committee is its own register (schema 4)**: committee people (president, vice-president, secretary, treasurer, members of the committee) are entered with name, post, mobile, NID, address and term; they are no longer picked from the customer members (members only take loans and save). The meeting chair is picked from the committee; members who attended a meeting can be written in the new "members who attended" box. Upgrading an older file fills name / mobile / NID of existing committee rows from the member they pointed to (`Mig_V4`). Partners and staff already had their own registers.
- **Logo**: the SamityX logo in the Home header is about 30 % smaller.
- **Messages**: own message box with a coloured title band (green done, orange warning, red error);
  an unexpected error shows a plain Bangla sentence with a code (the details go to the audit log).
- **Build**: `Dev_Build_SamityXPro.bat`, `Demo_Build_SamityXPro.bat`, `Release_Build_SamityXPro.bat`
  write into `SamityXPro\Dev`, `SamityXPro\Demo` and `SamityXPro\Release\v1.12.0` (file, log, release
  notes); nothing goes to the kit's `dist` folder any more.

## 1.11.0 fixes (2026-11-24) — full check
Found by running the dev build on Windows and a new automatic smoke run (below). schemaVersion stays 3.
- **Partner totals crashed (error 13)** once one partner transaction existed: `Partner_Totals` read the
  missing `fromDate` inside an `Or` (VBA evaluates both sides). Broke Diagnostics, partner profit /
  capital withdrawals, the partner statement and the MFI dashboard, and stopped the in-Excel tests at
  [acceptance] — so T2–T9, LoanParties, FDR and Easy tests had not run since 1.8.0. All run now.
- **Share certificate report crashed (error 91)**: it read `t("MemberID")` (that is `T()`, the
  translation function) instead of the share row `tx(...)`. `kit.py lint` now checks `t(` / `tf(` in any
  letter case, so this cannot come back.
- **Recovery-period report**: a period with target 0 divided by zero inside `IIf`.
- **Column headings printed as keys** (`rcpt.lt.LoanSavings`, `loan.address`, `hdr.*`, `usr.*`,
  `loan.col.*`, `fdr.rpt.*`) on the loan card, monthly loan report, loan collection / disbursement
  registers, members by type, fund adjustments, guarantor / reference registers, users list and FDR
  profit report (core fix in `modRpt`).
- **Dashboard charts** kept the old language: `Dash_Refresh` now unprotects Home while it updates the
  charts (chart titles cannot be changed on a protected sheet).
- **Full dashboard / top sheet section letters** (two sections were both "খ / B"): letters removed.
- **Bangla text**: "›" showed as "!!" in the Bangla font (sign-up message, Guide, loan eligibility
  messages); "↔" and "×" replaced too.
- **Loan application "Approve and disburse now"**: a missing resolution no. is asked for before the
  application is saved (it used to save the application and then stop); the "application recorded"
  message no longer says to add guarantors (they are entered on the same screen since 1.9.0).
- Test `T9` used `UBound` inside `IIf` (fails when the list is empty).
- **Savings screen: a new account showed 0** (reported): the account list showed only the balance, so an
  account opened without its first deposit (box unticked, or "No" to the receipt) looked as if the
  instalment had been lost. The list now has headings and an **Instalment** column (amount / frequency,
  FDR: one-time principal) beside **Balance**; the new account is selected after opening and the message
  says the instalment and that the balance stays 0 until the first deposit. The amount box is labelled
  "Instalment" for daily / weekly collection; a DPS needs an instalment above 0; the list is refreshed
  when the screen comes back. New smoke flows: account without deposit, account with first deposit, then
  a withdrawal from the screen.
- **Ribbon icons**: 10 icon names, used on 13 buttons (Home, Language, New member, Collect / receipt, Shares, Follow-up,
  Transfer, Monthly bills, Bill heads, Areas, Voucher, Advance, All reports) do not exist in Excel 365 and
  showed an empty space; replaced. New dev test checks every ribbon icon name of every product in Excel.
- **Report picker**: an empty member / receipt / certificate box says "This field is required." (it said
  "Not found.").
- **Changing the society type** (e.g. to micro-credit): Home kept the old KPI cards ("Share capital"
  instead of "Partners' capital") until the window was resized; Home is now laid out again on save.
- **Ribbon on a 1366 px screen**: folded groups (Field work, Colony, Loans, Accounts, Society, System,
  Licence) showed blank circles; they now show their first button's icon (core `ribbon.py`).
- **New dev-only `modSamitiSmokeTests`** (left out of release builds): every report of the report
  picker for COLONY / TRADER / MFI in Bangla and English (with and without officer / area filters),
  every record-editor table saved and voided, every screen loaded with its Setup and every picker
  entry selected, Home / diagnostics / sheet captions, ribbon actions (home, guide, language, backup,
  CSV export, diagnostics, dashboard), and the everyday screens filled in and saved by code (voucher +
  reversal, collection, share transfer, DPS with first deposit, loan apply + approve + disburse, loan
  screen, officer transfer, salary, bills, year-end compute, member exit, report Show / Excel / PDF,
  Settings, new user). Every sheet, screen and message is checked for raw string keys; a VBA run-time
  error anywhere fails the run.
- Result on Windows (Excel 16, build 20326): dev build **342 passed, 0 failed**; InventoryPro 152 / 152;
  `kit.py all` passes for SamitiPro, InventoryPro and the template. Demo build checked by hand (sign-up,
  Bangla / English switch, member screen and report picker on a 1366x768 screen, loan ageing report).

## 1.11.0 — easy data entry (2026-11-24)
Needs kit 1.3.3 (core unchanged). **schemaVersion stays 3**, no new columns, no new settings; all
features stay as they were — only the entry screens are simpler. Existing customers: build the
release, then Backup › Restore the old file.
- **No set-up first ("type or pick")**: field officer, referring staff, area / collection route and
  (colony) flat / plot / shop are drop-downs you can also type in. A new name is added to its list on
  save (staff: active field officer; unit: number + block / road / market). The same name in other
  capitals or spacing is the same record. Also the "To" officer of Field work › Transfer.
  New module `modEasy` (`Easy_TypeBox`, `Easy_Fill`, `Easy_Resolve`, `Staff_Ensure`, `Unit_Ensure`,
  `Easy_LastRate`).
- **Member form on one page**: the first tab "Member details (all you need)" holds every required and
  everyday field in two columns (name, father / husband, mobile, NID, birth date, gender, admission
  date, address, area or unit, occupation, nominee, relation, field officer). "More details
  (optional)" and "Status" hold the rest. Form 980 pt wide.
- **Paid today on the member form**: admission fee (filled from Settings), number of shares and a
  savings deposit are received with the same Save — one money receipt, no second screen. Empty =
  nothing taken (then the old "receive money now?" question).
- **Collection & receipt**: click a line to change it (the Add button becomes "Change"; double-click
  still removes); choosing a savings account / loan / bill / loan fee fills in the amount due; Share
  starts at 1 share; a member without voluntary savings gets "New voluntary savings" — the account is
  opened with the receipt.
- **Savings**: "Take the first deposit now (receipt)" (on by default) opens the account and receives
  the FDR principal / first instalment in one click; the profit rate offered is the one last used for
  that product.
- **Loan application**: the first loan product is pre-selected with its defaults; "Approve and
  disburse now" + resolution no. (any text) applies, approves and disburses in cash in one click for
  Admin / Accountant and shows the loan card. Without it, approval stays in Approve / disburse.
  Eligibility messages (membership months, savings %) say they can be changed in Settings › Rules.
- Tests: `Test_Easy` (officer / unit / area added once, list label reuse, empty text).

## 1.10.0 — FDR life cycle for cash societies; free-text area / collection route (2026-11-24)
Needs kit 1.3.3 (core unchanged). product.json / VERSION = 1.10.0, **schemaVersion stays 3** (no new
columns; new list items reach old files through the restore merge). Raise "Current version" on the
licence dashboard to 1.10.0. Existing customers: build the release, then **Backup › Restore** the old file.
- **FDR term** (Savings screen): the term box is a list — 3 months, 6 months, 1 … 10 years — or type any
  number of months (e.g. 18). The maturity date = opening date + term, stored as before.
- **Profit payout** (মুনাফা প্রদানের ধরন): at maturity, **monthly** or **quarterly (every 3 months)**. For
  an FDR the amount box becomes "Principal", and a live line shows the maturity date, the profit per cycle
  (e.g. ৳1,000 a month on ৳1,00,000 at 12%), the total profit and principal + profit.
- **Profit accrual, never moved to another account**: at the end of every cycle the cycle's profit
  (principal × rate ÷ 100 × months ÷ 12, whole taka) is credited to the FDR itself (journal Dr 5106,
  Cr 2103; savings row "Profit", note `FDR-Cnnn`). Each cycle is credited once only, whoever runs it.
  The job runs by itself once a day after login (and when the Savings screen opens), for Admin /
  Accountant while the licence allows writing; **This month's FDR profit** runs it by hand up to the
  chosen date and opens the new report **This month's FDR profit** (credited, paid in cash, unpaid,
  next cycle, maturity). A cycle whose date can no longer be posted (locked month, back-date limit)
  is credited on the day of the run. FDRs credited by the old calendar-month run keep those months.
- **Cash profit payout**: selecting an FDR fills the amount with its unpaid accrued profit and the
  button reads **Pay profit (cash)**. It records a payment voucher (Dr 2103, Cr cash), savings row
  "ProfitPay" (shown as "Profit paid in cash" in statements and the savings product report), and never
  pays more than the unpaid profit. The FDR principal cannot be withdrawn this way. With the approval
  step on, the request is checked against the same limit.
- **Maturity**: on / after the maturity date the last cycle is credited and the FDR becomes
  **Matured** (মেয়াদপূর্ণ): no more deposits; the list shows principal + unpaid profit = encashment.
  **Break / mature** pays the principal + any unpaid profit (rows ProfitPay + Withdraw on one voucher)
  and closes it. The maturity list also shows matured FDRs that are not yet encashed; the home FDR card
  counts them. Exit settlement pays out matured FDRs too.
- **Area / market (collection route)** on the member form (Address and occupation tab) is a box you can
  type in: no fixed list, no "Block A" default. Names already used are offered in the drop-down; a new
  name is added to the areas on save (same name with other case / spaces = the same area), so the
  collector, collection day, area reports and the collection sheet keep working. Works the same when a
  member is edited; the **Member list** report (and its Excel copy) has a new column for it. Existing
  members keep their area. The loan application's guarantor / reference addresses are unchanged.
- Other savings: the calendar-month profit of non-FDR accounts opened with monthly profit stays as it
  was (run with the same button). Quarterly payout is FDR only.
- Data: lists ProfitMode + Quarterly, FdrTenure (new), SavStatus (new, status labels in the savings
  lists and registers). `Sav_ProfitPosted` ignores voided rows.
- Tests: `Test_FdrMath` (always) and `Test_Fdr` (posting: 3 monthly cycles credited once, payout limit,
  quarterly, maturity → Matured → encashment 1,03,000 → Closed, trial balance); Python mirror in
  tests/test_reference.py (49 checks).

## 1.9.1 — new licence server and support e-mail (2026-11-22)
Needs kit 1.3.3. product.json / VERSION = 1.9.1, schema 3 unchanged (no data change).
- **Licence server** `https://license.geckox.net` (was https://admin.shebafile.com). product.json also
  carries the owner's new name "SamityX Pro - Samabay Samity Manager", file name "SamityX Pro" and
  backup prefix "SamityX Pro - Backup".
- **Support e-mail** support@geckox.net in the licence window, footer, Help sheet and Settings. The
  licence window keeps the phone number the server sends but always shows GeckoX's support e-mail, so
  an old address stored on the server (support@shebafile.com) no longer appears.
- Existing customer files keep working only after they are rebuilt / upgraded: the server address is
  built into the file. Raise "Current version" on the licence dashboard to 1.9.1.

## 1.9.0 — loan application: two guarantors, two references, free-text address (2026-11-22)
Needs kit 1.3.2. product.json / VERSION = 1.9.0, **schemaVersion 3**. Raise "Current version" on the
licence dashboard to 1.9.0. Existing customers: build the release, then **Backup › Restore** the old file;
`Mig_V3` numbers the guarantors already saved (1, 2, … in the order they were added). Nothing is deleted.
- **Two guarantors per application** (`frmLoanApply`, right-hand column, three tabs):
  *Guarantor 1* is mandatory — the application is not saved without it (`Loan_ApplyWithParties` checks
  first and saves application + guarantors + references together; on any error the half-saved
  application is voided). *Guarantor 2* is optional: its tab has "Add a second guarantor"; left blank it
  never blocks the save. A guarantor is a member (member no., name shown) or an outside person (name,
  mobile, address required; NID checked when given). Borrower as own guarantor and the same person twice
  are refused. How many are needed = Settings **GuarantorMin** (new, default 1) or the product's
  GuarantorsRequired, whichever is higher, at most 2. New seeds GEN / DEC need 1 (were 2), so guarantor 2
  is optional out of the box; a society's own product settings are kept on restore.
- **Two references** (people who know the customer): name, mobile, address. Optional; Settings
  **LoanRefsRequired** (new, default 0) can make 1 or 2 mandatory. New table `tblLoanReferences` (dsLoans).
- **Waiting applications**: finding a member whose application is still "Applied" opens it, so old
  applications saved without guarantors can be completed ("Save guarantors and references" =
  `Loan_SaveParties`; earlier rows are voided, not deleted). Approval checks the same minimums.
- **Address is free text everywhere**: guarantor / reference address boxes are multi-line, always
  editable (before, the guarantor boxes stayed locked until the application was saved); member
  addresses (record editor memo fields, kit) accept Enter for new lines; the migration removes any
  validation list (e.g. ward numbers) from the address columns of the data sheets. The "Area / market"
  combo on the member form is the collection route, not the address — its label now says so.
- **Reports**: loan agreement and loan card list guarantor 1 / 2 (no., name, NID, mobile, relation,
  address) and references 1 / 2; new report **Guarantors and references register** (date range +
  status; *Save as Excel* puts every party in its own columns).
- Data: `tblGuarantors.GuarantorNo` (appended column), `tblLoanReferences` (new), settings SET918 /
  SET919. `Loan_AddGuarantor` keeps its arguments (new optional guarantorNo).
- Tests: `Test_LoanParties` (mandatory guarantor 1, optional 2, duplicates, references, edit keeps
  voided rows, approval); acceptance / demo loans now carry guarantor 1.

## 1.8.1 — feature recheck, Home cards, clear text on 1366x768 (2026-11-22)
Needs kit 1.3.1. product.json / VERSION = 1.8.1, schemaVersion stays 2 (no column changes; the new
account reaches old files through the restore merge by AccountCode). Raise "Current version" on the
licence dashboard to 1.8.1.
- **Home cards**: hand cash and bank (+ mobile banking) on separate cards (cash = the account of the
  CASH role, bank = all other cash/bank accounts); new cards DPS (count | balance), FDR (count |
  balance) and total disbursed since the start (count | amount). 15 cards, balanced rows. The combined
  "cashbank" card is kept (hidden) for old layouts.
- **Full dashboard report, expenses**: every active expense head is listed even at zero (salary, rent,
  electricity, entertainment, utilities, other …), an inactive head only while it has postings.
- **New account 5113 Electricity bill** (seed ID A9010, expense, office). 5102 Utilities is unchanged.
- **Readability on 1366x768**: forms taller than the screen (Loan apply, Loan disburse, Member, Collect,
  Savings, Salary, Voucher, Year-end; core Record editor and Report picker) are re-laid out to at most
  540 pt high, so they open at 100% zoom instead of being shrunk to 60-80% (text stays at Segoe UI
  9.75 pt / Bangla 12 pt). Loan apply puts guarantors in a right-hand column (980 pt wide), Member puts
  its buttons in a right-hand column. Home cards: label 10.5 pt (was 9.5), value 16 pt bold, card 76 pt
  high; chart text 10 pt (was 9).

## 1.8.0 — micro-credit upgrade: partners, field officers, full dashboard (2026-11-22)
Needs kit 1.3.0. product.json / VERSION = 1.8.0, **schemaVersion 2** (also raise "Current version" on the
licence dashboard). Rebuild with Dev_Build / Demo_Build / Release_Build. Existing customers: build the new
release, then **Backup › Restore** their old file into it; the migration fills the new columns (below).
Every existing figure stays the same: released loan products keep the yearly rate, payments stay
interest-first, account codes are unchanged.

**Nothing hard-coded (Settings / tables instead)**
- New `tblAccountMap` (Masters › Account roles): the program asks for a role (LOAN_PRINCIPAL, CASH, …), never
  an account number. 34 roles, seeded with the released codes. `Acc_For(role)`; `ACC_LOAN` etc. are now
  functions reading the map. Year-end fund accounts come from tblFunds; statutory floors from MinPercent.
- New settings: SocietyLogo, PartnersEnabled, ExtraOffDay, AllocationMethod, OverdueNoPayDays, AgeLimit1-3,
  FeeAdvanceDays, FormFee, PassbookFee, SavBreakProfitPct, SavBreakFee, ApprovalWorkflow,
  BackDateDaysAccountant / Collector, DashTopOfficers. New society type **MFI** (micro-credit / partnership).

**Section 3 — core rules**
- Partners (`tblPartners`, five seeded, names editable, any number) — shown for MFI or PartnersEnabled.
- Savings / DPS collection frequency Daily / Weekly / Monthly per account (`Frequency`, `InstAmount`);
  arrears count working days / weeks / months.
- Loan frequency chosen per loan; a daily short-term product (LP901) and a weekly term-rate product (LP902).
- Schedules: two weekly off-days, daily collection weekdays per loan, weekly weekday, monthly date
  (`Loan_FirstDue`).
- **Rate basis** per product / loan: Annual (released behaviour) or Term (flat rate for the whole loan:
  10% of 10,000 over 10 instalments = 1,100).

**Section 4 — dashboard (all from the ledger)**
- Home: new cards (bad loans, disbursed this month, net profit this month, approvals waiting, partners'
  capital for MFI), 7-day collection vs disbursement chart, this month's collection mix chart, green/red
  reconciliation banner (cash + bank = all inflows − all outflows, trial balance balanced).
- **Full dashboard** (ribbon › Full dashboard, report DASH): sections A–G of the spec — partners, banks,
  cash in hand by source (opening + in − out = closing), savings / DPS / FDR counts and totals, loan DPS,
  disbursed today / month / all, field outstanding, bad loans with 1–30 / 31–90 / 90+ groups, instalment
  split, income heads, insurance fund, expenses by category, profit paid, net profit today / month /
  year / all time, 7 days, collection mix, approvals, top officers.
- Compulsory savings with each instalment (`SavingsPerInst`): own schedule column, split automatically to
  the member's compulsory savings account (receipt line LoanSavings).
- Payment split: `AllocationMethod` InterestFirst (default) or Ratio.
- Processing fee may be collected before disbursement (receipt line LoanFee); disbursement takes only the rest.
- Insurance fee per product, credited to the insurance / welfare fund at disbursement; death adjustment
  settles the loan from the fund (`tblFundAdjust` register, status DeathAdjusted, never a bad loan).
- Bad loans: past the last instalment date, or no payment for OverdueNoPayDays; ageing limits from Settings.
- Form and passbook sales (income), passbook issue register filled automatically.
- DPS / FDR: maturity value, break / mature (profit share and fee from Settings), monthly FDR profit run.
- **Fixed:** the ageing labels said 31–90 / 91–180 days while the code counted 31–60 / 61–90; both now
  follow AgeLimit1-3 (default 30 / 90 / 180, as the labels always said).
- **Fixed:** the loan application preview always put the first due date one month ahead (weekly/daily wrong).

**Section 5 — field officers**
- Member → officer (`OfficerID`, default the area collector); transfers (member form or the bulk transfer
  screen) keep their history in `tblOfficerHistory`; open loans follow.
- Printable collection sheet and bulk entry for every society type, by officer and/or group: instalment,
  arrears, compulsory savings and DPS due under each member's frequency, live grand total, one receipt per
  member credited to the officer.
- Arrears follow-up (`tblFollowUp`: note, promise date / amount) and follow-up / defaulter list.
- Officer targets (`tblTargets`) and officer report: members, loans, outstanding, target, collection,
  achievement %, due, overdue, defaulters.

**Section 6 — extended**
- Member: district, upazila, account type, signature and NID image paths, reference member / officer,
  several nominees (`tblNominees`, shares ≤ 100%), Pending status, passbook number.
- Loan: Cash / Product loan, product and mortgage details, approver, agreement print.
- Approval step (Settings): new members, savings accounts and withdrawals Pending → Approved
  (approval screen); loans as before.
- Recovery periods, salary advance (recovered from salary), daily survey log.
- Back-date limit per role, checked on every voucher. Receipt prints the society logo. SMS list.

**Section 7 — reports (picker: officer / group filters, Excel export)**
Daily top sheet, receipts & payments, monthly statement, group statement, members' balance sheet,
date-wise collection, officer report, follow-up / defaulter list, one-page member statement, monthly loan
monitor, membership count, savings product (DPS / FDR: statement, collection, closing, profit), loan
disbursement, loan collection, insurance fund register, partner statement, recovery periods, survey log,
loan agreement, SMS list, full dashboard.

**Data / migration (schema 1 → 2, `modMigrate.Mig_V2`)**
- Columns only appended, 13 new tables, nothing renamed or deleted. Restore merges config tables by their
  natural key (Settings by Key, Lists by ListName + Code, accounts by AccountCode, products by Code, roles by
  MapKey); released setting / list IDs are frozen in `id_lock.json`, new rows use the 9xx range.
- Defaults filled after a restore: savings frequency Monthly, InstAmount = MonthlyAmount, profit at maturity,
  approved; products / loans rate basis Annual, loan type Cash, loan end date and officer; member type and
  officer; receipts' officer; the single nominee copied to tblNominees.

**Tests**: Python reference 31/31 (term rate, savings split, ratio, ageing); new in-Excel tests
`Test_ScheduleV18`, `Test_AccountMap`, `Test_Acceptance` (spec section 8, tests 1–9); Perf_Run now 5,000
members + 100,000 transactions with dashboard timings.

## 1.7.0 — dashboard charts fixed, modern responsive Home, SamityX branding (2026-11-18)
Needs kit 1.2.0. product.json / VERSION = 1.7.0 (also raise "Current version" on the licence dashboard).
- **Charts were empty:** their data is in the hidden columns AA:AE and Excel does not plot hidden cells
  by default; the 12-month chart also took the month column as a third series (built on an empty
  range) and the ageing chart had no categories. Now: `PlotVisibleOnly = False`, series bound
  explicitly, month labels written as text ("Nov 26" / "নভে ২৬"). Collection = blue columns, expense =
  amber line; ageing = bars green → red with value labels, current at the top. Titles, legend, month
  and bucket labels follow the language on every refresh.
- **Dashboard:** KPI cards with a coloured accent bar, label + large value, wrapping into balanced rows
  (7 / 4+3 …); charts side by side from 880 pt, stacked below; due-today list as a styled table
  (header, zebra rows, right-aligned amounts) whose columns share the page width. `Dash_Layout`.
- **Menu icons** for all 13 Home tiles (`icon.*` in lang.py).
- **Branding:** SamityX logo in `assets\logo.png` is placed on the right of the header at build;
  version v1.7.0 under it; no product name text in the header; © GeckoX Technology and
  support@geckoX.net in the footer and the Help sheet.
- Tests: charts plot hidden data, series / categories, title language, month label is text.
- Logo made smaller (150 x 40 pt) and fixed: no click-to-change, locked on the protected Home sheet.
  Under it: "Powered by GeckoX Technology · v1.7.0".

## Unreleased — sign-up, remembered login, full Bangla/English, print fixes (2026-11-18)
Needs kit 1.1.0 (core). Rebuild with Dev_Build / Demo_Build / Release_Build; nothing else to do.
- **No default admin/admin.** A new file shows the sign-up form: the owner chooses a user name and
  password and becomes the Admin. Recovery code is issued and offered for printing straight away.
- **Remembered login:** after a login the file opens without the login form on this PC (this Windows
  user) until **Log out**. Default limit 24 hours, set in Settings › System › Auto-logout (hours or
  Unlimited). The ribbon button reads Log in / Log out; Home shows when the session ends.
- **Bangla ↔ English everywhere:** sheet tabs, data-sheet titles, a caption above every table and
  column (row above the table header; field names in the header stay for the data layer), Home KPIs,
  charts and due list (member name in English when filled in), licence sheet. lang.py has
  tab.* / tbl.* / hdr.* strings for all 30 product tables (230 columns).
- **Print freeze fixed:** the collection receipt, vouchers, loan card, statements, bills, year-end
  distribution and the report picker's Print/PDF now run after the form has closed, so Excel's print
  preview and the sheet are never blocked by a hidden form. The member form closes before it opens
  collection or settlement. Withdrawal and write-off vouchers are shown after the form is hidden.
- In-app guide line 4 and docs/User_Guide_bn.md describe sign-up and the remembered login.

## 0.1.0 — licence and role tests, manuals (2026-11-16)
- Licence tests C3–C6 passed against admin.shebafile.com (check now, deactivate/reactivate,
  suspend → read-only → restore, offline trial → read-only, clock rollback). B6 performance with
  2,000 members / 200,000 transactions recorded in Test_Checklist.
- Licence: when the computer clock moves back more than 10 minutes, the cached state is
  re-evaluated at once instead of after the 15-minute recheck interval.
- Viewer role and deceased-member settlement checked.
- Perf_Run writes its timings to perf_run.txt next to the workbook.
- New: docs/User_Guide_bn.md (easy Bangla user manual, 14 sections) and docs/Developer_Setup_bn.md.
- Known limitation: salary and loan-disbursement vouchers cannot be reversed from a screen; correct
  them with a journal voucher.

## 0.1.0 — first Windows build and walk-through (2026-11-16)
- Built and tested on Excel 16 (64-bit): dev build 136/136 in-Excel tests incl. all posting
  scenarios with a trial licence; trial activation against admin.shebafile.com works.
- Collection screen: a bill's offered amount now includes the late fee now due (before, paying the
  shown amount left the late fee unpaid as a bill balance). New Bill_DueWithFee.
- Member lookup: "7" finds member no. 0007; a name finds the member (one match) or lists the matches.
- Receipt lines for loan principal / service charge / penalty and bill late fee had no label
  ("[rcpt.lt.Penalty]" on the printed receipt); labels added and a test checks every posted code.
- Home: KPI label "loans at risk 30+ days" shortened so the value shows; demo name "ডেমো সমবায় সমিতি";
  demo data refreshes home and KPIs; demo data runs in one calculation cycle (7 s).
- Perf_Post (Alt+F8 on a copy of a dev build) times single postings and sheet protection.
- Second walk-through (colony, trader, settlement, salary, year end, backup, roles) fixes:
  - Year end: I&E, P&L and annual statistics of a closed year showed zero income (the closing
    voucher was counted); it is now left out. Dividends "to savings" no longer stop at a member who
    has left: such members are skipped and paid in cash later. AGM pack shows progress.
  - Exit settlement collects bill dues with the late fee (nothing left over).
  - Bills print each head's own bill number. Trader entry sheet columns widened.
  - Salary screen has column headings; demo data includes two staff.
  - Member form tabs no longer overlap in Bangla; member list refreshes after a settlement.

## 0.1.0 — all phases, moved onto the GeckoX Excel Kit (2026-11-16)
- Moved to the kit: login, licence, settings, users, backup / restore / CSV export, audit, data check,
  report engine, record editor and report picker now come from `core/`. Samiti keeps only its own
  tables, strings, ribbon groups, hooks (modApp) and modules.
- Members (validation, photo, nominee, exit settlement), shares (certificate, transfer, refund),
  members-only savings (compulsory / voluntary / DPS / FDR, lien, profit), receipts with many lines,
  loans (flat / declining, weekly / monthly, holidays skipped, guarantors, approval by resolution,
  disbursement, allocation, reschedule, write-off), colony billing (never twice, levy, late fee,
  2/4 per page), trader field collection sheet, double-entry accounting (vouchers, reversal,
  month locks), payroll, committee / meetings / resolutions, year end under s.34 with dividends.
- 40 reports incl. cash / bank book, ledger, trial balance, I&E, P&L, balance sheet, PAR ageing,
  AGM pack PDF, annual statistics for the cooperative office.
- Dashboard: KPIs, 12-month collection / expense chart, ageing chart, today's dues.
- Data check: trial balance, every sub-ledger = its control account, orphans, duplicate numbers, audit chain.
- Dev tests (modSamitiTests) incl. 2,000-member / 200,000-transaction performance run; demo data (modSamitiDemo).
- 990 bn/en strings; Bangla user guide; test checklist.

## Earlier

## 0.1.0 — Phase 1 skeleton (in progress, 2026-11-15)
- Schema: 18 sheets, 31 tables (ID first column + CreatedBy/CreatedAt/UpdatedBy/UpdatedAt/IsVoid).
- Seeds: Bangla/English chart of accounts (45 accounts, IsSystem flags), settings, s.34 funds
  (reserve 15% min, bad-loan 10% if lending, CDF 3% payable, other ≤10%), lists, ID sequences.
- tblLang with 212 bn/en strings; Bangla number words 0–99, crore/lakh/hajar amount-in-words.
- Core VBA: modUtil (state guard, BD money 12,34,567.00 with ৳, Bangla digits, dd-mm-yyyy dates, FY),
  modLang (T/TF/TL, lists, amount in words), modData (array-based tables, IDs, settings, protection),
  modAudit (hash-chained append-only log), modSecurity (roles, salted iterated SHA-256, lockout,
  recovery codes), modUI (Unicode message box, fonts, combos, Unicode form titles), modRibbon
  (callbacks, action dispatcher, licence/role-aware enable), modBoot (open sequence, Home, Guide).
- Forms: frmMsg, frmLogin, frmPassword, frmSettings (runtime-generated fields), frmUsers.
- Ribbon "সমবায়" (customUI14.xml) with dynamic bn/en labels; COLONY/TRADER groups by society type.
- Build: Build-Workbook.ps1 (sheets, tables, seeds, modules, forms, keys module, ribbon injection), Build_Dev.bat.
- Tests: lint.py; test_reference.py (31 checks pass); modTests.bas for the in-Excel run.
- Licence (reused from PSEM v1.2): modGxCrypto, modGxHttp, modLicense (SAMITIPRO, states ACTIVE/GRACE/
  TRIAL/READONLY/NOTACT), frmLicense (status, device ID copy, activate, check now, deactivate, reset
  request, replacement code), licence sheet status block, token copy in syLic, 97 bn/en licence strings.
- Build script now uses PSEM's placeholder staging (-ServerUrl, -PublicKey list).
- Tests: 48 shared vectors incl. ECDSA P-256 verify (valid + 2 tampered), SHA-256 of UTF-8 Bangla,
  Crockford base32, device-ID derivation; licence plumbing tests (JSON, DPAPI round trip, token rejection).
- Pending for Phase 1: first Windows build + in-Excel test run.

# SamityX Pro — build notes

Samiti is a product of the GeckoX Excel Kit (`../../README.md`). This folder holds only the Samiti
parts. Login, licence, settings, backup, audit, the report engine and the record editor come from `core/`.

## Samiti files
```
product.json              SAMITIPRO / SMT, version, schemaVersion, backup prefix "Samiti"
defs.py                   11 product sheets, 27 product tables, 46 accounts (bn/en), s.34 funds,
                          loan products GEN/BIZ/DEC, bill heads SVC/WATER/GUARD/LEVY, lists, number series
lang.py                   ~700 Samiti strings (bn/en)
ribbon.xml                Members, Collection, Colony*, Traders*, Loans*, Accounts, Society (+Masters menu)
                          (* dynamic: by society type / LoanFundEnabled)
vba/modApp.bas            kit hooks: roles, buttons, home tiles, record specs, report catalog (40 reports)
vba/modPosting.bas        double-entry engine: Post_Voucher (Dr=Cr in Currency, active accounts,
                          month locks, contra cash/bank only), Post_Reverse (mirror + void original)
vba/modMembers.bas        members, validation (NID 10/13/17, mobile 01…, age 18+, nominee), exit settlement
vba/modShares.bas         share register, certificates, transfer (resolution), refund
vba/modSavings.bas        members-only savings (compulsory, voluntary, DPS, FDR), lien, profit posting
vba/modReceipts.bas       one receipt, many lines (share, savings, admission fee, loan, bill, other) -> one voucher
vba/modLoans.bas          apply → guarantors → approve (resolution) → disburse → schedule (flat / declining,
                          weekly / monthly, skips holidays), allocation penalty → SC+principal oldest first → advance,
                          reschedule, write-off, replay after void
vba/modBills.bas          colony bills once per month+unit+head, levy, late fee on payment, void unpaid
vba/modCollect.bas        trader field entry sheet → one receipt per member
vba/modPayroll.bas        salary sheet per month, payment voucher
vba/modMeetings.bas       committee, meetings, resolutions
vba/modYearEnd.bas        closing, s.34 appropriation, dividends by shares (optionally month-weighted), pay/credit
vba/modDashboard.bas      KPIs, 12-month chart, ageing chart, due today
vba/modReports.bas        all product reports (Rpt_* engine)
vba/modSamitiDiag.bas     data checks: trial balance, sub-ledgers = control accounts, orphans, duplicates
vba/modSamitiTests.bas    dev-only tests (schedules, s.34, posting scenarios) + Perf_Run (2,000 members / 200,000 txns)
vba/modSamitiDemo.bas     demo-only sample data (12 members, 4 loans, bills)
forms/                    frmMember, frmCollect, frmShare, frmSavings, frmVoucher, frmLoanApply,
                          frmLoanDisburse, frmBillGenerate, frmYearEnd, frmSalary, frmSettle
tests/test_reference.py   Python mirror of the loan schedule and s.34 maths (19 checks)
```

## Accounting decisions
- Every money movement is a balanced voucher. Nothing is deleted. Voiding a receipt posts a reversing
  voucher and replays the loan allocations, so the schedule and the ledger stay in step.
- Vouchers made by a module (receipts, loans, savings, bills, salary, year-end) are cancelled from that
  module's screen. The voucher screen reverses manual vouchers only, so sub-ledgers cannot drift.
- Loan service charge is recognised when it is collected (Cr 4102). Bills are accrued (Dr 1203, Cr income
  head). The late fee is charged when the bill is paid (Cr 4108).
- Savings are taken only from members, into their own accounts (Act 2001 s.23kha). There is no
  public deposit product.
- Year end (s.34): reserve ≥15%, bad-loan fund 10% if the society lends, CDF 3% (payable 2201), other
  ≤10%, half of the remainder offsets prior losses, the rest is dividend by shares. It needs the AGM
  resolution number and locks the year's months.

## Licence modules — reused from PSEM (read 2026-11-15)
Source: `Pharmacy Stock & Expiry Manager Pro/excel-client/vba-source/modLicense.bas` (v1.2), its
`tools/Build-Workbook.ps1`, `Build_Customer_Release.bat`, `license-platform/api-docs/API.md`, `Api.php`,
`LicenseService.php`, `Core.php`.

PSEM keeps all licence code in one module. It is split here, code unchanged, so every GeckoX Excel
product shares the same files (kit `core/vba`):

| Kit module | From PSEM | Changes |
|---|---|---|
| modGxCrypto | device key (NCrypt), SHA-256, ECDSA verify (BCrypt), DPAPI, base64url, Crockford base32, UTC clock | key name and DPAPI entropy are parameters; **added** `GxRandomBytes` (BCryptGenRandom) and `GxUtf8Bytes` — PSEM has neither and Samiti needs them for password salts and Bangla text |
| modGxHttp | ApiCall (MSXML2.ServerXMLHTTP 6.0 = WinHTTP), JSON encoder/parser | base URL and User-Agent are parameters; reply carries `_http` and `_retry_after` |
| modLicense | state machine, challenge/sign/call, token checks, state file | see below |

Brief items that differ from PSEM, and what was done:
- **modJson / VBA-JSON:** PSEM uses its own small JSON parser, not VBA-JSON. Reused as is (no MIT header needed).
- **Private key location:** PSEM stores the device key in Windows CNG key storage (non-exportable,
  per Windows user), not a DPAPI file in %APPDATA%. That is stronger than the brief's plan, and it
  keeps all products identical, so it was kept. The token state file is DPAPI-protected (CurrentUser)
  in `%LOCALAPPDATA%\GeckoX\SAMITIPRO\license.dat` (PSEM uses LOCALAPPDATA; Roaming AppData
  would carry a device-bound token to other PCs).
- **Refresh:** the server's `/license/refresh` checks the signature with action `verify`; signing
  `refresh` would fail. The client calls `/license/verify`, like PSEM.
- **No dev bypass:** PSEM treats an unconfigured build as "development, no enforcement". Samiti does
  not: an unconfigured build is NOT ACTIVATED. Every build gets the server URL + keys.
- **Read-only instead of deleting the token:** for suspended/revoked/expired/trial ended/converted,
  PSEM deletes the state; Samiti keeps it and goes READ-ONLY (view/print/export/backup on), as the brief requires.
- **Added:** NONCE_INVALID single retry, RATE_LIMITED wait, clock rollback held until next online
  check, token copy in VeryHidden `syLic`, key ending (last 4) stored, Bangla messages per error code.
- **Signed message, token header and claims** are unchanged: `PSEM-DEVICE-V1|<action>|<nonce>|<device_id>`,
  JWS `typ` `PSEM-LT`, claims `ver tid lic prd typ st dev pol iat vat exp per off vint cust phm maxd actd act upd sup`.
  `phm` holds the customer's organisation (society) name on this server.

Build (PSEM pattern): `Build-Workbook.ps1 -ServerUrl https://license.geckox.net -PublicKey "kid:key[;kid2:key]"`
stages the modules, replaces `@@SERVER_URL@@` / `@@SIGNING_KEYS@@` in modLicense, refuses to build
if a placeholder remains, and leaves test modules out of non-dev builds.

## Build on Windows (from the kit folder)
Double-click in the kit folder:
```
Dev_Build_SamityXPro.bat       dev build + in-Excel tests -> SamityXPro\Dev\SamityX Pro_v<ver>_dev.xlsm, SamityXPro\Dev\SamityX Pro_test-results.txt
Demo_Build_SamityXPro.bat      demo copy with sample data -> SamityXPro\Demo\SamityX Pro_v<ver>_demo.xlsm
Release_Build_SamityXPro.bat   customer release + demo (server and keys from product.json / build\trusted_keys.txt)
```
`build\Build_Customer_Release.bat SamityXPro` asks for a new server address or keys (key rotation).

Posting tests and demo data need a writable licence on the build PC. The activation is kept per
Windows user, so every build is activated. A **trial** token allows only a short time without an
online check: if the build log shows the posting tests skipped (115 instead of 136 tests) or
"skipped: activate a trial key", open any SamityXPro file once (it checks online), close it, build again.

## Results of the first Windows build (2026-11-16, Excel 16.0 build 20326, 64-bit)
- Dev build 136/136 in-Excel tests passed, incl. all posting scenarios. Release compiles without the
  test modules. Trial activation against admin.shebafile.com works (after the Hostinger CDN was
  turned off for that site; its bot check returned HTML/403 to Excel, now reported as SERVER_BLOCKED).
- Speed: a password Protect/Unprotect costs ~0.17 s in Excel and table resize needs an unprotected
  sheet. Sheets are now unprotected once per operation and protected again when Excel is idle
  (core `Sheet_ProtectLater`, flushed before save/close/backup). One receipt 2.9 s → about 1 s;
  demo data 94 s → 7 s. `Perf_Post` (Alt+F8, on a copy of a dev build) measures it.
- Walk-through fixes: bill late fee included in the amount offered on the collection screen; member
  lookup by short number and by name; receipt line labels for principal / service charge / penalty /
  late fee; report text columns keep leading zeros; forms keep a margin around their controls; home
  caption below the KPI cards.

## Before shipping a release file
1. `Release_Build_SamityXPro.bat`.
2. Open `SamityXPro\Release\v<ver>\SamityX Pro_v<ver>.xlsm`, Alt+F11 › Tools › VBAProject Properties › Protection ›
   "Lock project for viewing" + password, save, close (Excel has no API for this). Same for the demo file.
3. Still open (see docs/Test_Checklist.md): a real second PC for C7 (replacement code) and C8
   (restored backup stays read-only until checked online). 32-bit Excel (B2) is out of scope.

## Second walk-through (2026-11-16 afternoon) — every screen used once in the demo file
Colony billing, trader entry sheet, exit settlement, salary, year end + dividends + AGM pack, backup,
CSV export, restore, roles (collector) — all work. Fixed on the way: closed-year I&E showed zero income,
dividends to savings stopped at a former member, settlement left a late fee unpaid, per-line bill
numbers, CSV export no longer contains password hashes, a pending timer made Excel reopen the file
after closing, faded home tiles for actions the user cannot use, Bangla tab captions, salary headings.
After the fixes: dev build 136/136 tests, release + demo rebuilt (demo now has 2 staff), closing the
file no longer reopens it.

## Licence, performance and role tests (2026-11-16 evening)
- C3 check / deactivate / reactivate, C4 suspend → read-only (data, reports, backup available) → restore,
  C5 offline trial → read-only → online, C6 clock rollback: all pass against admin.shebafile.com.
  Fix: modLicense re-evaluates at once when the clock moves back (was up to 15 minutes later).
  The dev trial key was replaced on the dashboard (approved by the owner); it is not stored in the repo.
- B6 Perf_Run (2,000 members, 200,000 savings transactions): read 0.70 s, balance 1.04 s, grand total
  2.13 s, search 0.03 s, trial balance 0.91 s. Postings on that data stay under 0.4 s.
- Viewer role: only view/reports; Save and Settle refused with a Bangla message. Deceased settlement sets
  status মৃত (tested on a member with zero balances; the nominee payee is set in Mem_Settle).
- After the fix: dev build 136/136, release + demo rebuilt.
- Docs: User_Guide_bn.md (user manual) and Developer_Setup_bn.md (setup, build, release).

## Sign-up, remembered login, both languages, print freeze (2026-11-18, kit 1.1.0)
- No default user. The first start shows `frmSignUp` (core); the owner's account is the Admin.
  The dev / demo / release builds therefore contain no user at all.
- The login is remembered per PC and Windows user (`session.dat` in `%LOCALAPPDATA%\GeckoX\SAMITIPRO`,
  DPAPI). Setting `SessionHours` (Settings › System) limits it, 24 h by default, 0 = unlimited.
  Explicit Log out, a password change and another PC all ask for the password again.
- Tabs and captions follow the language (`Lang_ApplySheets`). Data sheets now show, above each
  table, a caption row (row 3) and the table name (row 2); row 4 keeps the field names the code uses.
- The print freeze came from `PrintPreview` (and report rendering) running inside a form's button
  handler while that form, or the form below it (login, member), was still loaded. Such steps now go
  through `UI_Defer` and run after the launcher has unloaded the last form.
- Not yet run in Excel: D12–D17 in docs/Test_Checklist.md. Build with Dev_Build_SamityXPro.bat
  (core tests now include sign-up refusals, sheet captions and the deferred queue).

## 1.7.0 — dashboard, responsive Home, branding (2026-11-18, kit 1.2.0)
- Empty charts: hidden source columns (PlotVisibleOnly was on) and series guessed from an empty range.
  Fixed in Dash_Build / Dash_Refresh; Test_Dashboard checks it.
- Home is laid out from the window width (Home_Layout → App_HomeLayout → Dash_Layout). Preview of the
  rules at 1366x768 and 1920x1080 checked for overflow before the build; verify D18–D22 in Excel.
- Logo: `products/SamityXPro/assets/logo.png` (SamityX, cropped, 900x226, transparent). The logo is
  fixed (no click action, locked on the protected sheet); to change it replace the file and rebuild. The header is navy so a white logo stays visible.
- Version 1.7.0 in product.json / VERSION: output files are now SamityX Pro_v1.7.0_*.xlsm; raise
  "Current version" on the licence dashboard to 1.7.0 too.

## v1.8.0 (2026-11-22) — micro-credit upgrade (schema 2, kit 1.3.0)
New modules: `modPartners`, `modFund` (insurance fund, death adjustment), `modField` (officers, due rows,
targets, follow-up), `modWorkflow` (approvals), `modDashData` (one-pass ledger figures + full dashboard
report), `modReports2` (v1.8 reports), `modMigrate` (schema 1 → 2 defaults). New forms: `frmApprovals`,
`frmTransfer`; `frmLoanApply`, `frmLoanDisburse`, `frmSavings`, `frmSalary`, `frmCollect`, `frmMember`
extended. 13 new tables, columns appended to 8 tables, 17 settings, 9 accounts, 34 account roles.

Rules kept: every money movement is a voucher (`Post_Voucher`); posted partner / fund / advance rows are
voided with a reversing voucher, never edited; account numbers come from `tblAccountMap` (`Acc_For`);
rates, fees, days, limits from Settings. Released products keep RateBasis Annual and InterestFirst, so
schedules and figures of existing data do not change.

Restore: `id_lock.json` freezes released setting / list IDs (new ones 9xx); core merges config tables
by natural key (`App_MergeKeyCols`). After restore `App_Migrate 1` → `Mig_V2` fills the new columns in
one block per table.

To do on the build PC: `Dev_Build_SamityXPro.bat` (tests incl. `Test_Acceptance`), then Perf_Run on a copy,
then `Release_Build_SamityXPro.bat`; lock the VBA project of release and demo (manual, as before);
raise "Current version" to 1.8.0 on the licence dashboard. See Test_Checklist section D.

## v1.8.1 (2026-11-22) — feature recheck + 1366x768 readability (kit 1.3.1)
Forms were measured against a 1366x768 screen (work area about 540 pt high at 100% scaling): every form
is now ≤ 540 pt high, so `UI_FitToScreen` no longer zooms them down. Positions only changed (no control
renamed, added or removed). Home: 5 new KPI ids (`cash`, `bank`, `dps`, `fdr`, `disbursedall`) in
`Dash_KpiIds` / `AllKpiIds`; `Dash_Build` must run again (a rebuild does it). Account 5113 added to
`ACCOUNTS_V2` (A9010). Raise "Current version" to 1.8.1 on the licence dashboard. Checklist section E.

## v1.9.0 (2026-11-22) — loan application parties (schema 3, kit 1.3.2)
`modLoans`: `Loan_GuarantorsNeeded`, `Loan_CheckGuarantor`, `Loan_CheckReference`, `Loan_CheckParties`
(out param `where` = tab to open), `Loan_SaveParties`, `Loan_ApplyWithParties`, `Loan_Parties`,
`Loan_PartyName`, `Loan_ReferenceCount`, `Loan_RefsNeeded`; `Loan_Approve` uses the same minimums.
`modReports2`: `Rpt_LoanPartyTables` (agreement + loan card), `R_LoanParties` (report LOANPARTY).
`modMigrate`: `Mig_V3` (GuarantorNo), `Mig_FreeTextAddresses`. `frmLoanApply`: guarantor 1 controls keep
their names (txtGMember … txtGAddr); new G2 / R1 / R2 controls, tab buttons, chkG2; lstG lists the saved
parties; btnAddG now saves the parties of an open application. Checklist section F.

## v1.9.1 (2026-11-22) — new licence server
Licence server is now `https://license.geckox.net` (product.json `serverUrl`; was admin.shebafile.com).
Builds read it from product.json, so a plain `Dev_Build` / `Release_Build` is enough. The signing key(s)
must be the same as on the new server. Support e-mail everywhere: support@geckox.net.

## v1.10.0 (2026-11-24) — FDR life cycle, free-text collection route (schema 3, kit 1.3.3)
`modSavings`: `Sav_ProfitUnpaid`, `Sav_Principal`, `Sav_WithdrawLimit`, `Fdr_CycleMonths`, `Fdr_CycleCount`,
`Fdr_CycleLen`, `Fdr_CycleEnd`, `Fdr_CycleProfit`, `Fdr_PeriodProfit`, `Fdr_TermProfit`, `Fdr_PostedCycles`,
`Fdr_NextCycleDate`, `Fdr_AccrueOne`, `Fdr_Accrue`, `Fdr_AutoRun` (once a day, from `App_OnLogin` /
`App_DashboardRefresh`); `Sav_Withdraw` has optional `fullPayout` (FDR: without it = profit payout only);
TxnType `ProfitPay`; account status `Matured`. `modReports2`: `R_FdrMonth` (report FDRMONTH).
`modMembers`: `Mem_AreaFind`, `Mem_AreaEnsure`, `Mem_AreaName`; `Mem_Save` optional `areaText`.
`frmSavings`: `txtTenure` → `cboTenure` (editable list FdrTenure), `lblFdrMonth`; `frmMember`: the AreaID
combo is editable (`SetupAreaBox`). Checklist section H.

## v1.11.0 (2026-11-24) — easy data entry (schema 3, kit 1.3.3)
New `modEasy`: `Easy_TypeBox` (combo Style 0, MatchEntry none), `Easy_Fill`, `Easy_Label`, `Easy_Resolve`
(picked item or typed name → `Mem_AreaEnsure` / `Staff_Ensure` / `Unit_Ensure`), `Easy_Clean`, `Easy_LastRate`.
`frmMember`: 3 tabs (pgBasic / pgMore / pgStatus), form 980 wide, two-column main tab, "paid today" boxes
built at run time (`BuildPayBox`, `TakePayment` → one `Rcpt_Post`). `frmCollect`: `mEdit` (click to change),
`cboLineRef_Change` due amounts, `NEW:Voluntary` line opens the account on save. `frmSavings`: `chkDepositNow`.
`frmLoanApply`: `chkApproveNow` / `txtResNow` → `ApproveAndDisburse`. `frmTransfer`: "To" type-or-pick.
Test `Test_Easy`. Checklist section I.

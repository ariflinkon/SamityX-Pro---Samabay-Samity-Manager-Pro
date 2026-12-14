# SamityX Pro — test checklist

Status key: ✅ passed · ◐ partly · ⬜ not run yet · ❌ failed · — out of scope.
The automated results come from `python tools/kit.py all SamityXPro`. Excel results: first Windows
build on 2026-11-16 (`Dev_Build_SamityXPro.bat`). Rows marked ⬜ need an activated (trial) licence.

## A. Automated, outside Excel
| # | Check | Status |
|---|---|---|
| A1 | Lint: ASCII VBA, Option Explicit, no duplicate modules/publics, every called procedure exists | ✅ |
| A2 | Every string key used exists in bn + en (997 keys); every TF() passes enough values | ✅ |
| A3 | Ribbon: generated XML is well-formed, all callbacks exist, every id has a label | ✅ |
| A4 | Core reference tests (money rounding, Indian grouping, Bangla digits, amount in words, dates, FY, SHA-256, base32, ECDSA, device ID) | ✅ 31/31 |
| A5 | Samiti reference tests: flat / declining / weekly schedules, last instalment absorbs rounding, s.34 allocation + loss offset cap | ✅ 19/19 |
| A6 | Template product: `kit.py new` + `kit.py all` passes | ✅ |
| A7 | VBA compiler rules (tools/vbacheck.py): no names hiding VBA/project functions, balanced blocks, argument counts, every variable declared, declarations before procedures | ✅ |

## B. Build (Windows, Excel 2016+)
| # | Check | Status |
|---|---|---|
| B1 | Dev build finishes, VBA compiles (Debug › Compile) with no error, 64-bit Excel | ✅ 2026-11-16, Excel 16.0 build 20326 (64-bit) |
| B2 | Same on 32-bit Excel | — not tested (out of scope by decision 2026-11-16) |
| B3 | Customer release has no test/demo/build modules and no placeholders | ✅ 2026-11-16 `Release_Build_SamityXPro.bat`: release + demo built, release compiles (Debug › Compile) without the test modules |
| B4 | In-Excel tests (`dist\test-results.txt`): shared vectors, data, security, audit, licence plumbing, Samiti maths | ✅ 136 passed, 0 failed (with B5) |
| B5 | Posting scenarios (with trial key): receipt → shares/savings/admission, trial balance balanced, unbalanced voucher refused, loan apply → approve → disburse → pay → void restores, bills never twice, late bill cleared by the offered amount, every posted code has a label, sheets protected again, diagnostics all OK | ✅ 2026-11-16 (the trial token allows only a short time offline: open any build once before a dev build, or the posting tests are skipped) |
| B6 | Perf_Run: 2,000 members + 200,000 savings txns; balance / search / trial balance timings recorded | ✅ 2026-11-16: 2,000 members 0.6 s; 200k txns 22.9 s; read table 0.70 s; account balance 1.04 s; grand total 2.13 s; member search 0.03 s; trial balance 0.91 s. Perf_Post on that data: receipt 0.39 s, member save 0.25 s |
| B7 | Perf_Post (single postings): before the fix one receipt took 2.9 s, because every row appended re-protected the sheet (password Protect ≈ 0.17 s each). Now each sheet is unprotected once and protected again when Excel is idle: demo data 94 s → 7 s | ✅ |

## C. Licence (against admin.shebafile.com)
| # | Check | Status |
|---|---|---|
| C1 | Fresh file shows NOT ACTIVATED; only licence screen works | ✅ licence screen opens, device ID created (CNG key) |
| C2 | Activate with SMT trial key → TRIAL, all write buttons on | ✅ 2026-11-16 after the Hostinger CDN was turned off for admin.shebafile.com (its "Checking your browser" page had blocked Excel with HTTP 403; now reported as SERVER_BLOCKED) |
| C3 | Check now; deactivate; reactivate | ✅ dashboard shows the device deactivated; reactivated with the trial key → TRIAL 1/1 |
| C4 | Suspend on dashboard → READ-ONLY after check; view/print/PDF/CSV/backup still work; nothing hidden | ✅ Bangla reason shown; reports, backup and data available, write tiles faded; Restore on dashboard → TRIAL |
| C5 | Offline beyond grace → READ-ONLY; online again → ACTIVE | ✅ with GxTestClockAhead 2 (trial needs internet) → READ-ONLY; online check → TRIAL |
| C6 | Clock set back → flagged until next online check | ✅ rollback flag forced an online check on reopen. Fixed: the 15-minute local cache now re-evaluates at once when the clock moves back (modLicense) |
| C7 | Replacement code on a new PC | ◐ deactivate + activate with key works on this PC; a second PC was not available |
| C8 | Restored backup on another PC stays READ-ONLY until online verify | ⬜ needs a second PC (code path covered by lic.r.restored) |

## D. Manual walk-through (Bangla UI)
| # | Check | Status |
|---|---|---|
| D1 | Login admin/admin → forced change → recovery code printed | ⟳ replaced by D12 (no default admin since 2026-11-18) |
| D2 | Bangla shows correctly in forms, message boxes, titles, reports, PDF | ✅ home, KPI cards, forms, messages, receipt, member list, trial balance, PDF export |
| D3 | Language switch bn ↔ en on ribbon, home, forms, reports | ✅ ribbon, voucher and member forms, member statement in English |
| D4 | COLONY: units, bills (2 and 4 per page), late fee, void unpaid bill, dues notice | ✅ never billed twice, 2/4 per page, void with reversing voucher, dues notice, units editor. Fixed: each bill line shows its own bill no. (one no. per head) |
| D5 | TRADER: areas, field entry sheet → receipts | ✅ switched to trader in settings, entry sheet for Block A, 3 receipts posted, status column filled. Fixed: column widths |
| D6 | Member exit settlement (resigned / deceased → nominee) | ✅ deceased (2026-11-16): status set to মৃত and settled, statement printed; the test member had zero balances, so the nominee payment line (payee = nominee) was not exercised with money. Member 0001 (net −11,940) is correctly refused until dues are paid. Resigned member: shares + savings refunded, bill dues collected, statement printed. Fixed: late fee was left as a bill balance; member list refresh |
| D7 | Salary sheet → pay | ✅ staff added, sheet prepared, paid with a deduction. Added column headings; demo data has 2 staff |
| D8 | Year end: compute, post with AGM no., months locked, dividends cash / to savings, AGM pack PDF | ✅ s.34 split, distribution statement, dividends in cash, AGM pack (6 PDFs). Fixed: "to savings" stopped at a member who had left (now skipped, pay in cash); a closed year's I&E and annual statistics showed zero income (closing voucher now left out); AGM pack shows progress |
| D9 | Backup on close, manual backup, restore, CSV export | ✅ Fixed: CSV export no longer writes password / recovery hashes, dates as yyyy-mm-dd; restore picker opens in the backup folder; restore summary fits the screen; a timer pending at close made Excel reopen the file |
| D10 | Roles: collector sees only collection; viewer only reports | ✅ collector: ribbon buttons disabled, other actions refused with a message; home tiles the user cannot use are now faded. Viewer (2026-11-16): new user forced to change temp password; write ribbon buttons and all System items greyed; Save and Settle refused with a Bangla message; reports open |
| D11 | Demo build opens with sample data | ✅ 12 members, 4 loans, bills; KPIs filled; receipt for member 2 posted and printed |
| D12 | New file: sign-up form (no admin/admin) → account created as Admin → recovery code → print preview opens with working buttons, no form left on screen → society settings | open (2026-11-18) |
| D13 | Remembered login: close and reopen → no login form; Home shows "Auto-logout: …"; ribbon Log out → asks, then login form; reopen → login form | open |
| D14 | Session limit: Settings › System › Auto-logout = 1 → after an hour the ribbon greys and the next action asks for login with "session expired"; Unlimited keeps the login; typed value 5 is accepted, 0 / 9999 / "abc" are refused | open |
| D15 | Remembered login does not travel: copy the file to another PC / Windows user → login form; change own password → still logged in on this PC; admin resets another user's password → that user must log in | open |
| D16 | Language bn ↔ en (ribbon, login form, sign-up form, Settings): every tab name, data-sheet title, table and column captions (row above each table), Home KPIs, charts, due list, licence sheet, guide follow; macros still work after the tabs are renamed | open |
| D17 | Print without freeze: collection → receipt → "print now?" → preview buttons work and the collection form is gone; member form → Collect → receipt preview; report picker Print / PDF; recovery code from Users screen prints after that screen is closed; every form closes with Close/Cancel and with X | open |
| D18 | Dashboard charts show data (demo build): 12 months of collection columns + expense line with month labels, ageing bars with values; switch language → titles, legend, months and buckets change | open (2026-11-18) |
| D19 | Home at 1366x768 (125 %) and 1920x1080 (100 %): no sideways scrolling, KPI cards wrap 4+3 / one row, charts stacked / side by side; drag the window narrower and wider → page re-lays out; nothing overlaps | open |
| D20 | Menu tiles show icons in bn and en; greyed tiles for a Viewer; clicking a tile still opens its form | open |
| D21 | Header: no product name text; SamityX logo (smaller) on the right with "Powered by GeckoX Technology · v1.7.0" under it; clicking the logo does nothing and it cannot be moved or deleted. Footer and Help show © GeckoX Technology and support@geckoX.net; File › Info shows Author/Company GeckoX Technology | open |
| D22 | Forms: flat inputs, blue default button, navy header; message boxes titled Information / Warning / …; forms fit a 1366x768 screen | open |


## D. v1.8.0 (2026-11-22) — to run on Windows with Dev_Build_SamityXPro.bat
Outside Excel (this session): `kit.py all SamityXPro` — gen 23 sheets / 46 tables / 52 settings / 124 list
items / 1,738 strings, LINT PASSED (VBA compiler rules incl. argument counts and undeclared names),
core 32/32, Samiti reference 31/31 (term rate, savings split, ratio split, ageing).

| # | Check | Status |
|---|---|---|
| D1 | Dev build compiles (Debug › Compile) with the 9 new modules and 3 new forms | ⬜ |
| D2 | In-Excel tests all pass, incl. `Test_ScheduleV18`, `Test_AccountMap`, `Test_Acceptance` (spec §8 tests 1–9) | ⬜ |
| D3 | Regression (§8 test 10): every test of 1.7.0 still passes (136) | ⬜ |
| D4 | Restore a 1.7.0 file / backup into 1.8.0: same trial balance, same loan / savings balances before and after; new settings, list items (MFI, Pending, DeathAdjusted), accounts 1501 / 2501 / 3401 / 3402 / 4111-4113 / 5111-5112 and account roles present; audit shows "MIGRATE schema 2" | ⬜ |
| D5 | Perf_Run (5,000 members + 100,000 txns): record the new dashboard / ledger-pass timings | ⬜ |
| D6 | Walk-through of the new screens: approvals, transfer, partner transaction (and void), fund adjustment, DPS break, monthly FDR profit, bulk entry with grand total, loan apply with daily / weekly / monthly options | ⬜ |
| D7 | Report picker: officer / group filters and "Save as Excel" on 3 reports; full dashboard prints on A4 landscape | ⬜ |
| D8 | InventoryPro (shares the kit core) still builds: `kit.py all InventoryPro` + its dev build | ⬜ |

## E. v1.8.1 (2026-11-22) — feature recheck and 1366x768
Outside Excel: `kit.py all SamityXPro` — 1,743 strings, LINT PASSED, core 32/32, Samiti 31/31; no form
taller than 540 pt and no overlapping controls (script check).

| # | Check | Status |
|---|---|---|
| E1 | At 1366x768 (100% scaling) every form opens without zoom; Bangla text not clipped in Loan apply, Member, Collect, Savings, Report picker | ⬜ |
| E2 | Home shows 15 cards in 3 even rows; hand cash + bank = the old cash-and-bank figure; DPS / FDR counts match the savings register | ⬜ |
| E3 | Total disbursed card = sum of the Loan disbursement report since the first loan | ⬜ |
| E4 | Full dashboard: expense table lists salary, rent, electricity, entertainment, utilities, other — also at zero | ⬜ |
| E5 | Restore a 1.8.0 backup into 1.8.1: account 5113 added, all balances unchanged | ⬜ |

## F. v1.9.0 (2026-11-22) — guarantors, references, address
Outside Excel: `kit.py all SamityXPro` — 1,788 strings, LINT PASSED, core 32/32, Samiti 31/31.

| # | Check | Status |
|---|---|---|
| F1 | In-Excel tests incl. `Test_LoanParties` pass | ⬜ |
| F2 | Loan apply without guarantor 1 → message, tab "Guarantor 1" opens, no loan row | ⬜ |
| F3 | Apply with guarantor 1 only (guarantor 2 untouched) → saved; with "Add a second guarantor" ticked and filled → both saved | ⬜ |
| F4 | References tab: two references (name, mobile, address) saved; one with only a name → message | ⬜ |
| F5 | Address boxes: type several lines (Enter), Bangla text, any words (e.g. "ওয়ার্ড ৭, বাসা ১২, মিরপুর") — saved and shown as typed in agreement / loan card / register | ⬜ |
| F6 | A member with an old "Applied" loan without guarantors: Find opens it, add guarantor 1, "Save guarantors and references", then approval works | ⬜ |
| F7 | Guarantors and references register → Save as Excel: one row per loan, G1 / G2 / R1 / R2 in their own columns | ⬜ |
| F8 | Restore a 1.8.x backup: old guarantors numbered 1, 2; loans and balances unchanged; audit "MIGRATE schema 3" | ⬜ |
| F9 | Member form address tab: present / permanent address accept free text with Enter; "Area / market (collection route)" is a separate field | ⬜ |

## G. v1.9.1 (2026-11-22) — new licence server
| # | Check | Status |
|---|---|---|
| G1 | Fresh build: Licence › Activate with an SMT key reaches https://license.geckox.net (status Active / Trial) | ⬜ |
| G2 | "Check now" on a file activated against the old server works against the new one | ⬜ |
| G3 | Licence window support line: phone number + support@geckox.net (no shebafile address) | ⬜ |

## H. v1.10.0 (2026-11-24) — FDR life cycle, free-text collection route
Outside Excel: `kit.py all SamityXPro` — 1,813 strings, LINT PASSED, core 32/32, Samiti 49/49.

| # | Check | Status |
|---|---|---|
| H1 | In-Excel tests incl. `Test_FdrMath` and `Test_Fdr` pass | ⬜ |
| H2 | Savings › FDR: term list shows 3 / 6 months and 1–10 years; typing 18 opens an 18-month FDR; maturity date = open + term | ⬜ |
| H3 | 1,00,000 at 12% monthly: preview line says 1,000 per month, total 12,000; quarterly says 3,000 | ⬜ |
| H4 | FDR opened 3+ months back (Admin): after login the FDR shows 3,000 unpaid profit; pressing "This month's FDR profit" again adds nothing | ⬜ |
| H5 | Select the FDR: amount 3,000, button "Pay profit (cash)"; 3,500 refused; 3,000 paid → payment voucher, unpaid 0 | ⬜ |
| H6 | FDR past maturity: status Matured, deposit refused, Break / mature pays principal + unpaid profit, status Closed | ⬜ |
| H7 | Report "This month's FDR profit": credited / paid / unpaid totals match the savings product report for the month | ⬜ |
| H8 | Member form (TRADER / MFI society) › Address and occupation: "Area / market (collection route)" empty for a new member; type "নিউ মার্কেট" → saved; reopen → shown; edit to another name → saved | ⬜ |
| H9 | Typed name appears in the drop-down for the next member, in Masters › Areas, and in the Member list report column | ⬜ |
| H10 | Loan application guarantor / reference address boxes unchanged (free text) | ⬜ |
| H11 | Restore a 1.9.1 backup: balances unchanged; existing FDRs past maturity become Matured; area names of members unchanged | ⬜ |

## I. v1.11.0 (2026-11-24) — easy data entry
Outside Excel: `kit.py all SamityXPro` — LINT PASSED, core 32/32, Samiti 49/49.

| # | Check | Status |
|---|---|---|
| I1 | In-Excel tests incl. `Test_Easy` pass | ⬜ |
| I2 | New member on a fresh file (no staff, no areas): all required fields on the first tab, labels not cut at 1366x768; type a field officer name and an area → saved; both appear in the drop-downs next time | ⬜ |
| I3 | New member with admission fee 100, 2 shares, savings 200 → one receipt 100 + 2×face value + 200; share register and compulsory savings updated | ⬜ |
| I4 | New member with "paid today" empty → old question "receive money now?" | ⬜ |
| I5 | Colony society: type "B-12 Road 3" as flat → unit B-12 / Road 3 created and linked | ⬜ |
| I6 | Collection: click a suggested line, change 500 → 300, Change → same position, total updated; double-click removes | ⬜ |
| I7 | Collection: member without voluntary savings → "New voluntary savings" 1,000 → account opened, receipt shows it | ⬜ |
| I8 | Savings: open FDR 1,00,000 with "first deposit now" → one click gives account + receipt; rate offered next time = last rate | ⬜ |
| I9 | Loan apply as Admin with "Approve and disburse now" + resolution "12/2026" → loan card, status Active; as Collector → application saved, message about rights | ⬜ |
| I10 | Field work › Transfer: type a new officer name in "To" → officer added, members moved | ⬜ |

## J. v2.1.0 (2026-12-14) — cash ↔ bank transfer, field approvals, Google Drive backup
Outside Excel: `kit.py all SamityXPro` — LINT PASSED, core 32/32, Samiti 49/49.

| # | Check | Status |
|---|---|---|
| J1 | In-Excel tests incl. `Test_CashTransfer`, `Test_FieldApproval` and the smoke flows "cash to bank" and "field collection approval" pass | ⬜ |
| J2 | Cash → Bank 5,000 with slip no.: one CV- voucher, cash book −5,000, bank book +5,000, trial balance balanced, Home cash / bank cards move, income unchanged | ⬜ |
| J3 | Bank → Cash and bKash → Bank; the same account twice refused; more than the balance asks first; reversal in the voucher screen restores both books | ⬜ |
| J4 | Sign in as a Collector: one-member collection → "Pending" message, no receipt printed, Home figures unchanged; bulk sheet rows marked "Waiting for approval" and not sent twice | ⬜ |
| J5 | Sign in as Admin: Approvals lists the field collections with who sent them; click one → lines; correct 300 → 350 with a reason → audit log has old → new; approve → receipt on the collection date, Home updated; another rejected with a reason → no voucher | ⬜ |
| J6 | "Approve all collections" asks once with count and total; the red "field n" on the Home card disappears | ⬜ |
| J7 | Accountant cannot approve a field collection (clear message); with FieldApprovalAccountant on, an Accountant's collection waits too | ⬜ |
| J8 | Google Drive: connect with a test Gmail (licence server with Google keys), Check connection → Gmail shown; Back up now → file in "SamityX Pro Backups"; Home line green | ⬜ |
| J9 | Daily backup: next day sign in → backup ~20 s later without a message; no internet → status line shows the reason, next start retries; closing within 20 s does not reopen Excel | ⬜ |
| J10 | Keep count 3 → only the newest 3 backups stay in Drive; Disconnect → status "not connected", Drive files stay | ⬜ |

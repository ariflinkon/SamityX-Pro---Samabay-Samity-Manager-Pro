# GeckoX License Dashboard — Admin → Products → Register product

**Status:** registered on 16-11-2026 (code SAMITIPRO, prefix SMT, v0.1.0, 1 device, 15 days offline,
12 months updates, trial 1 device, trials 24 h / 72 h / 7 days, default 7 days, Kind: Device (API v1)).
Developer trial LIC-5QADVQ4284 (7 days) was issued to customer "Arif" for testing the dev build.

Field labels below are the ones on the dashboard form (from `license-platform/server/app/Admin.php`,
PSEM v1.2 source). Please check them against the live dashboard (package 1.2.0).

| Dashboard field | Enter | Note |
|---|---|---|
| Product code (fixed after creation) | `SAMITIPRO` | must match `PRODUCT_CODE` in modLicense |
| License key prefix | `SMT` | keys look like `GXT-SMT-XXXX-XXXX-…` |
| Product name | `SamityX Pro` | |
| Current version | `1.7.0` (raise at each release; was 0.1.0 at registration) | update it on the dashboard to match the workbook (sent as app_version) |
| Status | Active | |
| Default device limit (1-10) | `1` | |
| Offline grace (days) | `15` | trials never get offline grace on this server (only a retry window) |
| Update entitlement (months) | `12` | applies to lifetime; term licences end with their period |
| Trial device limit | `1` | |
| Permitted trial durations | tick **7 days** (optionally 72 hours) | see gap below |
| Default trial duration | 7 days | |
| Description | Cooperative society management (Excel) | |

Term lengths (1/3/6/12/24 months) are chosen per licence when issuing it, not on the product form.

## Gaps between the brief and the dashboard
1. **14-day trial is not possible.** The dashboard only offers 24 hours, 72 hours and 7 days (fixed
   checkboxes, validated on save). A 14-day trial needs a server change (add 20160 minutes to the
   allowed list in `Admin.php` and `LicenseService.php`).
2. **"Kind"** now exists on the form (Device API v1 / Server-installed API v2): SAMITIPRO uses Device (API v1).
3. **Bangla error messages:** the server returns `error.message` (English) only, no `message_bn`.
   The workbook shows its own Bangla text per error code (tblLang `lic.err.<CODE>`) and will use
   `message_bn` automatically if the server adds it later.
4. **Retry-After:** the server sends no `Retry-After` header on `RATE_LIMITED`; the workbook waits
   60 seconds in that case and would honour the header if added.

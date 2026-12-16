# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A single-page React app ("Spa Daily Sheet") used by a Hawaii spa/salon to run its daily
operations sheet: therapist schedule, appointments, retail sales, deposits, ticket-package
purchases, staff purchases (社販), refunds, payroll, and monthly sales reporting. Data is
synced from Square (bookings + gift card activity) and persisted per day in a shared Upstash
Redis store, so the same data shows up on every computer the site is opened from (previously
`localStorage`-only, which kept each browser's data separate — see "Data model and persistence").

## Commands

- `npm run dev` — start Vite dev server (includes dev-only Square API middleware, see below)
- `npm run build` — production build
- `npm run lint` — ESLint
- `npm run preview` — preview a production build locally

There is no test suite configured in this repo.

## Environment

Copy `.env.example` to `.env` and set:
- `SQUARE_ACCESS_TOKEN` / `SQUARE_LOCATION_ID` — Square Developer Dashboard credentials, kept server-side only
- `VITE_MANAGER_PIN` — PIN required to unlock a "確定済み" (locked/submitted) day's sheet
- `VITE_APP_PASSWORD` — optional shared password gate (`src/App.jsx`) for when the app is hosted publicly; skipped entirely if unset (local dev). Doubles as the shared-secret header for the cloud data API (see below) — also skipped if unset.
- `KV_REST_API_URL` / `KV_REST_API_TOKEN` — Upstash Redis REST credentials (Vercel Storage integration); copy these by hand from the Vercel dashboard, since Vercel only auto-injects them into deployed environments, not local `.env`
- `GMAIL_USER` / `GMAIL_APP_PASSWORD` — salon Gmail account + Google App Password used to save the automatic sales-report draft (see "Sales-report Gmail draft on lock"); also set in Vercel's env vars (Production). `REPORT_EMAIL_TO` optionally overrides the recipients.

## Architecture

### Square API proxy (dual implementation)

Square API calls must not expose `SQUARE_ACCESS_TOKEN` to the browser, so every Square
integration is implemented **twice** with matching logic:
- `vite.config.js` — Vite dev-server middleware (`squareGiftCardApi`, `squareBookingsApi`), used by `npm run dev`
- `api/giftcard-activities.js`, `api/square-bookings.js` — Vercel serverless functions, used in production

When changing how a Square call works (date range, response shape, filtering, etc.), update
**both** the middleware in `vite.config.js` and the matching file in `api/`, or dev and prod
will silently diverge. Both compute the day boundary as Hawaii time (`UTC-10`, no DST) rather
than using `Intl`/local time.

`squareBookingsApi` hardcodes a `TEAM_MEMBER_MAP` (Square team member ID → therapist first
name) — this must be updated by hand if staff change or Square IDs are regenerated.

### Data model and persistence

Almost the entire app lives in `src/spa-daily-sheet.jsx` (~5200 lines, one file). There is no
router:
- One day's full state (`appointments`, `retails`, `deposits`, `ticketPurchases`,
  `staffPurchases`, `refunds`, `forgottenTips`, `locked`, `workingStaff`) is one JSON blob keyed
  by date (`YYYY-MM-DD`) in a shared Upstash Redis store (`api/_lib/dayDataStore.js`) — reached
  through `apiFetch()` calls to `/api/day-data` etc., never `localStorage` directly. This used to
  be `localStorage`-only (one key per browser), which meant data entered on one computer never
  appeared on another; moving it server-side fixed that. Any change to the per-day shape must
  stay backward-compatible with already-saved days' JSON, or aggregate views (and old data) will
  break silently — same constraint as before, just against Redis blobs instead of localStorage.
- The monthly sales report (`exportSalesReportXlsx`) and `PayrollTab` both fetch every day in
  their target range in one call to `/api/day-data-range` (bounded `MGET`, not a per-day
  round trip) — there is no separate aggregate store.
- A deposit/gift-card prepayment can be recorded on one day for an appointment on a different
  (often future) day, so finding "deposits for date X" or "this client's deposit history" needs
  to scan every day ever saved — `/api/deposits` (`mode=date|client`) does this server-side via
  Redis `SCAN`, deliberately unbounded (data volume is tiny for a single small spa; a lookback
  window would silently drop older deposits with no error).
- `📤 Backup Data` downloads the full store as one JSON file (`/api/export-all`). Restoring
  (from that file via `/api/import-all`, or from an automatic snapshot via
  `/api/auto-backup-restore`) is deliberately **not** a button anymore — a full-store restore
  overwrites everything, so it's done by calling those endpoints directly. They have no UI
  caller but are the emergency recovery path, so don't delete them as "unused".
- Every `/api/*` day-data endpoint checks a shared-secret header against `VITE_APP_PASSWORD`
  (`checkAuth` in `dayDataStore.js`) — skipped if unset, same as the client-side password gate.
- Excel export uses `xlsx` (SheetJS).

### Automatic daily backup

A Vercel Cron job (`vercel.json`, `0 13 * * *` = 3am Hawaii time, safely after closing) hits
`/api/auto-backup` once a day, which snapshots every saved day (same data `/api/export-all`
would return) under its own Redis key (`auto-backup-YYYY-MM-DD`, separate from the day-sheet
keys themselves so an accidental delete/overwrite of a day via the app can't also wipe out its
backup) and prunes anything older than the most recent 30 snapshots. This exists so a day's data
can be recovered even if nobody remembered to click the manual backup button. `/api/auto-backup`
optionally checks a `CRON_SECRET` bearer token (set in Vercel's env vars; skipped if unset) to
confirm the request actually came from Vercel's scheduler — Cron jobs don't run under `vite dev`,
so `saveAutoBackup()` must be triggered manually in local dev. `/api/auto-backup-list` lists
available snapshot dates and `/api/auto-backup-restore` restores the full store to one via
`setDays()` — the same bulk-upsert helper `import-all` uses (no UI for either; see above).

### Sales-report Gmail draft on lock

Locking a day (`handleLockToggle` → `createSalesReportDraft` in `spa-daily-sheet.jsx`) builds
that day's 売上報告 email in the browser (`src/lib/salesReportEmail.js`: day breakdown,
month-to-date 累計, gift-card ※ notes — numbers from `computeDayTotals`, same as the Excel
export) plus the monthly Excel (`buildSalesReportXlsx`, the same file as ⬇️ Download Excel), and
POSTs both to `/api/sales-report-draft`. The server saves it to the salon Gmail's **Drafts**
via IMAP + App Password (`api/_lib/gmailDraft.js`) — it is never sent; the owner reviews and
presses Send. Re-locking only drafts again if the day's numbers changed: a fingerprint of the
day's figures is kept under its own Redis key (`report-draft-YYYY-MM-DD`, outside the
`spa-sheet-*` prefix so export/backup scans never see it). A draft failure only shows a toast;
it never undoes the lock.

### Square check before lock

A day with any appointment card that has no amounts entered (price, tip, package and new-ticket
amount all 0) can't be locked at all, and there is no PIN override. Such a card is a Square-synced
booking that either someone forgot to enter or that was cancelled and left on the sheet, and it
still counts as a client. The card has to be filled in or deleted. Square's "Appointment
Verification" item ($0, 5 min) must stay bookable online, because phone clients book it to leave a
card number. `fetchSquare` therefore never puts such a booking on the sheet.

A day can only be locked once it matches Square (`checkSquareBeforeLock` in
`spa-daily-sheet.jsx`): locking first calls `/api/square-payments` and requires all of
`squareReconcileRows` (cash total, card total, cash tip, card tip) to match. The 🔍 Square
Reconcile panel shows the same rows. Square gift card redemptions count as card payments on
Square's side but are never revenue on the sheet (`giftCardUsed`), so the API also returns
`giftCardTotal`/`giftCardTip` (card brand `SQUARE_GIFT_CARD`), and these are subtracted from
Square's card figures before comparing. A genuine exception can still be locked with the manager
PIN: for example, a refund of an earlier day's sale, which Square nets against the original day,
or Square being unreachable.

### Gift card sales: 🎁 Gift Card Sync only

A gift card sold in the shop or online gets onto the sheet only through 🎁 Gift Card Sync
(`syncOnlineGiftCards` → `/api/giftcard-activities` → `api/_lib/giftCardSales.js`), as a
`giftcard` deposit. That is what the sales report and the Square check count. The sync takes new
cards and reloads of existing cards, records the amount **paid** (after a gift card discount, e.g.
$180 for a $200 card in the 11/27–11/30/2026 10% off), and skips refunded sales. The old
"🎁 Gift Card Purchase" tag inside an appointment card is retired (owner, 2026-11-29). It was
never counted in the report or the Square check, only in the on-screen totals, where it showed
the sale twice. Old cards still show it.

A ticket bought with a gift card is entered with payment method "🎁 Gift Card" (`giftcard`, on the
inline new-ticket purchase and the standalone ticket purchase section). It counts as a ticket sale
(stats, incentive) but not as money in, since the gift card sale already did. A same-day ticket
paid by gift card uses `giftCardUsed` instead.

Gift cards and tips in Square (confirmed on 11/29/2026; owner's rule for staff):
- A tip chosen on the tip screen when **buying** a gift card is charged to the customer's credit
  card. It never goes onto the gift card, and it's computed on the discounted price, so staff get
  less. Staff tap "No Tip" when selling a gift card.
- Normally the client tips on the treatment day. Someone who wants to prepay the tip buys a card
  for treatment + tip (No Tip at purchase). On the treatment day the tip is paid from the card.
- If a tip was already paid at purchase, don't take it again from the card at the treatment
  (11/29/2026: Crystal Zhang's $25.59 tip was taken twice and $25.59 was refunded to the card). A
  tip prepaid for a visit on a later day goes on the day it was paid, as a Forgotten Entry for the
  staff member who'll do that visit.
- Always apply a gift card discount with the discount button. Typing the discounted price leaves
  the card short (11/27/2026: a $131 card sold as $117.90, so $13.10 was paid from a staff tip).

### Vercel Hobby plan: 12-function cap

Vercel's Hobby plan allows at most **12 serverless functions** per deployment, and `api/`
already has exactly 12 route files — adding a 13th fails the deploy. New endpoints must not be
new `api/*.js` files: put the handler under `api/_lib/` and route to it through an existing
function with a `vercel.json` rewrite + `action` query param. `/api/sales-report-draft` works this
way (rewritten to `/api/import-all?action=sales-report-draft` → `api/_lib/salesReportDraftHandler.js`);
the Vite dev middleware still registers the plain path. Production deploys from the `master` branch.

### Cloud data API (dual implementation, shared logic)

Like the Square proxy below, the day-data API exists once as Vite dev middleware
(`vite.config.js`'s `dayDataApi`) and once as Vercel serverless functions (`api/day-data.js`,
`api/day-data-range.js`, `api/deposits.js`, `api/export-all.js`, `api/import-all.js`,
`api/auto-backup.js`, `api/auto-backup-list.js`, `api/auto-backup-restore.js`, plus
`/api/sales-report-draft` via rewrite) — but
unlike Square, the actual Redis logic isn't duplicated: both import the same
`api/_lib/dayDataStore.js` (files under `api/_lib/` are helpers, not routes — Vercel's
zero-config routing skips `_`-prefixed paths). Only the request/response plumbing differs
(manual `url.searchParams`/`res.end(JSON.stringify(...))` in the Vite middleware vs.
`req.query`/`res.status(n).json(...)` in the Vercel functions). `dayDataStore.js`'s Redis client
is lazily constructed on first use, not at module load — under `vite dev`, `vite.config.js`'s
top-level imports run before its `defineConfig` callback calls `loadEnv()` and copies values into
`process.env`, so a module-load-time client would read undefined credentials.

### Pricing and staff capability tables

Near the top of `spa-daily-sheet.jsx` are the tables that drive validation and pricing — these
are the ones most likely to need edits when the business changes menu/pricing/staff:
- `PRICE_TABLE` — per-service `{ body_service, body_tip, cav_service, cav_tip }` (cav = the
  body-contouring machine; `cav_*` is `null` if the service has no machine option)
- `MENU_OPTIONS`, `SQUARE_SERVICES`, `RETAIL_PRODUCTS`
- `TICKET_PACKAGE_PRICES` (ticket package list prices) and `NEW_CLIENT_DISCOUNT` ($20) live in
  `src/lib/ticketPrices.js`, because the incentive script also uses them (reference table, and
  the check that a new client's ticket got the $20 off)
- `CAV_CAPABLE` / `BODY_CAPABLE` / `DUAL_LICENSE` — which therapists can run the cav machine,
  do body massage, or both; used to validate appointment assignments (e.g. a cav service needs
  either a dual-license therapist or a body therapist + a separate cav therapist)
- `THERAPISTS` is the canonical staff list; keep it in sync with `TEAM_MEMBER_MAP` in
  `vite.config.js`/`api/square-bookings.js` when staff change

### Treatment minutes (Maki is paid by the minute)

Maki is on call and is paid by the minutes she actually treated, so a body therapist's saved
`duration` is real money for her. Other staff are paid by the service/tip amounts, so their
minutes don't change their pay. The payroll CSV shows a Minutes column only for Maki.

When a separate therapist runs the machine (cav), the body therapist's minutes are the course
length minus the machine time:

| Course | Machine | Body therapist's minutes |
|---|---|---|
| Weight Loss 75 | 40 | **35** |
| Weight Loss 90 | 40 | **50** |
| Weight Loss 115 | 40 | **75** |
| Improving Posture 60 / 75 | (none) | 60 / 75 |
| Improving Posture 90 | 15 | **75** (90 when the same therapist also runs the machine) |
| Improving Posture 120 | 15 | **105** |

Weight Loss always uses 40 minutes of machine time, whether or not the visit is a ticket.
`saveAppt` forces this rule. A Weight Loss ticket once fell back to the 15-minute default:
10/09/2026 Vickie Miao was saved as Maki 75min instead of 50, and Maki was overpaid 25 minutes.
Any change to how `duration`, `bodyMins` or `cavMins` are saved must keep these numbers. Check
Maki's minutes against this table in every payroll audit.

### Payroll audit (15th and month-end, automatic)

Staff are paid on the 15th and at month-end from the day sheets. Windows Task Scheduler on the
owner's PC (task "DrBody Payroll Audit") runs `payroll-audit-watch.vbs` (no console window) →
`payroll-audit.bat --when-locked` → `scripts/payroll-audit.mjs` every 10 minutes. It does nothing
until the period's last day (the 15th or month-end) is locked, i.e. the day is closed and the sales
report drafted (owner, 2026-11-30; it used to run at a fixed 21:00). Then it runs once and writes
that period's end date to `.payroll-audit-done` (gitignored) so it doesn't run again. If the PC was
off, it runs at the next tick after start-up. Another day in the period that isn't locked yet shows
up as unlocked; re-run the .bat after locking it. It is read-only and writes `給料チェック_<start>_<end>.txt` to the
Desktop, then opens it in Notepad. To run it by hand: `node scripts/payroll-audit.mjs 2026-11-01 2026-11-15`.

Staff are paid their **tips**, not the service amount, so a tip error is a pay error. Maki is
paid by the minute (see "Treatment minutes"). Each check exists because of a real past mistake:

| Check | Real case it came from |
|---|---|
| Sheet vs Square (cash, card, cash tip, card tip) per day | 11/10/2026: a machine slot's cash/card was swapped, off by $52.66 |
| Card for a therapist not ticked in `workingStaff` | 7/28/2026: 7/27's Hiromi cards were copied in, so $53 in tips was paid twice |
| Same card id on two days | the same 7/28 copy (date-switch save race, fixed in ea97b02) |
| Same client + ticket + session number twice | Audrey Sugai IP-90-5 5/5 machine on 9/27 and 10/05 paid Yuka twice |
| Maki's minutes against the "Treatment minutes" table | 7/26 Nozomi Hennessey saved as 100 min (should be 75); 9/27 Jodie Emerson as 90 (should be 60); 10/09 Vickie Miao as 75 (should be 50) |
| Maki's minutes against her Square booking minutes, and Maki bookings with no Maki card | she's paid by the minute, so every minute is checked twice. 11/6/2026 Sandra Ngo was booked 75 and charged 90 (fine, but checked) |
| Weight Loss by a massage-only therapist with no machine therapist | the machine therapist then gets no machine tip |
| `cavTherapist` set but no machine slot, or a $0 machine slot | the machine therapist isn't paid |
| Square retail line items vs sheet retail + 社販 per day | a sale missing from the sheet gives nobody the commission; one rung on the keypad or a non-product item leaves Square stock wrong |
| Retail during a two-therapist visit credited to one person | should it be split? (owner's call) |
| Empty $0 card, oversized tip, forgotten tip with no client or date | inflates 客数, or can't be traced later |

Business rules the checks assume (from the owner):
- Weight Loss machine time is always 40 min. A dual-license therapist does the whole course alone.
- IP / Lymphatic 90 and 120 have 15 min of machine time when someone else runs the machine.
- A card with only one staff member on it (no `cavTherapist`) means that person did the whole
  course alone. This holds for every staff member, including massage-only staff (Maki, Hiromi, Aya) on IP / Lymphatic 90 and 120.
  Don't ask about these. Square bookings never show the machine therapist, so the sheet is the only source.
- Two companions sometimes both book Weight Loss at the same time, one with a massage-only
  therapist and one with a machine therapist. The two staff share both clients, and each client's
  card goes to one of them, with no `cavTherapist` (e.g. 11/22/2026 Cynthia Park, Maki 90 min /
  Jennifer Hahn, Betsy 90 min). This is fine, and the audit doesn't flag it.
- Real use (and app-based payroll) started 2026-07-01. June's days are test data.

Already-paid periods are reported and not corrected unless the owner asks. Don't edit locked
days without an explicit go-ahead. When a new kind of payroll mistake is found, add a check to
`payroll-audit.mjs` and a row to the table above. Keep the staff/license arrays at the top of
the script in sync with `THERAPISTS` / `CAV_CAPABLE` / `BODY_CAPABLE` / `DUAL_LICENSE`.

### New-client ticket incentive (November 2026 campaign)

When a new client (`customerType` NL or NT) buys a ticket package, the staff get 5% of the
package price after discounts, tips excluded. If several staff treated that client that day, the
5% is split by each one's minutes across all of that client's cards that day (body, machine,
facial, add-ons). A client who comes back and buys within 30 days of their new-client visit
still counts, and the 5% goes to the staff of that **first** visit, by their minutes that day,
not to whoever treated them on the day they bought (owner, 2026-11-17). Cases the rule can't
see, like a couple sharing one ticket, go in `TICKET_INCENTIVE_CREDITS`. Both callers must pass
days reaching 30 days before the period. The rule and the math live once in `src/lib/ticketIncentive.js`
(`TICKET_INCENTIVE_CAMPAIGNS` turns it on per date range). Two places use it:
- `PayrollTab` adds one 🎫 row per sale to each staff member's payroll, with the split in
  Remarks, plus a Ticket Incentive column in the CSV and Excel. The column only appears for a
  period that overlaps a campaign, so other months keep the layout the office is used to.
- `scripts/ticket-incentive.mjs <start> <end>` writes the summary Excel for the payroll
  office (ゆきさん) to the Desktop.

### Staff practice cards (🧪, `isStaffPractice`)

When staff practice on each other with the ProCell products, they pay $100 for the products.
That money is treatment sales: Square's "ProCell Microchanneling Practice" item is in the Facial
category, and on the sheet it's a treatment card with 🧪 Staff Practice ticked. Such a card is
**not a client**:
- it has no customer type;
- it's left out of 客数 (`computeDayTotals`, the in-app summary), the customer stats, the ticket
  incentive, and `monthly-stats.mjs` visits;
- its minutes are never paid time, so Maki's payroll minutes are 0 for it (owner, 2026-11-16);
- its amount is the shop's sales, not the staff member's own sales: `PayrollTab` shows $0 service
  on its row (and its add-ons) and keeps the amount in the notes, while the sales report and the
  Square check still count it (owner, 2026-12-15).

A model treatment that staff do as training (e.g. ProCell on a model, $125, no tip) is entered
the same way, as a 🧪 card under one of the staff who was working that day; list everyone who
practiced in the client name. Staff who came only for training aren't ticked as working. Don't
enter it as 社販.

Any new place that counts clients or visits must skip `isStaffPractice` too. Before
2026-11-16 this was a 社販 entry ("ProCell Staff"); days saved earlier keep it that way.

### UI structure

`SpaDailySheet` (default export of `spa-daily-sheet.jsx`) is the top-level component with all
top-level state; it renders tabs (schedule/payroll/etc.) and a set of per-record modals
(`ApptModal`, `RetailModal`, `DepositModal`, `TicketPurchaseModal`, `StaffPurchaseModal`,
`RefundModal`) that are opened by setting `editingX` state to a record (or `null` to close).
Each modal owns its own form state and calls `onSave`/`onDelete` back into the parent, which is
what calls `save()` (an async `POST /api/day-data`).

`App.jsx` wraps everything in `PasswordGate`, a client-side-only check against
`VITE_APP_PASSWORD` (a soft deterrent, not real auth — the password ships in the bundle).

## Business facts for sales analysis

The monthly statistics workbook (Desktop `Dr.Body 月次統計.xlsx`, built outside this repo by
`C:\Users\suste\koguchi-auto\monthly-stats.mjs`) ends each month with a written analysis the owner
uses in staff 1-on-1s. Any analysis of this salon's numbers has to take these facts from the owner
into account:
- Every new customer, local or traveler, gets $20 off the first visit. No first visit is at list
  price, so a shift between new travelers and new locals doesn't explain a change in sales.
- Travelers come mostly from the US mainland. Only about 3–5 Japanese customers come a month, so
  Japanese holidays don't explain anything; US holidays (Thanksgiving, Christmas–New Year, spring
  break, summer) do.
- About 40% of visits are ticket sessions (Sep 2026: 102 of 237, Oct 2026: 98 of 235). A ticket
  session fills a slot but its revenue was booked when the ticket was sold, so the month's sales
  depend heavily on how many tickets are *sold* that month (`ticketPurchases`, `newTicket`,
  same-day tickets), and on retail. Oct 2026 fell $5,183 from Sep almost entirely from fewer
  ticket sales (−$3,690) and less retail (−$1,180); the owner confirmed that reading.
- When ticket holders fill the book there is no room for new customers, so the owner lowers the
  Instagram ad spend on purpose. Fewer new customers or lower ad spend can be a deliberate choice,
  not a problem.
- The owner wants each staff member to build their own regulars, so that their bookings don't
  depend on ads or the season. The concrete goal is 2–3 new regulars a month each: clients who ask
  for them, rebook on the spot, or keep coming back. Charging a nomination fee (指名料) is each
  staff member's own choice; some don't want to, and that's fine. Staff comments name one
  strength and one goal each and never blame anyone.
- Travelers almost never come back, so return rates (overall, by staff, by source) count new
  locals only. Target: 40% of new locals come back (4 of 10).
- Aya is the model the owner wants everyone to aim for: she already charges a $10 nomination fee
  and most of her clients ask for her by name. Her new-customer numbers are low because her book is
  filled by her own regulars, so that is a strength, not a gap.
- Whether a weak month comes from the season or from staff skill/service is often unclear; say so
  rather than pick one.
- Sales goal: $50,000 a month, tip-included.

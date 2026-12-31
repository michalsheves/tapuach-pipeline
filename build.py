import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from collections import defaultdict
import csv
import glob
import os
import re  # moved up here Nov 17, 2026 -- the Winter Camp Roster section (below, before the original "import re"
           # further down) needs re.match for _winter_camp_fee_for_grade; the later "import re" is now a harmless
           # no-op re-import, left in place rather than removed to keep this diff minimal.

# All source CSVs (roster/seminar/scholarship snapshots, staged Gmail receipt threads) live here rather than in
# /tmp, since /tmp isn't guaranteed to survive between the daily scheduled refreshes (Aug 28, 2026 -- set up for
# Michal's automated daily run). Refreshing the data just means updating the files in this folder -- roster_refresh
# .csv / seminar_refresh.csv / scholarships_refresh.csv get overwritten in place with the latest pull, and each new
# batch of receipt emails gets saved as its own new thread_<daterange>.csv (never edit or overwrite an existing
# thread_*.csv -- transactions are deduped by Transaction ID when loaded, so old files can just stay put).
DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")

# Snapshot time this report was built, in the org's local (US Eastern) time -- used to timestamp tabs and to judge
# how recent a registration is, not a live clock. Registration/transaction timestamps in the source sheets are
# Eastern time. Computed live (as of Aug 28, 2026, for the daily automated refresh) rather than hardcoded.
from datetime import datetime
from zoneinfo import ZoneInfo
BUILD_DATE = datetime.now(ZoneInfo("America/New_York")).replace(tzinfo=None)
TODAY_STR = BUILD_DATE.strftime("%b %d, %Y")

wb = openpyxl.Workbook()

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(name=FONT, bold=True, size=16, color="1F4E78")
SECTION_FONT = Font(name=FONT, bold=True, size=12, color="1F4E78")
SUB_FONT = Font(name=FONT, size=10, italic=True, color="666666")
BODY_FONT = Font(name=FONT, size=10)
BOLD_FONT = Font(name=FONT, bold=True, size=10)
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")
GREEN_FILL = PatternFill("solid", fgColor="D9EAD3")
RED_FILL = PatternFill("solid", fgColor="F4CCCC")
ORANGE_FILL = PatternFill("solid", fgColor="FCE5CD")
GREY_FILL = PatternFill("solid", fgColor="F3F3F3")
BLUE_FILL = PatternFill("solid", fgColor="CFE2F3")  # algorithmically estimated values (vs. yellow = manual/confirmed)
PURPLE_FILL = PatternFill("solid", fgColor="D9D2E9")  # withdrawal-driven Status overrides on the Signups tab (added Oct 6, 2026)
THIN = Side(style="thin", color="CCCCCC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CURRENCY = '$#,##0.00'

def style_header(ws, row, ncols, start_col=1):
    for c in range(start_col, start_col+ncols):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER

def body_row(ws, row, values, ncols, start_col=1, fills=None):
    for i, v in enumerate(values):
        c = start_col + i
        cell = ws.cell(row=row, column=c, value=v)
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = Alignment(vertical="center", wrap_text=False)
        if fills and i in fills:
            cell.fill = fills[i]

def autofit(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

# =========================================================================
# SHEET 1: Read Me
# =========================================================================
ws = wb.active
ws.title = "Read Me"
ws["B2"] = "Shevet Tapuach -- Payments Tracker"
ws["B2"].font = TITLE_FONT
ws["B3"] = f"Built from Authorize.net receipt emails + the CiviCRM signup roster. Generated Aug 21, 2026; refreshed {TODAY_STR} (this build runs automatically every day)."
ws["B3"].font = SUB_FONT

lines = [
    ("How this sheet is built", "section"),
    ("Every payment your org's payment processor (Authorize.net) emails to tapuach@israelscouts.org / gizbartapuach@israelscouts.org "
     "was pulled from Gmail and logged, one row per transaction, on the Transactions tab. Each one records the amount, date, which "
     "signup it was for (from the receipt's Description field), and the payer's name/email.", "body"),
    ("The Roster tab is a snapshot of 'Yearly Signups for payments' -- a sheet Michal set up with IMPORTRANGE to mirror just the "
     "MembershipReport tab of the main 'Tapuach Yearly Signup 2026-2027' CiviCRM export, pulled at build time. It's used to match a "
     "payment to a specific child by parent email. (Reading the full multi-tab CiviCRM sheet directly proved unreliable -- it has over "
     "a dozen tabs and pulling from it repeatedly dropped or mixed up rows -- so this focused live-linked copy replaced that approach.)", "body"),
    ("The Seminar Roster tab is a snapshot of the similarly-purposed 'Opening Seminar for payments' sheet -- the actual list of kids "
     "registered for the Opening Seminar, with each child's own Participant Fee. Seminar payments are matched against this tab "
     "instead of the main Roster, since it's grade-restricted (10-12 only) and gives an exact per-child fee instead of a guess.", "body"),
    ("The Signups tab groups the raw transactions by (payer + signup) and totals what's been paid so far with a live formula. That's "
     "the view that answers 'who still owes what.'", "body"),
    ("The Scholarships tab is built from Michal's 'Scholarships 2026-2027' sheet (one row per family + event, a % or $ discount off "
     "the normal price). Families are matched by parent name rather than email, and the discounted amount automatically becomes that "
     "family's Expected Total on the Signups tab, so Remaining Balance reflects what they actually owe.", "body"),
    ("The Donations tab lists every Donation Add-on currently logged on the Transactions tab, one row per donation, with the parent's "
     "name and email pulled from the Roster / Seminar Roster (not the raw payer info on the receipt) so it always credits the actual "
     "family on file. Added Sep 4, 2026, per Michal: a storefront order whose item is literally named \"$X Donation\" (a checkout "
     "add-on separate from merchandise) is auto-detected by that item name and logged here too, at whatever amount X is -- it still "
     "shows on Store Purchases as well, since that's genuinely where the payment came through, with a note cross-referencing this tab.",
     "body"),
    ("The Store Purchases tab lists every Tapuach Store (merchandise) charge on its own, since those aren't signup fees and are "
     "otherwise easy to miss mixed in among Annual/Seminar payments on Transactions. Also totaled on the Dashboard. Added Sep 4, "
     "2026, per Michal: it now also includes orders from the new \"Shevet Tapuach\" storefront (a separate platform, Enrollia, "
     "paid via Venmo for now) alongside the older Authorize.net-sourced Tapuach Store charges -- both kinds of charge land in the "
     "same Transactions rows and this same tab, so there's one combined view. The new storefront's order-confirmation emails carry "
     "item-level detail Authorize.net's receipts never did, so this tab gained an Item column (e.g. \"Camp T-Shirt (Size: M * "
     "Color: White)\") and a Participant column (the order's \"For: <name>\" field, when the order was placed on behalf of a "
     "specific child) -- both blank for the older Authorize.net-sourced rows, which never carried that detail. A Participant name "
     "that doesn't match anyone on the Annual or Seminar Roster gets a note flagging it for a spelling check, the same way an "
     "unmatched Venmo signup participant does.", "body"),
    ("The Venmo tab (added Aug 31, 2026, per Michal) lists every Venmo transaction on the org's account since Aug 1, 2026 -- not just "
     "signups, since Venmo is also used day-to-day for unrelated sending/receiving. For each one it shows the other party, the "
     "payer's own comment (or a merchant/event description if they didn't leave one), whether it was incoming or outgoing, and a "
     "signed amount. It's a raw reference ledger and doesn't feed into Signups/Dashboard math -- Venmo signup payments are tracked "
     "separately, see below.", "body"),
    ("Added Aug 31, 2026, per Michal: Venmo signup payments are now tracked on the Transactions tab too. Venmo has no installment "
     "plans (always paid in full) and its automated payment emails carry no participant or event info at all, so instead of trying "
     "to parse that out of Gmail, Michal logs each one herself on a small helper sheet (\"Venmo signups for tracker\": Date, "
     "Participant name, payee name, event, amount). Matched here by the participant's (child's) name against the Roster / Seminar "
     "Roster -- more reliable than trying to match a Venmo display name to a parent -- then merged into Transactions exactly like an "
     "Authorize.net receipt, so it counts toward Signups and Dashboard totals the same way. \"Card / Payment Method\" shows "
     "\"Venmo\" for these rows, and they're exempt from the 2% Authorize.net fee (columns O/P), since Venmo payments never go "
     "through Authorize.net. A participant name that doesn't match anyone on the Roster or Seminar Roster (e.g. a typo) gets "
     "flagged with a note explaining why, rather than silently guessing. One known edge case: a Venmo payment is matched to the "
     "family's Parent 1 email (or Parent 2 if Parent 1 is blank), same as the rest of this sheet's family-level matching -- if that "
     "same family ALSO has an Authorize.net payment for the same signup logged under the other parent's email, the two would show "
     "as two separate Signups rows instead of combining into one family total. Shouldn't come up in the ordinary case (Michal logs "
     "a Venmo entry because that's how the family paid, not as a top-up alongside an existing Authorize.net payment), but worth "
     "knowing about.", "body"),
    ("Added Aug 29, 2026, per Michal: the Reconciliation tab cross-checks Transactions (built from receipt emails) against "
     "Authorize.net's own \"Transaction Detail\" export, which Michal pulls manually from the Authorize.net merchant portal into a "
     "separate Google Sheet (\"Authorize transaction report\") every couple of weeks -- not daily, so it's always somewhat behind. "
     "Any APPROVED transaction in that report (Response Code \"1\") with no matching row on Transactions is a real gap (a receipt "
     "email the Gmail search/parsing missed) and gets listed there for a manual look; a transaction on Transactions with no match "
     "yet in the report is expected (normal lag) and isn't flagged. Revised Oct 5, 2026, per Michal: a declined or errored attempt "
     "(Response Code \"2\"/\"3\") never gets a receipt email at all, since nothing was actually charged -- it still shows up in "
     "Authorize.net's own report, but it correctly has no matching receipt, so it's excluded here rather than flagged as a false "
     "gap. (All 14 \"gaps\" showing before this fix, including the 4 Michal asked about -- Orital Karelic, Gili Sharett, Avishag "
     "Iluz, Amy Nachon -- turned out to be exactly this: a declined attempt, in most cases immediately followed by a successful "
     "retry for the same amount that DOES have a matching receipt.)", "body"),
    ("Added Sep 4, 2026, per Michal: the Payouts tab is a second, different cross-check -- this one from the bank's side rather "
     "than the gateway's. Payments Hub (the org's merchant acquirer/bank processor, separate from Authorize.net the payment "
     "gateway) emails a daily \"Credit/Debit Snapshot\" originally only to tapuach@israelscouts.org; Michal set up a Gmail filter "
     "(Sep 4, 2026) forwarding these to gizbartapuach@israelscouts.org so this pipeline can read them, and separately forwarded "
     "her full backlog back to the start of signups (Aug 10, 2026) so the whole year is covered. Each day's reported Total Batch "
     "Volume is shown next to Authorize.net's own settled-transaction total for that same calendar day (grouped by the Authorize "
     "report's Settlement Date field), but -- after testing this against real overlapping data -- that day-by-day comparison turned "
     "out to be reference only, not a pass/fail: Authorize.net's recorded settlement date routinely lands a day or more off from "
     "the date Payments Hub's batch actually closed once more than one transaction is involved, so a strict same-day match falsely "
     "flagged the large majority of real days as mismatches. What does hold up is a running Cumulative Gap ($ and %) tracked across "
     "the whole overlap window -- it stayed bounded and kept shrinking back down rather than drifting apart (ending around 2.9% of "
     "volume as of the last date both sources cover), which is the actual \"is anything major missing\" signal: a small, "
     "self-correcting gap is normal settlement lag, while a gap that keeps growing and never comes back down would be worth "
     "digging into. Rows beyond the Authorize.net report's own date coverage still show \"Pending\" until Michal refreshes that "
     "sheet. Total Deposit Amount and Month-to-Date Net Deposits (also from the email) are shown for reference only, not forced "
     "into a same-day match either -- real data already shows deposits lag batch volume by an uneven number of days (e.g. Aug 30, "
     "2026 shows $0 deposited that day against $5,420 in batch volume), so a naive same-day \"batch minus fee should equal "
     "deposit\" check would falsely flag every day as a mismatch. Real gaps Michal should check for -- her forwarded backlog is "
     "missing the snapshot email for four calendar days so far, even though every other day in the range (including other "
     "$0-volume days, and every other Sunday) has one: Aug 11, Aug 12, Sep 25, and Nov 1, 2026 (the last two confirmed missing "
     "Nov 19, 2026, per a daily-refresh re-check) -- worth a look in her tapuach inbox (including spam/trash) for those four "
     "dates. Fixed Nov 19, 2026, per Michal: "
     "Payments Hub's own batch/payout figures already have Authorize.net's ~2% processing fee taken out -- that's the real money "
     "that lands in the bank -- so \"Our Authorize.net Total\" (the figure the Cumulative Gap is measured against) now nets that "
     "same ~2% out of our side's gross settled $ too (none on refunds, same carve-out as the Transactions tab's own fee column), "
     "instead of comparing a fee-net bank figure against a gross Authorize.net one. The Cumulative Gap is noticeably smaller and "
     "steadier since this fix, since most of what it used to show was that systematic ~2% fee difference rather than real "
     "settlement lag.", "body"),
    ("Added Sep 11, 2026, per Michal: the Payout by Event tab estimates how much of the actual bank-side payout (Payouts tab) is "
     "attributable to each event -- Annual Membership, Opening Seminar, Tapuach Store -- as a cumulative running total by calendar "
     "month starting August 2026 (each month's row includes everything since Aug 1, not just that month alone). It's an estimate: "
     "Payments Hub's own report has no per-event breakdown, so each event's cumulative Authorize.net-settled dollars (classified by "
     "the Invoice Description field, same ANNUAL/SEMINAR/STORE match used on Transactions) is scaled by the ratio of actual "
     "cumulative bank payout $ to cumulative settled $ over the same window -- the same gap the Payouts tab already tracks as "
     "Cumulative Gap. Scope is Authorize.net-settled activity only: Venmo-paid signups/orders never flow through Payments Hub, so "
     "they have no bank payout record to allocate and aren't represented here, even though they show up elsewhere in this workbook. "
     "A second table below the cumulative one (added Sep 11, 2026, per Michal) shows the same breakdown TRANSPOSED -- one column "
     "per month instead of one row -- with each cell showing that month's OWN isolated activity (not cumulative-to-date), so month-"
     "to-month swings are easy to read across a row instead of having to subtract consecutive rows in the cumulative table.",
     "body"),
    ("Added Nov 19, 2026, per Michal: the Payout by Event tab's cumulative table now also shows a \"Cumulative Donations\" "
     "column -- the running total of Donation Add-ons (see Donations tab) among transactions that have actually settled through "
     "Authorize.net within this tab's own scope. This is a SUBSET already counted inside the per-event Cumulative Settled columns "
     "(a donation folded into, say, a Winter Camp payment is still money settled under Winter Camp), not an addition to the total "
     "-- it's shown separately purely so the running donation total is visible at a glance without cross-referencing the Donations "
     "tab. The month-over-month table below has the same breakdown added as its own row, for the same reason.", "body"),
    ("Also fixed Nov 19, 2026, per Michal, on the Payout by Event tab: Payments Hub's own batch/payout figures already have "
     "Authorize.net's ~2% processing fee taken out -- that's the real money that lands in the bank, not the gross settled amount. "
     "Every \"Cumulative Settled\" and \"Cumulative Donations\" figure on this tab (cumulative table and month-over-month table "
     "alike), and the Allocation Ratio / Est. Payout figures built from them, now net that same ~2% out too (none on refunds, same "
     "carve-out as the Transactions tab's own fee column) -- previously they compared a fee-net bank figure against gross "
     "Authorize.net settled $, which overstated the settled side and skewed the Allocation Ratio and Estimated Payout by roughly "
     "that 2%.", "body"),
    ("Added Aug 28, 2026, per Michal: Annual Membership covers every grade, but the Opening Seminar is grades 10-12 only. A "
     "Scholarships row for the Seminar is only shown if the family either has a kid already registered for it, OR has at least one "
     "kid in grades 10-12 on the Annual Roster who could register later. A family matched on the Annual Roster whose kids are all "
     "younger is dropped from the Scholarships tab entirely for that Seminar row, rather than showing a misleading \"not yet "
     "registered\" note -- they're not a candidate yet, not a missing signup. (A family that can't be found on either roster at all "
     "still shows as \"Not yet registered,\" since there's no way to tell whether they're even eligible.)", "body"),
    ("", "body"),
    ("What you need to do", "section"),
    ("Fill in the yellow 'Expected Total' cells on the Signups tab. This sheet can total up what came in, but only your "
     "system (or you) knows the true agreed total for a family that's mid-installment-plan -- so that one number per row is a manual "
     "entry. A handful are already filled in where the amount matched a known price exactly or an even fraction of one (marked with a note).", "body"),
    ("Check any row flagged [!] in the Review Flag column -- it means no matching child could be found on the roster for that payer at "
     "all. (Matching more than one kid isn't flagged, even though \"Matched Child(ren)\" may list several -- Annual and Seminar totals "
     "are always tracked per family, not per kid, so this workbook's math doesn't depend on knowing which specific kid a payment covers.)", "body"),
    ("", "body"),
    ("Keeping it current", "section"),
    ("This is a snapshot, not a live-syncing sheet -- the tools connected in this session can create a new Google Sheet from scratch, "
     "but can't push incremental edits into this file's cells automatically. Two ways to keep it going:", "body"),
    ("  1)  Ask Claude to 'refresh the payments report' periodically (weekly works well) -- it'll pull new receipt emails since "
     "the last build and hand you an updated version.", "body"),
    ("  2)  Add rows yourself: copy a new Authorize.net receipt's Date / Signup / Amount / Payer Name / Payer Email / Card / Invoice / "
     "Transaction ID into a new row on the Transactions tab (below the existing data, within the shaded area). The Signups and Dashboard "
     "tabs' formulas are sized to the actual data every time this sheet is rebuilt (fixed Sep 13, 2026 -- they used to stop at a fixed "
     "row 200, which silently dropped anything added past that row once the season's real transaction count grew past it), so new rows "
     "within the shaded area are picked up automatically on the next refresh -- you'd just need to fill in the Matched Child(ren) and "
     "Review Flag columns by eye, or ask Claude to do a pass over new rows.", "body"),
    ("", "body"),
    ("Known limitations -- please read", "section"),
    ("An earlier version of this sheet had only captured 18 of the ~81 real receipt emails in the account, because "
     "Gmail groups multiple receipts into one email thread and a quick search only previews the ~5 oldest messages per "
     "thread -- the full thread has to be pulled explicitly to see every message. That's what was missing Boaz Gilad's "
     "Aug 16 payments for Ben Gilad (both Annual and Seminar), which is what surfaced this gap. It's now fixed -- all "
     "81 receipts across the 5 threads in the account as of Aug 21 were retrieved and logged below. If a payment still "
     "seems to be missing, it's worth asking Claude to re-check full thread contents rather than assuming a quick "
     "search caught everything.", "body"),
    ("Noa Reikhav's Annual Membership transactions include an apparent duplicate charge on Aug 17 ($207.15 charged "
     "twice within the same second) followed by a $207.15 refund (Credit) on Aug 19 against one of them. All three "
     "rows are logged as-is on Transactions (the refund as a negative amount) and net out correctly to one real "
     "$207.15 payment on the Signups tab -- see the per-row notes on Transactions.", "body"),
    ("Meital (Yitzhak) Sasson's receipts include an Aug 20 \"Tapuach Store\" merchandise charge ($30.00) mixed in "
     "with her Annual and Seminar payments. It's logged on Transactions for a complete record but excluded from the "
     "Signups tab and the Dashboard's by-signup-type totals, since it isn't a signup fee.", "body"),
    ("Authorize.net also sends a separate \"Summary of Automated Recurring Billing\" digest email with two CSV "
     "attachments (Successful.csv / Failed.csv) instead of line-item text -- this session's tools can't open email "
     "attachments, so a recurring-plan charge that only ever showed up in one of those digests (and never generated "
     "its own individual receipt email) wouldn't be captured here. Nothing found while building this version looked "
     "like that case, but it's a blind spot worth knowing about.", "body"),
    ("Authorize.net receipts don't label which installment number a payment is (\"3 of 8\", etc.) -- only the amount and date. "
     "Where a family has made more than one payment for the same signup, this sheet sums them; it doesn't guess how many payments remain "
     "unless the Expected Total is filled in. \"# Payments\" on the Signups tab counts how many have come in so far and updates live as "
     "new rows are added to Transactions; \"Total Installments (if known)\" next to it holds the target count, in two tiers: yellow cells "
     "are confirmed (a family or Michal actually said so -- right now just Brutman/Yonatan, 3 installments, Aug 23, 2026); blue cells are "
     "algorithmically estimated (added Aug 28, 2026, per Michal) by checking whether what a family has paid so far divides evenly into "
     "their full agreed total (net of any scholarship discount, plus any known embedded donation) for some small number of equal "
     "installments -- only kept when the fit is tight, and flagged as an estimate in the Notes column, since it's a pattern match, not "
     "something the family confirmed. Most \"In progress (installment plan)\" rows still end up with neither: they're a single partial "
     "payment with no clean multi-installment pattern to detect, not a family we simply haven't counted. Tell Claude any family's actually "
     "confirmed installment count and it'll get added as a yellow (confirmed) entry on the next refresh.", "body"),
    ("When one parent pays for multiple kids in a single Annual Membership transaction, the receipt doesn't split the amount per "
     "child -- \"Matched Child(ren)\" lists everyone the family's sibling-tier price is based on, not a per-kid breakdown of that "
     "specific charge. That's not flagged as a review item (changed Aug 28, 2026, per Michal) since Annual totals are tracked per "
     "family regardless; if you ever need the actual per-kid split for your own records, ask Claude rather than looking for it here.", "body"),
    ("The Signups tab includes Seminar-registered families with $0 paid so far (Status \"Not yet paid\", shaded red) -- found by "
     "cross-checking every registrant on the Seminar Roster tab against Transactions. The same cross-check hasn't been done for "
     "Annual Membership yet -- the Signups tab there only shows families who've made at least one payment. Ask Claude to run it if "
     "you want the equivalent \"registered but hasn't paid anything\" list for Annual dues.", "body"),
    ("Earlier versions of the Roster tab undercounted signups (72, then 67) because reading the main multi-tab CiviCRM sheet directly "
     "was unreliable -- it silently dropped or duplicated rows depending on which of its many tabs got parsed and how big the pull was. "
     "As of this build, Roster and Seminar Roster are sourced from the two focused '... for payments' sheets instead (158 and 60 rows "
     "respectively as of Aug 28, 2026) and read via a full CSV export rather than a partial text conversion, which resolved it -- including a note that was "
     "previously here claiming Sheves, Rotem's grade disagreed between tabs; both now correctly show 10th Grade, so that was this same "
     "bug, not a real data conflict.", "body"),
    ("Fixed Aug 23, 2026: on the Signups tab, Opening Seminar rows paid by the SECOND parent listed on the Seminar Roster (rather than "
     "the first) were showing a false \"No matching entry on the Seminar Roster tab\" note and, worse, generating a duplicate false "
     "\"Not yet paid\" row for the same family further down -- even though \"Matched Child(ren)\" correctly showed the right kid the whole "
     "time. Root cause: the fee lookup was keyed only by the first parent's email, not both. Affected Polak/Danielle, Gaon/Talia, "
     "Katz/Jonathan, and Wiser/Maya; all four now show correct notes with no duplicate rows.", "body"),
    ("One payer (Yaniv Biran) doesn't have a matching row in the roster -- likely unrelated to the $1.00 test charge below.", "body"),
    ("The $1.00 charge from Yaniv Biran on Aug 10 looks like a card-verification/test charge (common right before a recurring plan "
     "starts), not a real payment -- it's included for completeness but excluded from the Dashboard totals.", "body"),
    ("Both signup forms offer an optional Donation Add-on ($25/$50/$100/$200/$500/$1,000 -- see Price Reference). Receipts don't "
     "separate a donation from the signup fee, so a payment that's more than the expected price may just include one. The "
     "Transactions tab has a \"Donation Add-on\" column (yellow, with a dropdown of the six amounts) -- for anything not covered by the "
     "automatic detection below, log it there yourself, and Total Paid on the Signups tab will automatically exclude it so the balance "
     "still reconciles correctly.", "body"),
    ("Added Aug 28, 2026: Donation Add-ons are now auto-detected and logged for one specific, confirmed pattern -- a family whose "
     "Seminar Roster \"Participant Fee\" isn't a valid standalone price (Price Reference only lists $345 or $305 per participant) "
     "because the registration form folded a voluntary donation straight into that fee instead of recording it separately. When the "
     "fee minus one of the six donation tiers lands back on a valid price, the difference is treated as a donation: Expected Total on "
     "Signups uses the real base fee, and the donation itself is logged on the family's most recent Transactions row for that signup as "
     "soon as there's any payment -- regardless of whether more installments are still due (with a note explaining why). This is what "
     "fixed Packin/Hadas (roster shows $330 -- really $305 + a $25 donation, now correctly shown paid in full with a $25 donation logged) "
     "and Brutman/Yonatan (roster shows $370 -- really $345 + a $25 donation via a 3-installment plan Michal confirmed on Aug 23, 2026; "
     "the $25 is logged against installment 1 even though only $123.34 of the $345 base has come in so far -- per Michal, Aug 28, 2026, "
     "the donation shouldn't wait on the remaining installments). Other families with the same roster-fee pattern as "
     "of this build: Torjman Thomas/Josef and Preis/Noga ($330 = $305 + $25, both already paid in full and logged), and Mosca/Hailey "
     "($405 = $305 + $100, already paid in full and logged). This detection is scoped to the Seminar Roster's fee field specifically -- a "
     "generic \"any Annual overpayment might be a donation\" check was NOT built in, since a scan of current Annual payments found no "
     "case where a family's total payments overshoot the sibling-tier price by a donation-tier amount (every Annual family currently "
     "shown as short is genuinely still mid-installment-plan, not carrying a hidden donation).", "body"),
    ("Added Oct 3, 2026 (automated daily refresh): the storefront (info@enrollia.graysbow.com) sent a THIRD email template not "
     "previously seen -- \"Order #N Status Update - Shevet Tapuach\", a post-purchase fulfillment/cancellation notice (distinct from "
     "the \"Order Confirmation #N\"/\"Order Confirmed\" payment-confirmation templates STEP 4c parses). Seven arrived on Oct 2, 2026 "
     "(orders #2, #6, #7, #8, #9, #10, #11). None were parsed into store_orders_*.csv or this workbook -- they carry a fulfillment/"
     "cancellation status, not a \"Payment Status: Paid\" confirmation, so they don't fit the existing schema and the default choice"
     "was not to guess. Orders #9, #10, and #11 (marked \"fulfilled\") already match orders captured as paid back on Sep 2, 2026 -- no "
     "action needed there. Orders #2, #6, and #7 (also \"fulfilled\") reference Tal/Omer/Gil Sheves purchases that do NOT appear "
     "anywhere in this workbook's captured data, and order #8 (marked \"cancelled\" -- Camp T-Shirt, For: Omer Sheves, $1.00) also has "
     "no matching captured paiment. Worth Michal's review in the storefront's own admin panel: were #2/6/7/8 ever actually paid (and"
     "if so, their original confirmation emails were missed by every prior run too), or were they test/void orders that never took a "
     "real payment? If Michal confirms a pattern for how to handle this status-update template going forward, it can be added here.",
     "body"),
    ("Added Oct 3, 2026 (automated daily refresh): confirmed a real, concerning limitation in the build.py Drive-backup mechanism "
     "(STEP 8/0) -- the Google Drive tool available to this pipeline has no \"upload from local file path\" option, so every one of "
     "the 31 build_py.plain.part*of31 chunks has to be retyped, character-by-character, as a literal tool-call parameter. This run "
     "found build_py.plain.part31of31 genuinely corrupted on Drive (one word altered to another same-length word), which a byte-size "
     "check alone did NOT catch -- only a full byte-for-byte diff against the locally-reconstructed canonical chunk did. Re-uploading "
     "it correctly took three attempts, because the SAME retyping step used to fix it, and separately to verify it by re-downloading, "
     "kept introducing its own fresh one-off errors (a dropped character, a stray byte, a wrong cell-reference column letter). After the "
     "fix, parts 16, 20, 21, and 29 (the ones a prior session's subagent had flagged as needing multiple self-correction rounds) were "
     "each independently re-downloaded and diffed byte-for-byte against the canonical local chunks and confirmed correct; all 31 parts "
     "match their canonical chunks' byte sizes exactly. Given how consistently this exact retyping step (not the underlying logic) has "
     "been the source of error on both the upload and the verification side, the remaining 26 parts were NOT individually re-verified "
     "byte-for-byte this run -- doing so with the same error-prone method would add more risk than it removes. This is a structural gap "
     "worth raising with Michal directly: a backup mechanism that doesn't require an LLM to retype long opaque text (e.g. a tool that "
     "accepts a local file path, or storing build.py in a form Drive can diff/checksum directly) would close it for good.", "body"),
    ("Added Oct 4, 2026 (automated daily refresh) -- defensible-default fix for a newly-discovered data anomaly, not a silent one: "
     "the live \"Scholarships 2026-2027\" sheet's Type column (Percentage vs. flat $) now reads \"Perentage\" (a typo) for every row, "
     "which would have made this build crash outright (it no longer matched the code's percentage check, so every non-blank discount "
     "fell into the flat-dollar-amount branch and tried to parse a value like \"100.00%\" as a plain number). Rather than guess at or "
     "hand-correct the sheet's typo, the code now also treats a Discount value containing an actual \"%\" character as a percentage "
     "regardless of what the Type column says -- the same way a person skimming the column would read it. The original Type-text check "
     "is kept alongside it, so nothing about correctly-spelled rows changed. Worth a glance at the Scholarships 2026-2027 sheet's Type "
     "dropdown when convenient, but no action is required -- this build reads it correctly either way now.", "body"),
    ("Added Oct 4, 2026 (automated daily refresh) -- this build would not have run at all without a fix: the Payouts tab's "
     "payout_rows_raw loading loop referenced a variable name (`_po_rows`) that was never assigned anywhere in the file -- only "
     "`_por_rows` (one line above it) was. That's a one-character drop, and since at least one payouts_*.csv file has existed "
     "since August, this exact line would raise a NameError on every run, every day -- so either this session's mechanical "
     "build.py reconstruction from the Drive-stored text parts introduced the drop, or it was already sitting in the Drive "
     "backup (possibly from an earlier day's reconstruction/upload). Which of the two isn't something this run can tell for "
     "certain. Either way: fixed by using the only variable that actually exists (`_por_rows`), not a guess at new logic, and the "
     "corrected build.py has been re-pushed to the Drive backup folder so tomorrow's run doesn't inherit the same break.", "body"),
    ("Added Oct 4, 2026 (automated daily refresh): a new Authorize.net receipt came in with Invoice Description "
     "\"Shevet Tapuach - Yom Tzofe 2026\" (Keshet Givol, $181.25, and a second one, $190.00 from Michal Sheves) -- a payment page "
     "name never seen before, matching neither the ANNUAL nor SEMINAR description strings. The existing fallback (any Invoice "
     "Description that doesn't match Annual Membership or Opening Seminar is bucketed as Tapuach Store merchandise) applied "
     "automatically, so this transaction was counted as a Store Purchase rather than left out -- the defensible default already "
     "built into this pipeline, not a new guess. RESOLVED Oct 5, 2026 (see next note): Yom Tzofe now has its own category.", "body"),
    ("Added Oct 5, 2026, per Michal: Yom Tzofe 2026 is now tracked as its own event, the same way Opening Seminar is -- its own "
     "Google Sheet (\"Yom Tzofe for payments\"), its own \"Yom Tzofe Roster\" tab here, its own line on Price Reference, and its "
     "own classification on Transactions/Signups/Dashboard/Payout by Event. Simpler than Seminar in three ways Michal confirmed: "
     "a flat $95/participant fee (no sibling discount), no grade restriction (everyone can sign up), and no scholarships. Note: "
     "re-checking the receipt flagged above once the underlying thread_*.csv data was back in sync (Oct 5), only the Michal Sheves "
     "$190.00 charge actually carries the Yom Tzofe description -- the Keshet Givol $181.25 charge reads \"Annual Membership\" both "
     "times it appears (Sep 5 and Oct 4), so the prior note's claim that both were Yom Tzofe looks mistaken. Michal Sheves' $190.00 "
     "correctly reclassifies from Tapuach Store to Yom Tzofe on this and future runs -- that amount doesn't divide evenly by $95 "
     "(likely 2 participants plus a partial amount, or a donation folded in), so it's worth a glance on the Signups tab rather than "
     "assumed correct.", "body"),
    ("Added later on Oct 5, 2026, per Michal: Yom Tzofe scholarships are now supported too -- she added a third (\"Yom Tzofe\") "
     "section to the \"Scholarships 2026-2027\" sheet, matched and discounted the same way Annual/Seminar scholarships already "
     "are (by parent name against the Yom Tzofe Roster, reducing the flat $95/participant total by the entered % or $ amount), "
     "and shown on the Scholarships tab alongside the other two events. The earlier \"no scholarships for this event\" notes above "
     "and on Price Reference/Yom Tzofe Roster describe how the event launched that morning, not how it works now.", "body"),
    ("Added Oct 6, 2026, per Michal: a new Withdrawals tab tracks families who withdraw a participant mid-season, sourced from "
     "a small helper sheet she maintains, \"Withdrawals for Payments tracker\" (Date, parent name, participant name, event, "
     "refund type [Refund/Adjust/Both], updated installment amount, refund amount). A withdrawal can mean a (usually partial) "
     "REFUND through Authorize.net and/or an ADJUST to the remaining installment plan when a sibling who isn't withdrawing still "
     "owes their own fee. Per Michal: don't assume a flat \"$30 fee\" off the refund -- the Withdrawals tab instead cross-checks "
     "the logged refund amount against the ACTUAL Authorize.net credit receipt(s) on the Transactions tab (a refund can be split "
     "across more than one credit, since a single credit can't exceed the original charge) and goes by that real total. "
     "\"Updated installment amount\" is informational only -- the new per-installment dollar figure Michal sets directly in "
     "Authorize.net for the remaining sibling's plan (the installment count doesn't change); it doesn't override Expected Total "
     "here. The matching family+event row on the Signups tab gets its Status flipped to \"Refund (withdrawal)\", \"Adjusted "
     "(withdrawal)\", or \"Refund + Adjusted (withdrawal)\" (shaded purple) with the same details folded into its Notes -- this "
     "replaces the usual live paid-in-full/in-progress formula for that row going forward, by design (a withdrawal is treated as "
     "a one-time flag, not an ongoing payment state). Removing a withdrawn participant from the live Roster/Seminar Roster/Yom "
     "Tzofe Roster sheet is Michal's own step, not something this build does -- the existing sibling-tier pricing already "
     "recomputes automatically off however many kids are left there. One consequence worth knowing: because the roster-match "
     "check on Transactions is recomputed live against the CURRENT roster every run, a family that withdraws ENTIRELY (removed "
     "from the roster completely) would otherwise make their own past, already-fine transactions flip to a false \"No roster "
     "match found\" -- the Transactions build now checks the Withdrawals helper sheet for exactly this case and substitutes a "
     "withdrawal note instead of a false flag, matched by payer name (not email, since the family's email may no longer be on "
     "the roster at all to resolve).", "body"),
    ("Added Nov 3, 2026, per Michal: \"Tet Camp\" is a new event, restricted to 9th grade only, with a flat $950/participant fee "
     "(no sibling discount, confirmed by Michal) and scholarships supported from day one -- she's already added a \"Tet Camp\" "
     "section to the Scholarships 2026-2027 sheet (one entry so far: Nir Weinstock, 20%). It's wired up the same way Yom Tzofe "
     "was: its own \"Tet Camp Roster\" tab, its own line on Price Reference, its own classification on Transactions/Signups/"
     "Dashboard/Payout by Event/Scholarships. ONE PIECE IS STILL MISSING: there is no \"Tet Camp for payments\" registration "
     "sheet yet (Michal is setting one up to mirror the Yom Tzofe sheet's columns) -- until data/tetcamp_refresh.csv exists, "
     "the Tet Camp Roster tab and every Tet Camp family-matching lookup built from it are correctly empty, not broken; nothing "
     "will show as registered for Tet Camp (no false flags either) until that sheet exists and a STEP-1-equivalent live pull is "
     "added here. ALSO UNCONFIRMED: the exact Authorize.net Invoice Description string Tet Camp receipts will carry -- "
     "\"Shevet Tapuach - Tet Camp 2026\" below is a placeholder guessed from the Annual/Seminar/Yom Tzofe naming pattern, not "
     "something seen on a real receipt yet. The grade restriction (9th grade only) is informational here, same as Opening "
     "Seminar's old 10-12 restriction -- nothing in this build actively blocks or flags a non-9th-grader signing up.", "body"),
    ("Added Nov 11, 2026, per Michal: \"Winter Camp\" is a new event, open to grades 3rd-12th, with a GRADE-TIERED flat fee "
     "(no sibling discount) -- $405/participant for grades 3rd-9th, $320/participant for grades 10th-12th (confirmed by Michal). "
     "That's a different shape than every event added so far: Annual uses sibling-discount tiers, while Seminar/Yom Tzofe/Tet "
     "Camp are each a single flat number -- Winter Camp instead needs a per-participant lookup based on that kid's own grade, "
     "so a family's total is the SUM of each registered kid's own tier, not one fee times a headcount. Scholarships and "
     "withdrawals are both supported from day one, wired the same way as Tet Camp (Scholarships sheet / Withdrawals helper "
     "sheet). Registration closes December 13, 2026. ONE PIECE IS STILL MISSING, same situation Tet Camp launched in: there "
     "is no \"Winter Camp for payments\" registration sheet yet (Michal says she'll create it in the next few days) -- until "
     "data/winter_camp_refresh.csv exists, the Winter Camp Roster tab and every Winter Camp family-matching lookup built from "
     "it are correctly empty, not broken; nothing will show as registered (no false flags either) until that sheet exists and "
     "a STEP-1-equivalent live pull is added here. Columns are ASSUMED to mirror Yom Tzofe/Tet Camp's own sheet (Participant "
     "Name, Grade This Year, Registration Date, Email, Parent 1 Email, Emergency Contact - First/Last Name) -- confirm against "
     "the real sheet once it exists and correct if it differs. The Authorize.net Invoice Description IS confirmed, not a "
     "placeholder this time: \"Shevet Tapuach - Winter Camp 2026-27\", given directly by Michal.", "body"),
    ("Added Nov 3, 2026, per Michal: Yaniv Biran (kroitero94@gmail.com) is confirmed to be her own test account -- used to "
     "smoke-test the payment flow for a new event with a sub-$1 charge before it goes live to real families. Previously "
     "annotated with a one-off note on his $1.00 Annual transaction; now fully excluded upstream instead (see "
     "TEST_ACCOUNT_EMAILS in the Transactions section below), so he never appears anywhere in this workbook -- Transactions, "
     "Signups, Donations, Store Purchases, the Dashboard, or the Reconciliation gap-check.", "body"),
    ("DESIGN NOTE for whoever adds the next event (added Nov 17, 2026, per Michal): every embedded-donation auto-"
     "detection built so far (Seminar, Tet Camp, Winter Camp) decomposes a family's own ROSTER-sheet \"Participant Fee\" "
     "column against the known base price -- but that column doesn't exist on every registration sheet (Yom Tzofe's "
     "doesn't, so it currently has no donation auto-detection at all; not worth adding retroactively since Yom Tzofe "
     "signups are closed for the season, but relevant for whatever comes next). Michal's guidance: don't wait for a "
     "Participant Fee column -- the real ground truth for \"did this family add a donation\" is the actual Authorize.net "
     "RECEIPT amount for that event, which exists for every event regardless of what the registration sheet happens to "
     "carry. For a flat/tiered one-time-payment event (no installment plan), decompose the payment's own Amount against "
     "the expected per-family fee the same way _decompose_tiered_fee already does for a roster fee column -- same "
     "DONATION_TIERS, same logic, just fed from the Transactions amount instead of the roster. (For an event that "
     "supports installment plans, this still needs the roster-fee-column approach or an equivalent day-one signal, "
     "since a receipt-amount check can't see a donation until enough installments have landed to reveal it -- see the "
     "Aug 28, 2026 Seminar note above on why \"wait for the running total to catch up\" was explicitly rejected.)", "body"),
    ("Added Nov 18, 2026, per Michal: \"Shachbag Camp\" (\"Tapuach - Shachbag Camp 2026-27\") is a new event, flat "
     "$1,030/participant fee (no sibling discount confirmed yet), confirmed to support installment plans (Meital Ofri's "
     "first real payment was a $206 partial toward the $1,030 total). Surfaced by the automated daily run flagging 3 "
     "real transactions (Sharon Peled $1,030, Shiri Amoray $1,030, Meital Ofri $206) with no classification rule yet, "
     "same way Yom Tzofe/Tet Camp each first surfaced. Its registration sheet (\"Shachbag Camp for Payments\") was "
     "shared the SAME day, so unlike Tet Camp/Winter Camp this one launched with a live roster from day one, not an "
     "empty placeholder. IMPORTANT SHAPE DIFFERENCE from every other camp: this sheet has no \"Parent 1 Email\"/\"Parent "
     "1 Contact Name\" column at all -- it has \"Registered by Participant Name\" (the registering parent's name) and a "
     "single \"Email\" column that is CONFIRMED NOT reliably the billing email (all 3 real transactions paid from a "
     "different email than their row's Email column shows). So name_to_shachbag_family_key (keyed off \"Registered by "
     "Participant Name\") is the PRIMARY match path here, not a fallback -- email_to_shachbag_kids/shachbag_family_fee "
     "(keyed off the sheet's \"Email\" column) mostly serve as the join target the name-match resolves TO, confirmed "
     "working for all 3 real cases. No donation auto-detection wired up yet (no confirmed real case) -- would follow "
     "the same roster-Participant-Fee-column approach as Tet Camp/Winter Camp if one turns up, per the design note "
     "just above (installment plans rule out the simpler receipt-amount approach for this event).", "body"),
    ("Dec 11, 2026 corrections, per Michal's review. (1) FAMILIES: every roster used to key a family by a different "
     "email, so siblings registered under different emails were priced as one child (or left a phantom \"Not yet "
     "paid\" row), and a scholarship often never reached the row the payment landed on. Rosters are now joined into "
     "whole families -- any rows sharing an email or a child -- and each family's full child list, fee and "
     "scholarship apply under every email it has on file. A child with no email anywhere is joined only when their "
     "Emergency Contact is exactly one family's listed parent and they share a surname with a child in it. "
     "(2) VOIDS: a charge that Authorize.net's report marks VOID stays on Transactions at $0 with a note -- its "
     "receipt email had gone out before it was cancelled. (3) OVERPAID: a Signups row paid more than $1 over its "
     "Expected Total now reads \"Overpaid -- check\" instead of \"Paid in full\", and the Dashboard's \"still owed\" adds "
     "up positive balances only. (4) REGULAR PRICING: an Annual family whose first charge was Sep 26, 2026 or later "
     "is priced $790/$760/$730; earlier families stay Early Bird. Late joiners are prorated: first charge Dec 1, "
     "2026 or later is $580/$550/$520, and Mar 1, 2027 or later is $380/$350/$320. (5) UNRECOGNIZED DESCRIPTIONS: a card payment "
     "whose description matches no event and doesn't say Tapuach Store still sits under Store but is flagged on "
     "Transactions, until Michal confirms what it was. The two Dec 2026 \"Goods or Services\" payments are parent "
     "chaperone costs / background checks for Winter Camp: they count toward Winter Camp's collected total and "
     "Payout by Event column, are shown separately as an \"of which\" line on the Dashboard and Payout by Event "
     "(like donations), and never count toward a family's own signup balance. (6) RECONCILIATION now also lists receipts missing from Authorize.net's report, amount "
     "differences, voids, and receipt rows dropped for a malformed Transaction ID. (7) PAYOUTS: Payments Hub's "
     "batch volume is compared as reported -- the daily data shows it is already net of refunds and before the ~2% "
     "fee -- and a monthly deposits check was added; Payout by Event now uses actual month-to-date net deposits. "
     "(8) From Michal's answers the same day: Shachbag Camp is $1,270 for the late registrations priced that way on "
     "its roster (flight prices rose); Daniel Shleifer's Winter Camp fee stays at the $405 option picked at "
     "registration; a charge described as \"Yearly registration missing installment payment\" is Annual Membership; "
     "and a payment from a different email than the family's first one (the other parent, or a mistyped address) is "
     "counted on the family's existing Signups row instead of starting a second row.", "body"),
    ("Added Dec 16, 2026, per Michal: DONORPERFECT DONATIONS AND THE GRADE COMPETITION. Donations made through Tzofim "
     "North America's DonorPerfect page (thank-you emails from thank-you@donorperfect-mail.com) are now listed on the "
     "Donations tab, Source = DonorPerfect. They go through Tzofim North America, not the shevet's own Authorize.net "
     "account, so they are deliberately NOT on Transactions, the Dashboard's collected totals, Reconciliation or "
     "Payouts. The amount shown is the full charge (the gift plus its \"Help Us Cover Costs\" add-on). The donor is "
     "matched to a roster family by email, then by name (as a listed parent, an earlier payer, or an emergency "
     "contact). For the grade competition (from Dec 16, 2026) the group "
     "comes from the email's Tribute Name, in English or Hebrew: Tapuchonim/תפוחונים 2nd, Negev/נגב 3rd, Hermon/חרמון "
     "4th, Nachal/נחל 5th, Eilat/אילת 6th, Sufa/סופה 7th, Carmel/כרמל 8th, Sela/סלע 9th, Shachbag/שכבג 10th-12th. "
     "English spellings are matched loosely, Hebrew ones exactly. A tribute naming several groups counts once for "
     "each and its money is split evenly. Added Dec 17, 2026, per Michal: when the tribute names no group, the "
     "donor is looked up on the rosters and Group(s) shows \"Not named -- suggested: ...\" with the group(s) their own "
     "children are in -- a suggestion only, not counted for any group until Michal confirms it (then it is recorded "
     "in the \"Grade competition - group confirmations\" Google Sheet and counts); a donor with no kids on the rosters shows \"Not recognized -- check\". Because some group names are also first names (Carmel, Sela), a tribute to a child of that name "
     "would be counted for the group -- the Tribute Name column is there to check. The summary by group (donations, "
     "money, kids on the Annual Roster) sits to the right of the list on the Donations tab. DonorPerfect donations "
     "from before the competition are listed with no group and are not in the summary.", "body"),
    ("Added Dec 17, 2026, per Michal: MID-YEAR SEMINAR is a new event, flat $145 per participant for everyone (no "
     "sibling discount), with scholarships through a \"Mid-Year Seminar\" section on the Scholarships sheet. Its "
     "receipts carry the Invoice Description \"Tapuach - Mid-Year Seminar 2026-27\" (confirmed from two real receipts, "
     "Dec 14 and Dec 17); before this they sat under Tapuach Store, flagged as an unrecognized description. It has its "
     "own \"Mid-Year Seminar Roster\" tab (from the \"Mid-Year Seminar for Payments\" registration sheet), its own lines "
     "on the Dashboard, Signups, Scholarships, Withdrawals, Payout by Event and Price Reference, and the same "
     "\"registered but not yet paid\" check as the camps. Anywhere free text names an event (the Scholarships, Venmo "
     "signups and Withdrawals helper sheets), \"mid-year\" / \"mid year\" / \"midyear\" means this event and is checked "
     "before the plain word \"seminar\", which still means the Opening Seminar. Adding its two lines moved the "
     "Dashboard's Store, chaperone and refund lines down two rows, and its two columns moved Payout by Event's later "
     "columns right.", "body"),
    ("Added Dec 29, 2026, per Michal: THE MID-YEAR SEMINAR HAS TWO PRICES, $145 subsidized and $330 full, per "
     "participant, and the family picks one at checkout. The registration sheet has no price column, so the "
     "choice is read from what the family paid: for N participants any total made of 145s and 330s counts as "
     "paid in full, and the Signups note says how many are at each price. A family that registered but has not "
     "paid is expected at $145 each until a payment shows otherwise. A payment above the subsidized total that is "
     "not an exact mix of the two prices shows as \"Overpaid -- check\".", "body"),
    ("Added Dec 20, 2026, per Michal: EVENTS THAT HAVE ALREADY TAKEN PLACE KEEP A FIXED ROSTER. The registration "
     "sheets are live, so a family that leaves later can disappear from the list of an event they already attended. "
     "Once an event is over its list is saved as a file in the Drive backup folder and used from then on instead of "
     "the live sheet; the roster tab's first line starts with \"FIXED ROSTER\" when that is the case. A later "
     "withdrawal therefore never changes a past event's roster, payments or totals. The Opening Seminar has worked "
     "this way since Sep 4, 2026. Also added the same day: a payment made on a card in another person's name is "
     "tied to a withdrawal through the family email on any roster (Asaf Brav's Annual Membership was paid and "
     "refunded on Yingjin Gan's card; the withdrawal is logged under Omer Brav).", "body"),
]
r = 5
for text, kind in lines:
    cell = ws.cell(row=r, column=2, value=text)
    if kind == "section":
        cell.font = SECTION_FONT
        r += 1
    else:
        cell.font = BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 28 if text else 8
        r += 1
autofit(ws, [3, 118])
ws.sheet_view.showGridLines = False

# =========================================================================
# SHEET 2: Price Reference
# =========================================================================
ws = wb.create_sheet("Price Reference")
ws["B2"] = "Price Reference"
ws["B2"].font = TITLE_FONT
ws["B3"] = "Pulled from the two registration-setup forms submitted this year. Used as a lookup aid on the Signups tab."
ws["B3"].font = SUB_FONT

ws["B5"] = "Annual Membership 2026-27 -- sibling-discount pricing (per Michal, Aug 21, 2026)"
ws["B5"].font = SECTION_FONT
headers = ["Tier", "Applies", "1st Kid", "2nd Kid", "3rd Kid", "4th Kid"]
for i, h in enumerate(headers):
    ws.cell(row=6, column=2+i, value=h)
style_header(ws, 6, len(headers), start_col=2)
rows = [
    ["Early Bird", "Through Sep 24, 2026", 740, 710, 680, 650],
    ["Regular", "Sep 25 - Nov 30, 2026", 790, 760, 730, None],
]
for i, row in enumerate(rows):
    body_row(ws, 7+i, row, len(row), start_col=2)
    for c in range(4, 8):
        ws.cell(row=7+i, column=c).number_format = CURRENCY
ws["B10"] = ("Price is per family based on how many kids are on the Annual Membership, not per kid individually -- e.g. a family "
             "with 2 kids registering Early Bird owes $740 + $710 = $1,450 total, not $740 x 2. Late joiners pay a prorated "
             "rate (per Michal, Dec 11, 2026): $580 / $550 / $520 from Dec 1, 2026, and $380 / $350 / $320 from Mar 1, 2027.")
ws["B10"].font = SUB_FONT
ws["B10"].alignment = Alignment(wrap_text=True)
ws.merge_cells("B10:G11")
ws.row_dimensions[10].height = 40
ws["B12"] = ("Note: the Regular-tier 4th-kid price wasn't given -- if the same +$50-per-kid pattern holds it would be $700, "
             "but please confirm before relying on it. Also unconfirmed: pricing for 5+ kids in one family.")
ws["B12"].font = SUB_FONT
ws["B12"].alignment = Alignment(wrap_text=True)
ws.merge_cells("B12:G13")
ws.row_dimensions[12].height = 40

ws["B16"] = "Opening Seminar (Sep 4-6, 2026, Camp Kennybrook)"
ws["B16"].font = SECTION_FONT
headers2 = ["Category", "Price", "", "", "", ""]
for i, h in enumerate(headers2[:2]):
    ws.cell(row=17, column=2+i, value=h)
style_header(ws, 17, 2, start_col=2)
seminar_rows = [
    ["Shachbag Regular (grades 10-12)", 305],
    ["Tzevet Movil (Leading Team)", 345],
]
for i, row in enumerate(seminar_rows):
    body_row(ws, 18+i, row, len(row), start_col=2)
    ws.cell(row=18+i, column=3).number_format = CURRENCY
ws["B21"] = "Up to 3 installments allowed. Only registered annual members in grades 10-12 attend."
ws["B21"].font = SUB_FONT

ws["B24"] = "Donation Add-on (optional, on top of the signup price)"
ws["B24"].font = SECTION_FONT
ws["B25"] = ("Both the Annual and Seminar signup forms offer an optional donation checkbox at fixed amounts. When checked, it's "
             "added straight into the total charged -- which is why some payments (or installments) don't divide evenly into a "
             "clean multiple of the signup price. If a payment looks off by one of these amounts, check the Transactions Donation "
             "Add-on column.")
ws["B25"].font = SUB_FONT
ws["B25"].alignment = Alignment(wrap_text=True)
ws.merge_cells("B25:G26")
ws.row_dimensions[25].height = 40
donation_tiers = [25, 50, 100, 200, 500, 1000]
ws.cell(row=28, column=2, value="Donation #").font = HEADER_FONT
ws.cell(row=28, column=2).fill = HEADER_FILL
ws.cell(row=28, column=3, value="Amount").font = HEADER_FONT
ws.cell(row=28, column=3).fill = HEADER_FILL
style_header(ws, 28, 2, start_col=2)
for i, amt in enumerate(donation_tiers):
    body_row(ws, 29+i, [f"Donation #{i+1}", amt], 2, start_col=2)
    ws.cell(row=29+i, column=3).number_format = CURRENCY

ws["B37"] = "Yom Tzofe 2026 (added Oct 5, 2026, per Michal)"
ws["B37"].font = SECTION_FONT
ws.cell(row=38, column=2, value="Category").font = HEADER_FONT
ws.cell(row=38, column=2).fill = HEADER_FILL
ws.cell(row=38, column=3, value="Price").font = HEADER_FONT
ws.cell(row=38, column=3).fill = HEADER_FILL
style_header(ws, 38, 2, start_col=2)
body_row(ws, 39, ["Everyone (flat fee, no sibling discount)", 95], 2, start_col=2)
ws.cell(row=39, column=3).number_format = CURRENCY
ws["B40"] = "No grade restriction (everyone can sign up). Scholarships ARE supported (added later on Oct 5, 2026, per Michal) -- see the Scholarships tab."
ws["B40"].font = SUB_FONT

ws["B42"] = "Tet Camp (added Nov 3, 2026, per Michal)"
ws["B42"].font = SECTION_FONT
ws.cell(row=43, column=2, value="Category").font = HEADER_FONT
ws.cell(row=43, column=2).fill = HEADER_FILL
ws.cell(row=43, column=3, value="Price").font = HEADER_FONT
ws.cell(row=43, column=3).fill = HEADER_FILL
style_header(ws, 43, 2, start_col=2)
body_row(ws, 44, ["9th grade only (flat fee, no sibling discount)", 900], 2, start_col=2)  # corrected Nov 17, 2026, was 950
ws.cell(row=44, column=3).number_format = CURRENCY
ws["B45"] = ("Restricted to 9th grade (per Michal) -- informational only, this build doesn't block/flag a non-9th-grader signing "
             "up. Scholarships ARE supported from day one -- see the Scholarships tab. Registration sheet (\"Tet Camp for "
             "payments\") doesn't exist yet as of Nov 3, 2026 -- see Read Me -- so the Tet Camp Roster tab and all matching "
             "below are correctly empty until it's created and wired up.")
ws["B45"].font = SUB_FONT
ws["B45"].alignment = Alignment(wrap_text=True)
ws.merge_cells("B45:G46")
ws.row_dimensions[45].height = 40

ws["B48"] = "Winter Camp 2026-27 (added Nov 11, 2026, per Michal)"
ws["B48"].font = SECTION_FONT
ws.cell(row=49, column=2, value="Category").font = HEADER_FONT
ws.cell(row=49, column=2).fill = HEADER_FILL
ws.cell(row=49, column=3, value="Price").font = HEADER_FONT
ws.cell(row=49, column=3).fill = HEADER_FILL
style_header(ws, 49, 2, start_col=2)
winter_camp_rows = [
    ["Grades 3rd-9th (flat per participant, no sibling discount)", 405],
    ["Grades 10th-12th (flat per participant, no sibling discount)", 320],
]
for i, row in enumerate(winter_camp_rows):
    body_row(ws, 50+i, row, len(row), start_col=2)
    ws.cell(row=50+i, column=3).number_format = CURRENCY
ws["B52"] = ("Open to grades 3rd-12th; registration closes Dec 13, 2026. Grade-TIERED, not flat -- a family's total is the "
             "sum of each registered kid's own tier (e.g. one 7th grader + one 11th grader = $405 + $320 = $725), not one "
             "number times a headcount. Scholarships ARE supported from day one -- see the Scholarships tab. Registration "
             "sheet (\"Winter Camp for payments\") doesn't exist yet as of Nov 11, 2026 -- Michal says she'll create it in "
             "the next few days -- see Read Me -- so the Winter Camp Roster tab and all matching below are correctly empty "
             "until it's created and wired up.")
ws["B52"].font = SUB_FONT
ws["B52"].alignment = Alignment(wrap_text=True)
ws.merge_cells("B52:G53")
ws.row_dimensions[52].height = 55

ws["B55"] = "Shachbag Camp 2026-27 (added Nov 18, 2026, per Michal)"
ws["B55"].font = SECTION_FONT
ws.cell(row=56, column=2, value="Category").font = HEADER_FONT
ws.cell(row=56, column=2).fill = HEADER_FILL
ws.cell(row=56, column=3, value="Price").font = HEADER_FONT
ws.cell(row=56, column=3).fill = HEADER_FILL
style_header(ws, 56, 2, start_col=2)
body_row(ws, 57, ["Everyone (flat fee, no sibling discount confirmed yet)", 1030], 2, start_col=2)
ws.cell(row=57, column=3).number_format = CURRENCY
ws["B58"] = ("No grade restriction confirmed yet. Supports installment plans (Meital Ofri's first real payment was a "
             "$206 partial toward the $1,030 total). Registration sheet (\"Shachbag Camp for Payments\") is live as of "
             "Nov 18, 2026 -- see the Shachbag Camp Roster tab and Read Me for its column shape, which differs from "
             "every other camp's (no parent-email column; matching is primarily by registrant name, not email).")
ws["B58"].font = SUB_FONT
ws["B58"].alignment = Alignment(wrap_text=True)
ws.merge_cells("B58:G59")
ws.row_dimensions[58].height = 55

ws["B61"] = "Sources"
ws["B61"].font = SECTION_FONT
ws["B62"] = "Annual pricing (sibling-discount tiers above): provided directly by Michal, Aug 21, 2026 -- supersedes the flat per-kid tiers in the original registration form, which didn't match observed payments."
ws["B62"].font = BODY_FONT
ws["B63"] = "Seminar pricing: Gmail -- \"Thanks for filling out this form: Camp/Event/Activity Registration Form\", submitted Aug 10, 2026."
ws["B63"].font = BODY_FONT
ws["B64"] = "Donation Add-on tiers: provided directly by Michal, Aug 21, 2026 (screenshot of the registration form's donation checkboxes)."
ws["B64"].font = BODY_FONT
ws["B65"] = "Yom Tzofe pricing ($95 flat fee, everyone, no grade restriction): provided directly by Michal, Oct 5, 2026. Scholarships for this event added later the same day."
ws["B65"].font = BODY_FONT
ws["B66"] = ("Tet Camp pricing ($900 flat fee, 9th grade only): corrected Nov 17, 2026, per Michal -- the original "
             "$950 figure given Nov 3, 2026 was wrong; both real receipts seen so far (and the roster's own "
             "Participant Fee column) confirm $900.")
ws["B66"].font = BODY_FONT
ws["B67"] = "Winter Camp pricing ($405 grades 3rd-9th / $320 grades 10th-12th, grade-tiered, no sibling discount): provided directly by Michal, Nov 11, 2026."
ws["B67"].font = BODY_FONT
ws["B68"] = "Shachbag Camp pricing ($1,030 flat fee): provided directly by Michal, Nov 18, 2026, the same day the real transactions and the registration sheet both surfaced."
ws["B68"].font = BODY_FONT
ws["B70"] = "Mid-Year Seminar 2026-27 (added Dec 17, 2026, per Michal)"
ws["B70"].font = SECTION_FONT
for i, h in enumerate(["Category", "Price"]):
    ws.cell(row=71, column=2+i, value=h)
style_header(ws, 71, 2, start_col=2)
body_row(ws, 72, ["Subsidized price, per participant (family's choice at checkout)", 145], 2, start_col=2)
ws.cell(row=72, column=3).number_format = CURRENCY
body_row(ws, 73, ["Full price, per participant (family's choice at checkout)", 330], 2, start_col=2)
ws.cell(row=73, column=3).number_format = CURRENCY
ws["B74"] = ("$145 per participant given by Michal, Dec 17, 2026; the $330 full price added Dec 29, 2026. Either price is "
             "valid for anyone and there is no sibling discount. The registration sheet does not record the choice, so "
             "it is read from what the family paid; a family that has not paid yet is expected at $145. Scholarships "
             "are supported through a \"Mid-Year Seminar\" section on the Scholarships sheet.")
ws["B74"].font = SUB_FONT
autofit(ws, [3, 34, 14, 12, 12, 12])
ws.sheet_view.showGridLines = False

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("sheets 1-2 done")

# =========================================================================
# SHEET 3: Roster (snapshot)
# =========================================================================
ws = wb.create_sheet("Roster")
ws["A1"] = (f"Roster snapshot -- from the \"Yearly Signups for payments\" sheet, a live IMPORTRANGE feed of the MembershipReport tab on "
            f"\"Tapuach Yearly Signup 2026-2027\", pulled {TODAY_STR} (this report refreshes automatically every day).")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:I1")
ws.row_dimensions[1].height = 18

headers = ["Child Name", "Grade", "Membership Type", "Status", "Child Email",
           "Parent 1 Name", "Parent 1 Email", "Parent 2 Name", "Parent 2 Email"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

with open(os.path.join(DATA_DIR, "roster_refresh.csv"), encoding="utf-8", errors="replace") as f:
    reader = csv.DictReader(f)
    roster_rows = list(reader)

for i, rrow in enumerate(roster_rows):
    vals = [rrow["Contact Name"], rrow["Grade This Year"], rrow["Membership Type"], rrow["Status"],
            rrow["Email"], rrow["Parent 1 Contact Name"], rrow["Parent 1 Email"],
            rrow["Parent 2 Contact Name"], rrow["Parent 2 Email"]]
    body_row(ws, 3+i, vals, len(vals), start_col=1)

ws.freeze_panes = "A3"
autofit(ws, [26, 11, 30, 10, 26, 20, 26, 20, 26])
ws.auto_filter.ref = f"A2:I{2+len(roster_rows)}"
print("roster rows written:", len(roster_rows))

wb.save("/home/claude/tapuach_report/scaffold.xlsx")

# =========================================================================
# FIXED ROSTERS FOR EVENTS THAT HAVE ALREADY TAKEN PLACE (added Dec 20, 2026, per Michal: "all the events that
# passed should have a fixed roster, if someone later on requested to withdraw that shouldn't change any past
# event"). The registration sheets are live feeds: when a family leaves the shevet and is taken off the system,
# their kids can disappear from the sheets of events they already attended and paid for, which would turn those
# old payments into "no roster match" rows and change that event's totals after the fact. The Opening Seminar
# has been a frozen file since Sep 4, 2026 (data/seminar_refresh.csv, restored from the Drive backup). The other
# events work like this: once an event is over, a copy of its registration list is saved as a file in the Drive
# backup folder and listed in extra_pulls.json with "out" set to data/<event>_fixed.csv (the daily run's STEP 1f
# downloads every file on that list). When that file is there, this script uses it INSTEAD of the live pull
# (<event>_refresh.csv) for that event, and the roster tab says so in its first line. No file = the live pull,
# as before. To correct a fixed roster, edit the file in Drive (or drop it from extra_pulls.json to go back to live).
# =========================================================================
FIXED_ROSTERS_IN_USE = {}  # live file name -> fixed file name actually used this run

def _roster_csv(live_name):
    """Path of the roster file to read for an event: its fixed copy when one has been pulled and looks like a
    roster (has a Participant Name column and at least one row), otherwise the live pull."""
    live = os.path.join(DATA_DIR, live_name)
    fixed_name = live_name.replace("_refresh.csv", "_fixed.csv")
    fixed = os.path.join(DATA_DIR, fixed_name)
    if fixed_name != live_name and os.path.exists(fixed):
        try:
            with open(fixed, encoding="utf-8", errors="replace", newline="") as _f:
                _rows = list(csv.DictReader(_f))
            if _rows and "Participant Name" in _rows[0] and any((r.get("Participant Name") or "").strip() for r in _rows):
                FIXED_ROSTERS_IN_USE[live_name] = fixed_name
                return fixed
            print(f"WARNING: fixed roster {fixed_name} is empty or has no Participant Name column -- using the live pull instead")
        except Exception as _e:
            print(f"WARNING: fixed roster {fixed_name} could not be read ({_e}) -- using the live pull instead")
    return live

# =========================================================================
# SHEET 3b: Seminar Roster (snapshot) -- who's actually registered, and their exact fee
# =========================================================================
ws = wb.create_sheet("Seminar Roster")
ws["A1"] = (f"Registrant snapshot -- from the \"Opening Seminar for payments\" sheet, a live IMPORTRANGE feed of the Opening Seminar "
            f"registration tab, pulled {TODAY_STR} (this report refreshes automatically every day). Participant Fee is the system's own "
            f"per-child charge -- use it as the source of truth for what's owed, rather than reverse-engineering it from payment amounts.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:G1")
ws.row_dimensions[1].height = 28

headers = ["Participant Name", "Grade", "Participant Fee", "Registration Date", "Parent 1 Email", "Parent 2 Email"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

with open(os.path.join(DATA_DIR, "seminar_refresh.csv"), encoding="utf-8", errors="replace") as f:
    reader = csv.DictReader(f)
    seminar_roster_rows = list(reader)

for i, srow in enumerate(seminar_roster_rows):
    fee = float(srow["Participant Fee"].replace("$", "").replace(",", ""))
    vals = [srow["Participant Name"], srow["Grade This Year"], fee, srow["Registration Date"],
            srow["Parent 1 Email"], srow["Parent 2 Email"]]
    body_row(ws, 3+i, vals, len(vals), start_col=1)
    ws.cell(row=3+i, column=3).number_format = CURRENCY

ws.freeze_panes = "A3"
autofit(ws, [30, 11, 13, 18, 28, 28])
ws.auto_filter.ref = f"A2:F{4+len(seminar_roster_rows)}"
print("seminar roster rows written:", len(seminar_roster_rows))

wb.save("/home/claude/tapuach_report/scaffold.xlsx")

# Email -> matched Seminar registrants (name + grade), and per-family Seminar fee total.
email_to_seminar_kids = defaultdict(list)
_seminar_family_totals = defaultdict(float)  # summed once per family, keyed by a canonical family key
_seminar_family_kids_count = defaultdict(int)
for srow in seminar_roster_rows:
    fee = float(srow["Participant Fee"].replace("$", "").replace(",", ""))
    for email_col in ("Parent 1 Email", "Parent 2 Email"):
        e = srow[email_col].strip().lower().replace("\\_", "_")
        if e:
            email_to_seminar_kids[e].append(srow["Participant Name"] + " (" + srow["Grade This Year"] + ")")
    # attribute fee once per family, keyed by Parent 1 Email (or Parent 2 if P1 blank)
    key = (srow["Parent 1 Email"].strip().lower().replace("\\_", "_")
           or srow["Parent 2 Email"].strip().lower().replace("\\_", "_"))
    _seminar_family_totals[key] += fee
    _seminar_family_kids_count[key] += 1

# Some families' Seminar Roster "Participant Fee" bakes in a voluntary Donation Add-on instead of keeping it
# separate -- the registration form just charges (and records) base fee + donation as one number. Detected
# automatically (Aug 28, 2026, after Michal flagged Packin/Hadas and re-flagged Brutman/Yonatan) by checking
# whether the family's roster total fails to match any valid combination of the two real per-participant prices
# ($305/$345 -- see Price Reference) but DOES match one once a single Donation Add-on tier ($25/$50/$100/$200/
# $500/$1,000) is subtracted back out. Where that's the case, seminar_family_fee below is set to the real base
# fee (excluding the donation) and the donation itself is auto-logged on the Transactions tab once the family's
# payments reach that base fee -- see the donation auto-detection block after the Transactions loop.
DONATION_TIERS = [25, 50, 100, 200, 500, 1000]
SEMINAR_BASE_PRICES = [305, 345]

def _decompose_seminar_fee(total, n_kids):
    """(base_total, donation_amt) -- donation_amt is 0 if `total` already matches n_kids valid Seminar prices."""
    from itertools import product
    valid_combos = set(sum(c) for c in product(SEMINAR_BASE_PRICES, repeat=n_kids)) if n_kids else {0}
    if round(total, 2) in valid_combos:
        return total, 0.0
    for tier in DONATION_TIERS:
        if round(total - tier, 2) in valid_combos:
            return total - tier, float(tier)
    return total, 0.0  # doesn't decompose cleanly -- leave the roster figure as-is, no donation assumed

def _decompose_tiered_fee(raw, expected):
    """(base, donation_amt) for a roster-sheet fee total against its known expected (flat or tiered)
    per-participant price -- generalizes _decompose_seminar_fee above to any other event's roster (added Nov
    17, 2026, per Michal, after she spotted Conde/Rafael's Winter Camp Roster fee ($345) was really the correct
    $320 11th-grade tier plus a $25 voluntary donation folded into one number, the same pattern Seminar's
    roster has had since Aug 28, 2026 -- this just wasn't wired up for other events yet. Wired into Winter Camp
    the same day, then Tet Camp right after, at Michal's request. donation_amt is 0 if `raw` already equals
    `expected` or doesn't decompose cleanly against a known Donation Add-on tier (left as-is, no donation
    assumed, rather than guessing)."""
    if expected is None:
        return raw, 0.0
    diff = round(raw - expected, 2)
    if diff == 0:
        return expected, 0.0
    for tier in DONATION_TIERS:
        if abs(diff - tier) < 0.01:
            return expected, float(tier)
    return raw, 0.0  # doesn't decompose cleanly -- leave as-is, no donation assumed

_seminar_family_decomp = {key: _decompose_seminar_fee(total, _seminar_family_kids_count[key])
                           for key, total in _seminar_family_totals.items()}

# seminar_family_fee: looked up by WHICHEVER parent email actually shows up as a payer on a transaction (either
# parent may pay), so it needs to resolve to the same family total regardless of which parent's email is used --
# not just the canonical Parent-1-first key above. (Bug found Aug 23, 2026: Danielle Polak's Seminar payment came
# from Parent 2's email, liron_polak@yahoo.com, but the fee total was only keyed under Parent 1's orit_polak@yahoo.com,
# so the payment showed a false "No matching entry on the Seminar Roster tab" note even though "Matched Child(ren)"
# correctly showed her -- and a duplicate false "not yet paid" row was added below for the same family. Also affected
# Gaon/Talia, Katz/Jonathan, and Wiser/Maya, all paid by Parent 2.)
seminar_family_fee = {}
seminar_family_donation = {}  # email -> (donation_amt, base_total, raw_roster_total) for embedded-donation families
for srow in seminar_roster_rows:
    key = (srow["Parent 1 Email"].strip().lower().replace("\\_", "_")
           or srow["Parent 2 Email"].strip().lower().replace("\\_", "_"))
    raw_total = _seminar_family_totals.get(key, 0.0)
    base_total, donation_amt = _seminar_family_decomp.get(key, (raw_total, 0.0))
    for email_col in ("Parent 1 Email", "Parent 2 Email"):
        e = srow[email_col].strip().lower().replace("\\_", "_")
        if e:
            seminar_family_fee[e] = base_total
            if donation_amt:
                seminar_family_donation[e] = (donation_amt, base_total, raw_total)

# =========================================================================
# SHEET 3c: Yom Tzofe Roster (snapshot) -- added Oct 5, 2026, per Michal: a new one-day event with its own
# registration sheet ("Yom Tzofe for payments"), parallel to how Seminar has its own roster. Unlike Seminar,
# there's no sibling discount, no grade restriction (everyone can sign up), and no folded-in donation to
# decompose -- it's a flat $95 per participant (confirmed by Michal, Oct 5, 2026), so this section is simpler
# than the Seminar Roster block above. The sheet also has only ONE parent-email column ("Parent 1 Email"), not
# two, with "Email" (the registrant's own address, which may be the kid's own email) as the fallback family key
# when Parent 1 Email is blank. Scholarships ARE supported here (added later the same day, per Michal) --
# applied the same way as Annual/Seminar, see the Scholarships tab/scholarship_expected below. Payer-name fallback
# matching (added Oct 30, 2026, see name_to_yomtzofe_family_key below) also indexes this sheet's "Emergency
# Contact" first/last name as a stand-in second parent, since there's no real Parent 2 field to fall back to here.
# =========================================================================
ws = wb.create_sheet("Yom Tzofe Roster")
ws["A1"] = (f"Registrant snapshot -- from the \"Yom Tzofe for payments\" sheet, a live IMPORTRANGE feed of the Yom Tzofe "
            f"registration tab, pulled {TODAY_STR} (this report refreshes automatically every day). Flat fee is $95/participant "
            f"(no sibling discount, no grade restriction, no scholarships) -- see Price Reference.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:F1")
ws.row_dimensions[1].height = 28

headers = ["Participant Name", "Grade", "Fee", "Registration Date", "Email", "Parent 1 Email"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

with open(_roster_csv("yomtzofe_refresh.csv"), encoding="utf-8", errors="replace") as f:
    reader = csv.DictReader(f)
    yomtzofe_roster_rows = list(reader)

YOM_TZOFE_FEE = 95.0  # flat per-participant fee, everyone eligible -- confirmed by Michal, Oct 5, 2026

for i, yrow in enumerate(yomtzofe_roster_rows):
    vals = [yrow["Participant Name"], yrow["Grade This Year"], YOM_TZOFE_FEE, yrow["Registration Date"],
            yrow["Email"], yrow["Parent 1 Email"]]
    body_row(ws, 3+i, vals, len(vals), start_col=1)
    ws.cell(row=3+i, column=3).number_format = CURRENCY

ws.freeze_panes = "A3"
autofit(ws, [30, 11, 10, 18, 28, 28])
ws.auto_filter.ref = f"A2:F{4+len(yomtzofe_roster_rows)}"
print("yom tzofe roster rows written:", len(yomtzofe_roster_rows))

wb.save("/home/claude/tapuach_report/scaffold.xlsx")

# Email -> matched Yom Tzofe registrants (name + grade), and per-family flat-fee total ($95 x however many
# participants share that family's canonical key). Family key is Parent 1 Email, falling back to the
# registrant's own Email column when Parent 1 Email is blank (this sheet has no Parent 2 Email column at all).
email_to_yomtzofe_kids = defaultdict(list)
_yomtzofe_family_kids_count = defaultdict(int)
for yrow in yomtzofe_roster_rows:
    _key = (yrow["Parent 1 Email"].strip().lower().replace("\\_", "_")
            or yrow["Email"].strip().lower().replace("\\_", "_"))
    for _e_raw in (yrow["Parent 1 Email"], yrow["Email"]):
        _e = _e_raw.strip().lower().replace("\\_", "_")
        if _e:
            email_to_yomtzofe_kids[_e].append(yrow["Participant Name"] + " (" + yrow["Grade This Year"] + ")")
    _yomtzofe_family_kids_count[_key] += 1

yomtzofe_family_fee = {}
for yrow in yomtzofe_roster_rows:
    _key = (yrow["Parent 1 Email"].strip().lower().replace("\\_", "_")
            or yrow["Email"].strip().lower().replace("\\_", "_"))
    _total = YOM_TZOFE_FEE * _yomtzofe_family_kids_count.get(_key, 0)
    for _e_raw in (yrow["Parent 1 Email"], yrow["Email"]):
        _e = _e_raw.strip().lower().replace("\\_", "_")
        if _e:
            yomtzofe_family_fee[_e] = _total

# =========================================================================
# SHEET 3d: Tet Camp Roster (snapshot) -- added Nov 3, 2026, per Michal: a new event, restricted to 9th grade
# only, with a flat $950/participant fee (no sibling discount) and scholarships supported from day one (she's
# already added a "Tet Camp" section to the Scholarships 2026-2027 sheet). Mirrors the Yom Tzofe Roster block
# above in every way EXCEPT one: as of Nov 3, 2026 there is no live "Tet Camp for payments" registration sheet
# yet -- Michal is setting one up to mirror Yom Tzofe's own columns (Participant Name, Grade This Year,
# Registration Date, Email, Parent 1 Email, Emergency Contact - First/Last Name). Until data/tetcamp_refresh.csv
# exists (same optional-file pattern as venmo_signups.csv/authorize_report.csv elsewhere in this file), this
# tab and every Tet Camp family-matching structure built from it (email_to_tetcamp_kids, tetcamp_family_fee,
# name_to_tetcamp_family_key below) are correctly EMPTY, not broken -- nothing will show as registered for Tet
# Camp and no false "no roster match" flags will fire, since there's genuinely nothing to match against yet.
# Once Michal creates that sheet and a STEP-1-equivalent live pull is added to the daily refresh (writing
# data/tetcamp_refresh.csv, same as roster_refresh.csv/yomtzofe_refresh.csv), this whole tab and every downstream
# lookup starts working with no further code changes needed here.
# =========================================================================
ws = wb.create_sheet("Tet Camp Roster")
_TETCAMP_CSV_PATH = _roster_csv("tetcamp_refresh.csv")
if os.path.exists(_TETCAMP_CSV_PATH):
    with open(_TETCAMP_CSV_PATH) as f:
        reader = csv.DictReader(f)
        tetcamp_roster_rows = list(reader)
else:
    tetcamp_roster_rows = []  # no live registration sheet yet -- see note above

ws["A1"] = (f"Registrant snapshot -- from the \"Tet Camp for payments\" sheet (once it exists; see Read Me), a live "
            f"IMPORTRANGE feed of the Tet Camp registration tab, pulled {TODAY_STR} (this report refreshes automatically every "
            f"day). Flat fee is $900/participant (no sibling discount), restricted to 9th grade only -- see Price Reference.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:F1")
ws.row_dimensions[1].height = 28

headers = ["Participant Name", "Grade", "Fee", "Registration Date", "Email", "Parent 1 Email"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

# CORRECTED -- Nov 17, 2026, per Michal. The original $950 "confirmed by Michal, Nov 3, 2026" below turned out to
# be wrong, the same category of mistake as the TET_CAMP invoice-description placeholder fixed the same day: the
# roster's own Participant Fee column and BOTH real full-payment Tet Camp receipts seen so far (Ela Gdalyahu/
# Fishler family, txn 81907000798, Nov 11; Joel Schmidt family, txn 81908971831, Nov 12) are $900.00, not $950.00
# -- confirmed by Michal against this concrete evidence. If a future receipt ever comes in at $950 instead,
# that's worth flagging immediately rather than assumed as a second full payment.
TET_CAMP_FEE = 900.0  # flat per-participant fee, 9th grade only -- corrected Nov 17, 2026, per Michal (was $950)

for i, trow in enumerate(tetcamp_roster_rows):
    vals = [trow["Participant Name"], trow.get("Grade This Year", ""), TET_CAMP_FEE, trow.get("Registration Date", ""),
            trow.get("Email", ""), trow.get("Parent 1 Email", "")]
    body_row(ws, 3+i, vals, len(vals), start_col=1)
    ws.cell(row=3+i, column=3).number_format = CURRENCY

if not tetcamp_roster_rows:
    ws.cell(row=3, column=1,
            value="Nothing to show yet -- the \"Tet Camp for payments\" registration sheet doesn't exist yet. See Read Me.").font = SUB_FONT

ws.freeze_panes = "A3"
autofit(ws, [30, 11, 10, 18, 28, 28])
ws.auto_filter.ref = f"A2:F{max(4+len(tetcamp_roster_rows), 3)}"
print("tet camp roster rows written:", len(tetcamp_roster_rows))

wb.save("/home/claude/tapuach_report/scaffold.xlsx")

# Email -> matched Tet Camp registrants (name + grade), and per-family flat-fee total ($900 x however many
# participants share that family's canonical key) -- same shape as the Yom Tzofe equivalent above.
#
# Also decomposes each participant's own roster-sheet "Participant Fee" against the flat TET_CAMP_FEE (added
# Nov 17, 2026, per Michal, same day as the Winter Camp donation fix and the $950->$900 fee correction above --
# she asked for the same donation-decomposition to be extended here too, using the shared _decompose_tiered_fee
# helper defined up near _decompose_seminar_fee above). No live case exists as of Nov 17,
# 2026 (all 3 current registrants show a clean $900, no donation folded in), but this makes Tet Camp ready the
# same way Winter Camp now is, instead of a future embedded donation here silently showing as an unexplained
# fee mismatch. tetcamp_family_fee below is set to the real flat-fee total (excluding any donation); the
# donation itself is auto-logged on the Transactions tab once the family has any Tet Camp payment -- see the
# donation auto-detection block after the Transactions loop, same mechanism as seminar_family_donation/
# winter_camp_family_donation.
email_to_tetcamp_kids = defaultdict(list)
_tetcamp_family_kids_count = defaultdict(int)
_tetcamp_family_raw_sum = defaultdict(float)
_tetcamp_family_donation_sum = defaultdict(float)
for trow in tetcamp_roster_rows:
    _key = (trow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
            or trow.get("Email", "").strip().lower().replace("\\_", "_"))
    try:
        _tc_raw = float((trow.get("Participant Fee", "") or "0").replace("$", "").replace(",", ""))
    except ValueError:
        _tc_raw = TET_CAMP_FEE  # unparsable -- treat as no donation rather than guessing
    for _e_raw in (trow.get("Parent 1 Email", ""), trow.get("Email", "")):
        _e = _e_raw.strip().lower().replace("\\_", "_")
        if _e:
            email_to_tetcamp_kids[_e].append(trow["Participant Name"] + " (" + trow.get("Grade This Year", "") + ")")
    _tetcamp_family_kids_count[_key] += 1
    if _key:
        _tetcamp_family_raw_sum[_key] += _tc_raw

tetcamp_family_fee = {}
tetcamp_family_donation = {}  # email -> (donation_amt, base_total, raw_total) for embedded-donation families
for trow in tetcamp_roster_rows:
    _key = (trow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
            or trow.get("Email", "").strip().lower().replace("\\_", "_"))
    _total = TET_CAMP_FEE * _tetcamp_family_kids_count.get(_key, 0)
    _raw_total = _tetcamp_family_raw_sum.get(_key, 0.0)
    for _e_raw in (trow.get("Parent 1 Email", ""), trow.get("Email", "")):
        _e = _e_raw.strip().lower().replace("\\_", "_")
        if _e:
            tetcamp_family_fee[_e] = _total
    # Decompose once per family (not per participant row -- the family's flat-fee TOTAL vs. the family's raw
    # roster-fee TOTAL), since a donation is added once per order, not necessarily on a specific child's row.
    _tc_base, _tc_donation = _decompose_tiered_fee(_raw_total, _total)
    if _tc_donation:
        for _e_raw in (trow.get("Parent 1 Email", ""), trow.get("Email", "")):
            _e = _e_raw.strip().lower().replace("\\_", "_")
            if _e:
                tetcamp_family_donation[_e] = (_tc_donation, _total, _raw_total)

# =========================================================================
# SHEET 3d-2: Mid-Year Seminar Roster (snapshot) -- added Dec 17, 2026, per Michal: a new event, flat
# $145/participant for everyone (no sibling discount), scholarships through the Scholarships sheet. Wired the same
# way as Tet Camp (flat fee, optional roster file, embedded-donation check against the sheet's Participant Fee).
# Its registration sheet ("Mid-Year Seminar for Payments") has the Winter Camp sheet's columns; the daily run
# writes it to data/midyear_refresh.csv. Until that file exists everything built from it is empty, not broken.
# The Authorize.net Invoice Description is CONFIRMED from two real receipts (Dikla Yerushalmi, Dec 14, 2026, txn
# 81955466478; Michal Sheves, Dec 17, 2026, txn 81959594951): "Tapuach - Mid-Year Seminar 2026-27".
# =========================================================================
ws = wb.create_sheet("Mid-Year Seminar Roster")
_MIDYEAR_CSV_PATH = _roster_csv("midyear_refresh.csv")
if os.path.exists(_MIDYEAR_CSV_PATH):
    with open(_MIDYEAR_CSV_PATH) as f:
        reader = csv.DictReader(f)
        midyear_roster_rows = [r for r in reader if (r.get("Participant Name") or "").strip()]
else:
    midyear_roster_rows = []  # registration sheet not pulled yet

# Two prices, per Michal, Dec 29, 2026: $145 per participant is the SUBSIDIZED price, $330 the FULL price. The
# family picks one at checkout; the registration sheet has no price column, so which one they picked is read
# from what they paid (see "Mid-Year Seminar: which price did each family pick" after the Transactions loop).
# A family that has registered but not paid yet is expected at the subsidized price until a payment shows
# otherwise. MIDYEAR_SEMINAR_FEE stays the subsidized price everywhere it was the flat fee before.
MIDYEAR_SEMINAR_FEE = 145.0       # subsidized price per participant (was the single flat fee from Dec 17, 2026)
MIDYEAR_SEMINAR_FEE_FULL = 330.0  # full price per participant

ws["A1"] = (f"Registrant snapshot -- from the \"Mid-Year Seminar for Payments\" sheet, pulled {TODAY_STR} (this report "
            f"refreshes automatically every day). Two prices per participant, the family's choice at checkout: "
            f"${MIDYEAR_SEMINAR_FEE:.0f} subsidized or ${MIDYEAR_SEMINAR_FEE_FULL:.0f} full (no sibling discount). The Fee "
            f"column shows the price read from what the family paid; before a payment it shows the subsidized price. "
            f"See Price Reference.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:F1")
ws.row_dimensions[1].height = 28

headers = ["Participant Name", "Grade", "Fee", "Registration Date", "Email", "Parent 1 Email"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

for i, mrow in enumerate(midyear_roster_rows):
    vals = [mrow["Participant Name"], mrow.get("Grade This Year", ""), MIDYEAR_SEMINAR_FEE, mrow.get("Registration Date", ""),
            mrow.get("Email", ""), mrow.get("Parent 1 Email", "")]
    body_row(ws, 3+i, vals, len(vals), start_col=1)
    ws.cell(row=3+i, column=3).number_format = CURRENCY

if not midyear_roster_rows:
    ws.cell(row=3, column=1,
            value="Nothing to show yet -- no registrations pulled from the \"Mid-Year Seminar for Payments\" sheet yet. See Read Me.").font = SUB_FONT

ws.freeze_panes = "A3"
autofit(ws, [30, 11, 10, 18, 28, 28])
ws.auto_filter.ref = f"A2:F{max(4+len(midyear_roster_rows), 3)}"
print("mid-year seminar roster rows written:", len(midyear_roster_rows))

wb.save("/home/claude/tapuach_report/scaffold.xlsx")

email_to_midyear_kids = defaultdict(list)
_midyear_family_kids_count = defaultdict(int)
_midyear_family_raw_sum = defaultdict(float)
_midyear_family_donation_sum = defaultdict(float)
for mrow in midyear_roster_rows:
    _key = (mrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
            or mrow.get("Email", "").strip().lower().replace("\\_", "_"))
    try:
        _my_raw = float((mrow.get("Participant Fee", "") or str(MIDYEAR_SEMINAR_FEE)).replace("$", "").replace(",", ""))
    except ValueError:
        _my_raw = MIDYEAR_SEMINAR_FEE  # unparsable -- treat as no donation rather than guessing
    for _e_raw in (mrow.get("Parent 1 Email", ""), mrow.get("Email", "")):
        _e = _e_raw.strip().lower().replace("\\_", "_")
        if _e:
            email_to_midyear_kids[_e].append(mrow["Participant Name"] + " (" + mrow.get("Grade This Year", "") + ")")
    _midyear_family_kids_count[_key] += 1
    if _key:
        _midyear_family_raw_sum[_key] += _my_raw

midyear_family_fee = {}
midyear_family_donation = {}  # email -> (donation_amt, base_total, raw_total) for embedded-donation families
for mrow in midyear_roster_rows:
    _key = (mrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
            or mrow.get("Email", "").strip().lower().replace("\\_", "_"))
    _total = MIDYEAR_SEMINAR_FEE * _midyear_family_kids_count.get(_key, 0)
    _raw_total = _midyear_family_raw_sum.get(_key, 0.0)
    for _e_raw in (mrow.get("Parent 1 Email", ""), mrow.get("Email", "")):
        _e = _e_raw.strip().lower().replace("\\_", "_")
        if _e:
            midyear_family_fee[_e] = _total
    _my_base, _my_donation = _decompose_tiered_fee(_raw_total, _total)
    if _my_donation:
        for _e_raw in (mrow.get("Parent 1 Email", ""), mrow.get("Email", "")):
            _e = _e_raw.strip().lower().replace("\\_", "_")
            if _e:
                midyear_family_donation[_e] = (_my_donation, _total, _raw_total)

# =========================================================================
# SHEET 3e: Winter Camp Roster (snapshot) -- added Nov 11, 2026, per Michal: a new event, open to grades
# 3rd-12th, with a GRADE-TIERED flat fee (no sibling discount) -- $405/participant for grades 3rd-9th,
# $320/participant for grades 10th-12th. This is a DIFFERENT shape than every flat-fee event so far (Yom
# Tzofe/Tet Camp are a single number) -- a family's total here is the SUM of each registered kid's own tier,
# not one fee times a headcount, so this needs its own per-grade fee lookup (_winter_camp_fee_for_grade below)
# rather than reusing the TET_CAMP_FEE-style single constant. Scholarships and withdrawals are both supported
# from day one (per Michal), same as Tet Camp. Mirrors the Tet Camp Roster block above in every other way:
# as of Nov 11, 2026 there is no live "Winter Camp for payments" registration sheet yet -- Michal says she'll
# create one in the next few days, assumed to mirror Yom Tzofe/Tet Camp's own columns (Participant Name, Grade
# This Year, Registration Date, Email, Parent 1 Email, Emergency Contact - First/Last Name) until confirmed
# otherwise. Until data/winter_camp_refresh.csv exists (same optional-file pattern as tetcamp_refresh.csv
# above), this tab and every Winter Camp family-matching structure built from it (email_to_winter_camp_kids,
# winter_camp_family_fee, name_to_winter_camp_family_key below) are correctly EMPTY, not broken -- nothing will
# show as registered for Winter Camp and no false "no roster match" flags will fire, since there's genuinely
# nothing to match against yet. Once Michal creates that sheet and a STEP-1-equivalent live pull is added to the
# daily refresh (writing data/winter_camp_refresh.csv), this whole tab and every downstream lookup starts
# working with no further code changes needed here.
# =========================================================================
ws = wb.create_sheet("Winter Camp Roster")
_WINTER_CAMP_CSV_PATH = _roster_csv("winter_camp_refresh.csv")
if os.path.exists(_WINTER_CAMP_CSV_PATH):
    with open(_WINTER_CAMP_CSV_PATH) as f:
        reader = csv.DictReader(f)
        winter_camp_roster_rows = list(reader)
else:
    winter_camp_roster_rows = []  # no live registration sheet yet -- see note above

ws["A1"] = (f"Registrant snapshot -- from the \"Winter Camp for payments\" sheet (once it exists; see Read Me), a live "
            f"IMPORTRANGE feed of the Winter Camp registration tab, pulled {TODAY_STR} (this report refreshes automatically "
            f"every day). Fee is GRADE-TIERED (no sibling discount): $405/participant for grades 3rd-9th, $320/participant "
            f"for grades 10th-12th -- see Price Reference. Open to grades 3rd-12th; registration closes Dec 13, 2026.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:F1")
ws.row_dimensions[1].height = 28

headers = ["Participant Name", "Grade", "Fee", "Registration Date", "Email", "Parent 1 Email"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

WINTER_CAMP_FEE_LOWER = 405.0  # grades 3rd-9th, per participant -- confirmed by Michal, Nov 11, 2026
WINTER_CAMP_FEE_UPPER = 320.0  # grades 10th-12th, per participant -- confirmed by Michal, Nov 11, 2026

def _winter_camp_fee_for_grade(grade_str):
    """Per-participant Winter Camp fee for a raw 'Grade This Year' value (e.g. '9th Grade', '11th Grade') --
    $405 for grades 3-9, $320 for grades 10-12. Returns None if no leading grade number can be parsed, or if the
    parsed grade falls outside the registered 3rd-12th range, so a family's total is never silently
    miscalculated off a blank/unexpected value -- see where this is consumed below."""
    m = re.match(r"\s*(\d+)", grade_str or "")
    if not m:
        return None
    g = int(m.group(1))
    if 3 <= g <= 9:
        return WINTER_CAMP_FEE_LOWER
    elif 10 <= g <= 12:
        return WINTER_CAMP_FEE_UPPER
    return None  # outside the registered grade range -- shouldn't happen, but don't guess

# Per-participant Winter Camp fees confirmed by Michal that differ from the grade tier. Added Dec 11, 2026:
# Penny Shleifer picked the $405 option when registering Daniel (12th grade, tier $320) and paid $405; Michal:
# "she picked the wrong option, keep it that way" -- so his fee is $405, not an $85 overpayment to chase.
# Keyed by the roster's Participant Name, lowercase.
WINTER_CAMP_FEE_OVERRIDES = {
    "shleifer, daniel": 405.0,
}

def _winter_camp_fee_for_row(wrow):
    _ov = WINTER_CAMP_FEE_OVERRIDES.get(" ".join((wrow.get("Participant Name") or "").strip().lower().split()))
    return _ov if _ov is not None else _winter_camp_fee_for_grade(wrow.get("Grade This Year", ""))

for i, wrow in enumerate(winter_camp_roster_rows):
    _wc_grade = wrow.get("Grade This Year", "")
    _wc_fee = _winter_camp_fee_for_row(wrow)
    vals = [wrow["Participant Name"], _wc_grade, _wc_fee if _wc_fee is not None else "?? (grade not recognized)",
            wrow.get("Registration Date", ""), wrow.get("Email", ""), wrow.get("Parent 1 Email", "")]
    body_row(ws, 3+i, vals, len(vals), start_col=1)
    if isinstance(vals[2], (int, float)):
        ws.cell(row=3+i, column=3).number_format = CURRENCY

if not winter_camp_roster_rows:
    ws.cell(row=3, column=1,
            value="Nothing to show yet -- the \"Winter Camp for payments\" registration sheet doesn't exist yet. See Read Me.").font = SUB_FONT

ws.freeze_panes = "A3"
autofit(ws, [30, 11, 10, 18, 28, 28])
ws.auto_filter.ref = f"A2:F{max(4+len(winter_camp_roster_rows), 3)}"
print("winter camp roster rows written:", len(winter_camp_roster_rows))

wb.save("/home/claude/tapuach_report/scaffold.xlsx")

# Email -> matched Winter Camp registrants (name + grade), and per-family fee total -- unlike every prior
# event's family-fee dict, this SUMS each kid's own tiered fee rather than multiplying a flat constant by
# kid-count, since siblings in different grade bands owe different amounts (e.g. a 7th grader + an 11th grader
# = $405 + $320 = $725, not $405 x 2 or $320 x 2).
#
# Also decomposes each participant's own roster-sheet "Participant Fee" against their expected tiered price
# (added Nov 17, 2026, per Michal -- see _decompose_tiered_fee above) since, same as Seminar, some families'
# Winter Camp Roster fee bakes in a voluntary Donation Add-on instead of keeping it separate. A scan of the full
# roster that day found 5 real cases, all clean donation-tier amounts: Conde/Rafael (+$25), Novak/Sophie
# (+$200), Bitner/Ayelet (+$25), Tal/Shakked (+$25), Franklin/Itay (+$25). winter_camp_family_fee below is set
# to the real tiered total (excluding any donation); the donation itself is auto-logged on the Transactions tab
# once the family has any Winter Camp payment -- see the donation auto-detection block after the Transactions
# loop, same mechanism as seminar_family_donation.
# _winter_camp_row_key -- added Nov 26, 2026, per Michal: a real automated run found a Winter Camp
# registration row (Lihi Shuster) with ALL THREE email columns blank (Parent 1 Email, Email, Parent 2 Email)
# -- a real payment from "Tal Shuster" (her mother) then had nothing to match against at all, because every
# dict below (this one, winter_camp_family_fee, AND the Emergency Contact name-fallback two sections down)
# used to require a non-empty email before registering ANYTHING for a row, so a no-email family silently
# dropped out of every lookup -- even the Emergency Contact fallback that exists for exactly this situation
# (it found "tal shuster" as the Emergency Contact on file, matching the payer's name, but could never surface
# it since `if fam_email and ec_nm` skipped the row entirely when fam_email was ""). This gives every row a
# non-empty key to register under: a real email when one exists (unchanged), or else a placeholder scoped to
# that one participant's own name -- not shared across siblings, since there's no real identifier left to
# group them by once every email column is blank. Also now falls back to Parent 2 Email before the
# placeholder (previously only part of this file's indexing honored Parent 2 Email; the fee-total side did
# not, a separate latent mismatch fixed here too).
def _winter_camp_row_key(wrow):
    return (wrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
            or wrow.get("Email", "").strip().lower().replace("\\_", "_")
            or wrow.get("Parent 2 Email", "").strip().lower().replace("\\_", "_")
            or f"no-email:winter-camp:{wrow.get('Participant Name', '').strip().lower()}")

email_to_winter_camp_kids = defaultdict(list)
_winter_camp_family_fee_sum = defaultdict(float)
_winter_camp_family_raw_sum = defaultdict(float)
_winter_camp_family_donation_sum = defaultdict(float)
for wrow in winter_camp_roster_rows:
    _key = _winter_camp_row_key(wrow)
    _wc_grade = wrow.get("Grade This Year", "")
    _wc_fee = _winter_camp_fee_for_row(wrow) or 0.0  # unrecognized grade contributes $0 rather than crashing --
                                                              # shouldn't happen given registration is 3rd-12th only
    try:
        _wc_raw = float((wrow.get("Participant Fee", "") or "0").replace("$", "").replace(",", ""))
    except ValueError:
        _wc_raw = _wc_fee  # unparsable -- treat as no donation rather than guessing
    _wc_base, _wc_donation = _decompose_tiered_fee(_wc_raw, _wc_fee if _wc_fee else None)
    # Indexes Parent 2 Email too (added Nov 18, 2026, per Michal -- Winter Camp's roster sheet has its own
    # "Parent 2 Email"/"Parent 2 Contact Name" columns, same as Seminar's, but until now only Parent 1
    # Email/"Email" were indexed here, so a family paying from Parent 2's own email/name had to fall back to
    # the Emergency Contact name-match below, which only saves the day when the payer's name happens to match
    # the Emergency Contact on file (it did for the Sharon Peled/Zeevi case seen today, but can't be relied on).
    # When NONE of the three real columns are filled in, indexes under the same placeholder _key instead (see
    # _winter_camp_row_key above), so this family isn't invisible to the lookup entirely.
    _wc_real_emails = [_e_raw.strip().lower().replace("\\_", "_")
                        for _e_raw in (wrow.get("Parent 1 Email", ""), wrow.get("Email", ""), wrow.get("Parent 2 Email", ""))
                        if _e_raw.strip()]
    for _e in (_wc_real_emails or [_key]):
        email_to_winter_camp_kids[_e].append(wrow["Participant Name"] + " (" + _wc_grade + ")")
    _winter_camp_family_fee_sum[_key] += _wc_fee
    _winter_camp_family_raw_sum[_key] += _wc_raw
    _winter_camp_family_donation_sum[_key] += _wc_donation

winter_camp_family_fee = {}
winter_camp_family_donation = {}  # email -> (donation_amt, base_total, raw_total) for embedded-donation families
for wrow in winter_camp_roster_rows:
    _key = _winter_camp_row_key(wrow)
    _total = _winter_camp_family_fee_sum.get(_key, 0.0)
    _donation_total = _winter_camp_family_donation_sum.get(_key, 0.0)
    _raw_total = _winter_camp_family_raw_sum.get(_key, 0.0)
    _wc_real_emails = [_e_raw.strip().lower().replace("\\_", "_")
                        for _e_raw in (wrow.get("Parent 1 Email", ""), wrow.get("Email", ""), wrow.get("Parent 2 Email", ""))
                        if _e_raw.strip()]
    for _e in (_wc_real_emails or [_key]):
        winter_camp_family_fee[_e] = _total
        if _donation_total:
            winter_camp_family_donation[_e] = (_donation_total, _total, _raw_total)

# =========================================================================
# SHEET 3f: Shachbag Camp Roster (snapshot) -- added Nov 18, 2026, per Michal: a brand-new camp, "Tapuach -
# Shachbag Camp 2026-27", flat $1030/participant fee (no sibling discount confirmed yet -- treated the same as
# Tet Camp unless Michal says otherwise). 3 real transactions came in (Sharon Peled $1,030, Shiri Amoray
# $1,030, Meital Ofri $206) before build.py had any classification rule for this event's Authorize.net
# description, so they fell through to the catch-all/unclassified bucket on today's automated run -- Meital
# Ofri's $206 looks like a partial/installment payment toward the $1,030 total, so this event supports
# installment plans same as Seminar/Annual.
#
# UPDATED Nov 18, 2026, per Michal: the real "Shachbag Camp for Payments" sheet now exists (she shared the
# live link the same day she confirmed the $1,030 flat fee), so this is no longer an empty-dict placeholder --
# it's live from day one. Its column shape is NOT the same as Tet Camp/Yom Tzofe's: there is no "Parent 1
# Email"/"Parent 1 Contact Name" at all -- instead "Registered by Participant Name" holds the registering
# parent's name and "Email" holds an email on file for the registration (confirmed NOT reliably the billing
# email: all 3 real transactions so far -- Sharon Peled, Shiri Amoray, Meital Ofri -- paid from a different
# email than this column shows for their kid's row, e.g. Sharon paid from sp2016@columbia.edu but her row's
# Email column is sharonpeled1@gmail.com). So unlike every other event, EMAIL-based matching is expected to
# fail routinely here and the NAME fallback (via name_to_shachbag_family_key, keyed off "Registered by
# Participant Name" below) is the primary, not backup, path -- confirmed working for all 3 real transactions.
# =========================================================================
ws = wb.create_sheet("Shachbag Camp Roster")
_SHACHBAG_CSV_PATH = _roster_csv("shachbag_refresh.csv")
if os.path.exists(_SHACHBAG_CSV_PATH):
    with open(_SHACHBAG_CSV_PATH) as f:
        reader = csv.DictReader(f)
        shachbag_roster_rows = list(reader)
else:
    shachbag_roster_rows = []  # no live registration sheet yet -- see note above

ws["A1"] = (f"Registrant snapshot -- from the \"Shachbag Camp for Payments\" sheet, a live IMPORTRANGE feed of the "
            f"Shachbag Camp registration tab, pulled {TODAY_STR} (this report refreshes automatically every day). "
            f"Flat fee is $1,030/participant -- see Price Reference.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:F1")
ws.row_dimensions[1].height = 28

headers = ["Participant Name", "Grade", "Fee", "Registration Date", "Registered By", "Email"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

SHACHBAG_CAMP_FEE = 1030.0  # flat per-participant fee -- confirmed by Michal, Nov 18, 2026
# Added Dec 11, 2026, per Michal: families who joined very late pay $1,270, because flight prices went up. The
# registration sheet's own "Participant Fee" column carries it (first seen Dec 9, 2026: Floman, Yuval and Bar
# Siman Tov, Uri), so a row is priced $1,270 only when that column says exactly $1,270; anything else is $1,030.
SHACHBAG_CAMP_FEE_LATE = 1270.0

def _shachbag_row_fee(hrow):
    try:
        _raw = float((hrow.get("Participant Fee") or "").replace("$", "").replace(",", ""))
    except ValueError:
        return SHACHBAG_CAMP_FEE
    return SHACHBAG_CAMP_FEE_LATE if abs(_raw - SHACHBAG_CAMP_FEE_LATE) < 0.01 else SHACHBAG_CAMP_FEE

for i, hrow in enumerate(shachbag_roster_rows):
    vals = [hrow["Participant Name"], hrow.get("Grade This Year", ""), _shachbag_row_fee(hrow), hrow.get("Registration Date", ""),
            hrow.get("Registered by Participant Name", ""), hrow.get("Email", "")]
    body_row(ws, 3+i, vals, len(vals), start_col=1)
    ws.cell(row=3+i, column=3).number_format = CURRENCY

if not shachbag_roster_rows:
    ws.cell(row=3, column=1,
            value="Nothing to show yet -- the \"Shachbag Camp for Payments\" registration sheet doesn't exist yet. See Read Me.").font = SUB_FONT

ws.freeze_panes = "A3"
autofit(ws, [30, 11, 10, 18, 22, 28])
ws.auto_filter.ref = f"A2:F{max(4+len(shachbag_roster_rows), 3)}"
print("shachbag camp roster rows written:", len(shachbag_roster_rows))

wb.save("/home/claude/tapuach_report/scaffold.xlsx")

# Email -> matched Shachbag Camp registrants (name + grade), and per-family flat-fee total -- keyed off the
# sheet's one "Email" column (there's no separate parent-email column here, unlike Tet Camp/Yom Tzofe -- see
# note above). No donation decomposition yet (no confirmed donation case; would decompose the roster's own
# Participant Fee column against SHACHBAG_CAMP_FEE the same way _decompose_tiered_fee does for Tet Camp/Winter
# Camp, if Michal confirms a real case).
email_to_shachbag_kids = defaultdict(list)
_shachbag_family_kids_count = defaultdict(int)
_shachbag_family_fee_sum = defaultdict(float)
for hrow in shachbag_roster_rows:
    _key = hrow.get("Email", "").strip().lower().replace("\\_", "_")
    if _key:
        email_to_shachbag_kids[_key].append(hrow["Participant Name"] + " (" + hrow.get("Grade This Year", "") + ")")
    _shachbag_family_kids_count[_key] += 1
    _shachbag_family_fee_sum[_key] += _shachbag_row_fee(hrow)

shachbag_family_fee = {}
for hrow in shachbag_roster_rows:
    _key = hrow.get("Email", "").strip().lower().replace("\\_", "_")
    if not _key:
        continue
    _total = _shachbag_family_fee_sum.get(_key, 0.0)
    shachbag_family_fee[_key] = _total

# =========================================================================
# SHEET 4: Transactions
# =========================================================================
ANNUAL = "Shevet Tapuach - Annual Membership Payment Page 2026-27"
SEMINAR = "Shevet Tapuach - Opening Seminar 2026-27"
YOM_TZOFE = "Shevet Tapuach - Yom Tzofe 2026"
# CONFIRMED -- corrected Nov 17, 2026, per Michal, from the first real Tet Camp receipt (Ela Gdalyahu, $900,
# txn 81907000798, Nov 11, 2026): the real Authorize.net Invoice Description is "Tapuach - Tet Camp 2026-27" --
# NO "Shevet" prefix (unlike every other event) and a "-27" suffix, neither of which the original guessed
# placeholder ("Shevet Tapuach - Tet Camp 2026") had. That mismatch sent this and every other real Tet Camp
# receipt silently to Tapuach Store instead -- exactly the failure mode the placeholder's own prior comment
# warned about. Any transaction already misclassified as Store under the old placeholder will reclassify as
# Tet Camp automatically on this and future runs, no backfill needed (the Transactions tab is rebuilt fresh
# from source data every time).
TET_CAMP = "Tapuach - Tet Camp 2026-27"
# CONFIRMED -- added Dec 17, 2026, per Michal, from two real receipts carrying exactly this Invoice Description
# (see the Mid-Year Seminar Roster section above). Until this constant existed those receipts sat under Tapuach
# Store, flagged "Unrecognized description -- check".
MIDYEAR_SEMINAR = "Tapuach - Mid-Year Seminar 2026-27"

def _is_midyear_text(text):
    """True for free text naming the Mid-Year Seminar ("Mid-Year Seminar", "mid year seminar", "Midyear"...).
    Must be checked BEFORE any plain "seminar" test, which means the Opening Seminar."""
    return bool(re.search(r"mid[\s\-\u2010-\u2015]*year", (text or "").lower()))
# CONFIRMED -- added Nov 11, 2026, per Michal: unlike TET_CAMP above, this is NOT a guessed placeholder -- Michal
# gave this exact string directly as the Authorize.net payment page Description for the new Winter Camp event.
WINTER_CAMP = "Shevet Tapuach - Winter Camp 2026-27"
# CONFIRMED -- added Nov 18, 2026, per Michal, directly from today's automated run surfacing 3 real
# transactions under this exact Authorize.net Invoice Description ("Tapuach - Shachbag Camp 2026-27", no
# "Shevet" prefix and a "-27" suffix, same shape as TET_CAMP above) -- not a guessed placeholder.
SHACHBAG_CAMP = "Tapuach - Shachbag Camp 2026-27"
STORE = "Tapuach Store (merchandise -- not a signup fee)"

# Known test accounts -- confirmed by Michal, Nov 3, 2026: "Yaniv Biran" (kroitero94@gmail.com) is her own test
# account, used to smoke-test the signup/payment flow for a new event before it goes live to real families --
# usually a sub-$1 card-verification-style charge, not a real due. He was previously handled with one-off notes on
# individual transactions (see the old SPECIAL_NOTES/notes_map entries this replaced), but Michal wants him fully
# disregarded everywhere from here on, not just annotated, so he's excluded upstream instead: filtered out of
# `transactions` right below (which is what the Transactions/Signups/Donations/Store Purchases tabs and the
# Dashboard are all built from) AND skipped in the Reconciliation gap-check below (which reads Authorize.net's own
# report independently of `transactions`, so it needs its own matching skip or his real, approved test charge
# would show up there as a false "gap worth investigating"). He has never actually registered a child on any
# roster (confirmed against the live Annual Roster, Nov 3, 2026), so there is nothing to clean up on that side.
TEST_ACCOUNT_EMAILS = {
    "kroitero94@gmail.com",
}

# Known payer-name corrections -- confirmed by Michal, not guessed. Applied to the raw Authorize.net payer name
# everywhere one gets looked up against stored records: the roster alias_map fallback below, AND the Withdrawals
# "already removed from the roster, don't flag" check (withdrawn_name_signup, see "Withdrawals, part 1" below) --
# both are deliberately strict exact-match, since fuzzy name matching risks silently misattributing one family's
# payment to another, so a real mismatch needs an explicit, confirmed correction rather than a fuzzy-match
# heuristic. Two kinds of mismatch end up here:
#   - A spelling variant of the SAME person between the Authorize.net billing name and how they're on file.
#     Confirmed Oct 30, 2026: "Shay Zurim" (billing name) = "Shai Zurim" (Annual Roster's Parent 2 Contact Name
#     for Ella Zurim -- see the Yom Tzofe cross-reference above). "Shani Vahniah" (billing name) = "Shani Vahnish"
#     (the spelling on the Withdrawals helper sheet, for withdrawn participant "Vahnish, Naomi").
#   - A DIFFERENT co-parent paying, for a family that has since fully withdrawn and been removed from the live
#     roster -- so there's no Parent 1/Parent 2 roster row left anywhere to cross-reference the way the Yom Tzofe
#     fix above does for still-registered families. Confirmed Oct 30, 2026: "Matan Golan" paid for his and Reut
#     Golan's two withdrawn kids (Yaela and Tamar Golan) -- the Withdrawals sheet is logged under Reut Golan's
#     name, so this maps his payment to hers for matching purposes.
# Add future confirmed corrections here the same way, lowercase on both sides.
KNOWN_PAYER_NAME_ALIASES = {
    "shay zurim": "shai zurim",
    "shani vahniah": "shani vahnish",
    "matan golan": "reut golan",
    # Added Nov 26, 2026, per Michal's automated run flagging a withdrawal row that didn't resolve to a family:
    # Romm Kritzman's mother paid as "Morielle Lotan" on Authorize.net (txn 81822331759, Sep 26, credited back
    # txn 121946555504, Nov 25) but is logged on the Withdrawals helper sheet as "Morielle I Lotan" (with a
    # middle initial) -- same exact bug class as the Vahnish/Golan cases above (billing name vs. Withdrawals-
    # sheet name mismatch), just a middle-initial variant instead of a surname/co-parent one. Without this, both
    # her Annual transactions show "No roster match found" (the withdrawn_name_signup safety net never matches,
    # same middle-initial mismatch) instead of the expected "withdrew from this signup" note, AND her Withdrawals
    # tab row shows "No matching parent name found" instead of resolving.
    "morielle lotan": "morielle i lotan",
}

# Participant (child) name -> family email. Used ONLY to match Venmo-paid signups (see the Venmo block below) --
# Michal logs the participant's actual name on her "Venmo signups for tracker" helper sheet, which is far more
# reliable than trying to fuzzy-match a Venmo display name to a parent's roster name (the approach used for
# Authorize.net's name-fallback matching above/below).
child_name_to_family_email = {}
for rr in roster_rows:
    _child_key = rr["Contact Name"].strip().lower()
    _fam_email = rr["Parent 1 Email"].strip().lower() or rr["Parent 2 Email"].strip().lower() or rr["Email"].strip().lower()
    if _child_key and _fam_email:
        child_name_to_family_email.setdefault(_child_key, _fam_email)

child_name_to_seminar_family_email = {}
for srow in seminar_roster_rows:
    _child_key = srow["Participant Name"].strip().lower()
    _fam_email = (srow["Parent 1 Email"].strip().lower().replace("\\_", "_")
                  or srow["Parent 2 Email"].strip().lower().replace("\\_", "_"))
    if _child_key and _fam_email:
        child_name_to_seminar_family_email.setdefault(_child_key, _fam_email)

child_name_to_yomtzofe_family_email = {}
for yrow in yomtzofe_roster_rows:
    _child_key = yrow["Participant Name"].strip().lower()
    _fam_email = (yrow["Parent 1 Email"].strip().lower().replace("\\_", "_")
                  or yrow["Email"].strip().lower().replace("\\_", "_"))
    if _child_key and _fam_email:
        child_name_to_yomtzofe_family_email.setdefault(_child_key, _fam_email)

child_name_to_midyear_family_email = {}
for mrow in midyear_roster_rows:
    _child_key = mrow["Participant Name"].strip().lower()
    _fam_email = (mrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
                  or mrow.get("Email", "").strip().lower().replace("\\_", "_"))
    if _child_key and _fam_email:
        child_name_to_midyear_family_email.setdefault(_child_key, _fam_email)

child_name_to_tetcamp_family_email = {}
for trow in tetcamp_roster_rows:
    _child_key = trow["Participant Name"].strip().lower()
    _fam_email = (trow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
                  or trow.get("Email", "").strip().lower().replace("\\_", "_"))
    if _child_key and _fam_email:
        child_name_to_tetcamp_family_email.setdefault(_child_key, _fam_email)

child_name_to_winter_camp_family_email = {}
for wrow in winter_camp_roster_rows:
    _child_key = wrow["Participant Name"].strip().lower()
    _fam_email = (wrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
                  or wrow.get("Email", "").strip().lower().replace("\\_", "_"))
    if _child_key and _fam_email:
        child_name_to_winter_camp_family_email.setdefault(_child_key, _fam_email)

# Added Nov 18, 2026, per Michal -- same no-op-until-the-roster-exists shape as the others above, ready for
# Shachbag Camp Venmo signups the moment data/shachbag_refresh.csv exists.
child_name_to_shachbag_family_email = {}
for hrow in shachbag_roster_rows:
    _child_key = hrow["Participant Name"].strip().lower()
    _fam_email = hrow.get("Email", "").strip().lower().replace("\\_", "_")
    if _child_key and _fam_email:
        child_name_to_shachbag_family_email.setdefault(_child_key, _fam_email)

# Full transaction set. Originally rebuilt Aug 21, 2026 after discovering that an earlier pass had only captured
# 18 of the ~81 real receipt emails (Gmail groups receipts into threads and a quick search only previews the ~5
# oldest messages per thread -- the full thread had to be pulled explicitly to see everything). Staged as CSVs from
# the "Merchant Email Receipt" Gmail threads, then merged and deduped by Transaction ID. Refreshed Aug 23, 2026
# with a new thread of receipts from Aug 22-23, and again Aug 28, 2026 with a thread covering Aug 24-28 (58 more
# transactions, pulled via full get_thread rather than the truncated search preview).
#
# Loads EVERY data/thread_*.csv file rather than a hardcoded list (changed Aug 28, 2026 when daily automated
# refreshes were set up) -- each new batch of receipts just needs to be saved as its own new thread_<daterange>.csv
# in that folder; dedup by Transaction ID below means old files never need to be touched or merged by hand.
import re
from datetime import datetime as _dt

def _load_tx_csv(path):
    with open(path) as f:
        return list(csv.DictReader(f))

_raw_tx = []
for _path in sorted(glob.glob(os.path.join(DATA_DIR, "thread_*.csv"))):
    _raw_tx += _load_tx_csv(_path)

# Added Dec 11, 2026, per Michal's review: a receipt row whose Transaction ID isn't a plausible Authorize.net ID
# (11+ digits, digits only) is dropped here and reported, instead of being counted. Found from a real case: the
# backup file thread_2026-10-08_to_2026-10-15.csv is a re-typed copy of rows that also exist in
# thread_2026-10-07_to_2026-10-16.csv, and it carries Roey Steinhorn's $95 Yom Tzofe payment (real ID
# 81849794009) a second time under the 10-digit ID "8184979009" -- one digit dropped while typing. Dedup is by
# ID, so both copies were counted and his Yom Tzofe row showed $190 paid against $95. Content-based dedup is
# deliberately NOT used (two real charges can share the same second, amount and invoice -- see txn_notes), so
# the ID shape is the check.
_TXNID_RE = re.compile(r"\d{11,13}")
malformed_txn_rows = []  # raw receipt rows dropped for a malformed Transaction ID -- listed on the Reconciliation tab
_seen_txnid = set()
_dedup_tx = []
for _r in _raw_tx:
    _tid_raw = (_r.get("txnid") or "").strip()
    if not _TXNID_RE.fullmatch(_tid_raw):
        if _tid_raw not in {m["txnid"].strip() for m in malformed_txn_rows}:
            malformed_txn_rows.append(_r)
        continue
    if _r["txnid"] in _seen_txnid:
        continue
    _seen_txnid.add(_r["txnid"])
    _dedup_tx.append(_r)
if malformed_txn_rows:
    print("receipt rows DROPPED for a malformed Transaction ID:", len(malformed_txn_rows), "|",
          "; ".join(f"{m['txnid']} ({m['name']}, ${m['amount']}, {m['datetime']})" for m in malformed_txn_rows))

# Added Dec 11, 2026, per Michal's review: Authorize.net's own report (data/authorize_report.csv, the same file
# the Reconciliation tab reads further down) marks a charge that was cancelled before it settled with Action
# Code "VOID" and a $0 amount. The receipt email for that charge had already gone out, so it was sitting in
# thread_*.csv as a normal payment and being counted as money received. Three real cases through Nov 30, 2026:
# Shira Witelson $710.00 (Sep 24 -- replaced the next morning by two $88.75 installment plans), an unnamed
# $92.50 "Yearly payment -" (Oct 19 -- re-keyed four minutes later as Ronit Grofman's), and Roni Gamlieli
# $131.67 (Oct 25 -- part of her withdrawal: $131.67 voided + $101.67 credited = the $233.34 Michal logged).
# A voided charge now stays on the Transactions tab for a complete ledger, but at $0 with a note. The report
# is refreshed by hand every few weeks, so a void is only picked up once the report covering it is loaded.
_report_action_by_txnid = {}
_AUTH_REPORT_PATH_EARLY = os.path.join(DATA_DIR, "authorize_report.csv")
if os.path.exists(_AUTH_REPORT_PATH_EARLY):
    with open(_AUTH_REPORT_PATH_EARLY, newline="") as f:
        for _rr in csv.DictReader(f):
            _tid = (_rr.get("Transaction ID") or "").strip()
            if _tid:
                _report_action_by_txnid[_tid] = (_rr.get("Action Code") or "").strip().upper()
void_notes = {}          # txn_id -> note for a charge Authorize.net reports as VOID (counted as $0)
# Added Dec 11, 2026, per Michal: card payments keyed in with Authorize.net's generic "Goods or Services"
# description that she has confirmed are parents paying their own costs for coming to chaperone at a camp, plus
# their background checks. Not a signup fee and not merchandise. Handled "like donations" (her choice): the
# money counts toward the camp it was for (Dashboard by-signup-type lines, Payout by Event), and is ALSO shown
# on its own "Chaperone costs / background checks" line/column as a subset. It never counts toward a family's
# own signup balance: on Transactions the row's Signup is the camp's chaperone label below, not the camp's
# signup string, so Signups' formulas (exact match on the signup string) don't pick it up.
# Keyed by Transaction ID on purpose: a NEW "Goods or Services" receipt is still flagged until Michal says what
# it was for -- then add its Transaction ID here with the event it belongs to.
CHAPERONE_PAYMENTS = {
    "81937211922": WINTER_CAMP,  # Yair Hogri, Dec 1, 2026, $100
    "81940753822": WINTER_CAMP,  # David Brutman, Dec 3, 2026, $60
}
CHAPERONE_SUFFIX = " -- chaperone costs / background check"
CHAPERONE_LABEL = {_ev: _ev + CHAPERONE_SUFFIX
                   for _ev in (ANNUAL, SEMINAR, YOM_TZOFE, TET_CAMP, WINTER_CAMP, SHACHBAG_CAMP, MIDYEAR_SEMINAR)}
CHAPERONE_EVENT_OF = {_lbl: _ev for _ev, _lbl in CHAPERONE_LABEL.items()}
_CHAPERONE_NOTE = ("Parent chaperone costs / background check (per Michal, Dec 11, 2026) -- not a signup fee: "
                   "counted in this camp's collected total and on the Dashboard's chaperone line, not toward the "
                   "family's own signup balance.")
unrecognized_desc = {}   # txn_id -> raw description for a card payment that matched no known event or the Store

def _parse_dt(s):
    s = re.sub(r"\s+[A-Z]{2,4}$", "", s.strip())  # strip trailing timezone abbreviation (EDT)
    return _dt.strptime(s, "%d-%b-%Y %H:%M:%S")

def _parse_card(method):
    return method.strip().replace("American Express", "Amex")

_parsed_tx = []
for _r in _dedup_tx:
    _d = _parse_dt(_r["datetime"])
    _desc = _r["desc"].strip()
    # Substring match (not exact-equality) because Authorize.net sometimes wraps the normal description in extra
    # framing text -- e.g. "Offline Registration for Event: Shevet Tapuach - Opening Seminar 2026-27 by: Michal
    # Sheves" for a manually-keyed offline payment. That still contains the SEMINAR string verbatim, so it's
    # correctly bucketed as a Seminar signup instead of falling through to STORE. YOM_TZOFE added Oct 5, 2026 --
    # until now, any "Shevet Tapuach - Yom Tzofe 2026" receipt fell through to STORE (see Read Me). TET_CAMP added
    # Nov 3, 2026 -- same caveat as Yom Tzofe then: TET_CAMP's description string is an unconfirmed placeholder
    # (see its definition above), so a real Tet Camp receipt with a different description would currently fall
    # through to STORE until that placeholder is corrected.
    # Dec 11, 2026, per Michal: a manually keyed catch-up charge described as "Shevet Tapuach - Yearly
    # registration missing installment payment" is an Annual Membership payment.
    _signup = (ANNUAL if (ANNUAL in _desc or "yearly registration" in _desc.lower()) else
               (SEMINAR if SEMINAR in _desc else
                (YOM_TZOFE if YOM_TZOFE in _desc else
                 (TET_CAMP if TET_CAMP in _desc else
                  (WINTER_CAMP if WINTER_CAMP in _desc else
                   (SHACHBAG_CAMP if SHACHBAG_CAMP in _desc else
                    (MIDYEAR_SEMINAR if MIDYEAR_SEMINAR in _desc else STORE)))))))
    if _r["txnid"].strip() in CHAPERONE_PAYMENTS:
        _signup = CHAPERONE_LABEL[CHAPERONE_PAYMENTS[_r["txnid"].strip()]]
    _amount = float(_r["amount"])
    if _r["txtype"].strip() == "Credit":
        _amount = -_amount
    if _signup == STORE and "tapuach store" not in _desc.lower():
        # Added Dec 11, 2026, per Michal's review: anything that matched none of the six event descriptions
        # used to land in Tapuach Store silently -- the same fall-through that hid Yom Tzofe and Tet Camp
        # receipts earlier in the season. It still lands in Store (so no total moves on its own), but is now
        # flagged for review with the description quoted, unless the description actually says Tapuach Store.
        unrecognized_desc[_r["txnid"].strip()] = _desc
    if _report_action_by_txnid.get(_r["txnid"].strip()) == "VOID":
        void_notes[_r["txnid"].strip()] = (
            f"Authorize.net's report shows this charge as VOID -- cancelled before it settled, so nothing was "
            f"collected. Counted as $0 here (the receipt email said ${abs(_amount):,.2f}).")
        _amount = 0.0
    _row = (_d.strftime("%Y-%m-%d"), _d.strftime("%I:%M %p"), _signup, _amount,
            _r["name"].strip(), _r["email"].strip().lower(), _parse_card(_r["method"]),
            _r["invoice"].strip(), _r["txnid"].strip())
    _parsed_tx.append((_d, _row))
_parsed_tx.sort(key=lambda x: x[0])

# =========================================================================
# Venmo-paid signups -- added Aug 31, 2026, per Michal. Venmo has no installment plans (always pay in full) and
# its automated payment emails carry no participant/event info at all, so rather than parsing that out of Gmail,
# Michal logs each Venmo signup payment herself on a small helper sheet ("Venmo signups for tracker": Date,
# Participant name, payee name [the payer's Venmo display name], event, amount) -- pulled into
# data/venmo_signups.csv each refresh, same optional-file treatment as authorize_report.csv. Matched below by
# PARTICIPANT name (the child_name_to_*_family_email maps above) rather than payer email/name, then merged
# straight into the same `transactions` list Authorize.net receipts use, so every downstream step (roster-match
# flag, Signups rollup, Dashboard totals) treats a Venmo payment exactly like an Authorize.net one -- except the
# 2% processing fee, which only applies to Authorize.net charges (see the Transactions sheet build below).
_VENMO_SIGNUPS_PATH = os.path.join(DATA_DIR, "venmo_signups.csv")
venmo_notes = {}  # synthetic Venmo txn_id -> note, merged into txn_notes once that dict exists below
_venmo_parsed = []
if os.path.exists(_VENMO_SIGNUPS_PATH):
    with open(_VENMO_SIGNUPS_PATH, newline="") as f:
        _venmo_rows = list(csv.DictReader(f))
    for _vr in _venmo_rows:
        _participant = (_vr.get("Participant name") or "").strip()
        _payee = (_vr.get("payee name") or "").strip()
        _event_raw = (_vr.get("event") or "").strip()
        _amt_raw = (_vr.get("amount") or "").strip()
        _date_raw = (_vr.get("Date") or "").strip()
        if not _participant or not _amt_raw:
            continue  # blank/incomplete row -- skip rather than guess
        try:
            _v_amount = float(_amt_raw.replace("$", "").replace(",", ""))
        except ValueError:
            continue
        try:
            _v_dt = _dt.strptime(_date_raw, "%Y-%m-%d")
        except ValueError:
            try:
                _v_dt = _dt.strptime(_date_raw, "%m/%d/%Y")
            except ValueError:
                _v_dt = BUILD_DATE  # unparseable/blank date -- fall back to today rather than dropping the row
        _event_key = _event_raw.lower()
        if "annual" in _event_key:
            _v_signup = ANNUAL
        elif _is_midyear_text(_event_key):
            _v_signup = MIDYEAR_SEMINAR
        elif "seminar" in _event_key:
            _v_signup = SEMINAR
        elif "yom tzofe" in _event_key or "yomtzofe" in _event_key:
            _v_signup = YOM_TZOFE
        elif "tet camp" in _event_key or "tetcamp" in _event_key:
            _v_signup = TET_CAMP
        elif "winter camp" in _event_key or "wintercamp" in _event_key:
            _v_signup = WINTER_CAMP
        elif "shachbag" in _event_key:
            _v_signup = SHACHBAG_CAMP
        else:
            _v_signup = STORE  # unrecognized event text -- flagged via the note below either way
        _child_key = _participant.lower()
        if _v_signup == SEMINAR:
            _v_email = child_name_to_seminar_family_email.get(_child_key, "")
        elif _v_signup == ANNUAL:
            _v_email = child_name_to_family_email.get(_child_key, "")
        elif _v_signup == YOM_TZOFE:
            _v_email = child_name_to_yomtzofe_family_email.get(_child_key, "")
        elif _v_signup == TET_CAMP:
            _v_email = child_name_to_tetcamp_family_email.get(_child_key, "")
        elif _v_signup == MIDYEAR_SEMINAR:
            _v_email = child_name_to_midyear_family_email.get(_child_key, "")
        elif _v_signup == WINTER_CAMP:
            _v_email = child_name_to_winter_camp_family_email.get(_child_key, "")
        elif _v_signup == SHACHBAG_CAMP:
            _v_email = child_name_to_shachbag_family_email.get(_child_key, "")
        else:
            _v_email = ""
        _v_txn_id = f"VENMO-{len(_venmo_parsed) + 1}"
        _note_bits = []
        if _v_signup == STORE:
            if ("annual" not in _event_key and "seminar" not in _event_key and "yom tzofe" not in _event_key
                    and "yomtzofe" not in _event_key and "tet camp" not in _event_key and "tetcamp" not in _event_key
                    and "winter camp" not in _event_key and "wintercamp" not in _event_key
                    and "shachbag" not in _event_key):
                _note_bits.append(f"Unrecognized event text (\"{_event_raw}\") on the Venmo signups sheet -- please "
                                   f"confirm this is Annual, Seminar, Yom Tzofe, Tet Camp, Winter Camp, Shachbag Camp, "
                                   f"or something else; treated as Store/other for now.")
            # STORE rows are never roster-matched (same as Tapuach Store purchases from Authorize.net), so an empty
            # _v_email here doesn't mean a failed lookup -- don't also claim "no roster match" below.
        elif not _v_email:
            _note_bits.append(f"No roster match found for participant name \"{_participant}\" -- check the spelling "
                                 f"on the Venmo signups sheet against the Roster / Seminar Roster tab.")
        if _note_bits:
            venmo_notes[_v_txn_id] = " ".join(_note_bits)
        _v_row = (_v_dt.strftime("%Y-%m-%d"), _v_dt.strftime("%I:%M %p"), _v_signup, _v_amount,
                  _payee or _participant, _v_email, "Venmo", "", _v_txn_id)
        _venmo_parsed.append((_v_dt, _v_row))
    print("venmo signups loaded:", len(_venmo_parsed), "| unresolved participant name:",
          sum(1 for _d, _r in _venmo_parsed if not _r[5] and _r[2] != STORE))

# =========================================================================
# New merchandise store orders -- the "Shevet Tapuach" storefront Michal built on the Enrollia platform (sender
# info@enrollia.graysbow.com), added Sep 4, 2026, per Michal. Started operating Sep 2-4, 2026; paid via Venmo for
# now (may move to Authorize.net later). Unlike Authorize.net's Tapuach Store charges, these order-confirmation
# emails carry item-level detail (item name, size/color) and, when the order was placed on behalf of a specific
# participant (e.g. a camp t-shirt sized for a particular kid), a "For: <Participant Name>" field plus a
# "Grade: <N> Grade" field (2nd-12th grade, added Sep 4, 2026 per Michal, once she pointed out the order email
# carries it right alongside "For:") -- both captured here and shown on the Store Purchases tab via store_item_info
# below. The participant name is matched against the Annual Roster by reversed ("First Last") name since the
# roster's own Contact Name column is "Last, First"; Grade is taken as-is from the order email itself rather than
# re-derived from the Roster, since a store order can be placed for a participant not yet (or no longer) on either
# roster.
#
# Staged into data/store_orders_*.csv each refresh -- a new file per pull, same never-edit-old-files pattern as
# thread_*.csv (see STEP 4c in the daily refresh prompt) -- deduped here by Gmail message ID (never by content:
# two genuinely different orders can easily share the same item/amount, e.g. two $1.50 Hat orders).
#
# On the exact subject line to poll for: as of Sep 4, 2026 real, completed (Payment Status: Paid) orders have been
# seen under TWO different subject patterns from this same sender -- an earlier numbered one ("Order Confirmation
# #N - Shevet Tapuach", seen for orders #9-#11, all within the same half hour on Sep 3) and a later unnumbered one
# ("Order Confirmed - Shevet Tapuach", seen for two more real orders roughly a day afterward). Since the unnumbered
# format is the one seen MOST RECENTLY -- i.e. it looks like the storefront's own template changed over time rather
# than these being two structurally different kinds of order (an "admin copy" vs a "customer copy") -- STEP 4c polls
# BOTH subject patterns rather than just the numbered one, so a future template change (or reversion) doesn't
# silently stop new orders from being picked up. Both are genuine paid orders and neither has shown any sign of
# being a duplicate/second copy of the other (checked by timestamp -- no two emails share a timestamp within the
# same minute). If a future run ever finds the SAME order under both a numbered and an unnumbered subject (e.g. an
# exact date+item+amount+participant match within a minute or two of each other), don't just dedupe automatically --
# flag it in STEP 7's delivery message, since silently guessing which copy to drop risks either double-counting or
# undercounting real revenue.
_STORE_ORDERS_GLOB = os.path.join(DATA_DIR, "store_orders_*.csv")
store_item_info = {}   # STORE-order txn_id -> (item display text, participant display text, grade display text), Store Purchases tab only
store_order_notes = {}  # STORE-order txn_id -> note, merged into txn_notes below (e.g. participant not on roster)

# The storefront also sells a "$X Donation" line item (Michal, Sep 4, 2026) -- a way for a family to add a
# donation at checkout alongside (or instead of) merchandise. Detected below by item name (e.g. "$5 Donation",
# "$25 donation") and routed onto the Donations tab exactly like the auto-detected embedded-Seminar donations
# further down (merged into donations_map once that dict exists) -- it still shows on Store Purchases too (that's
# genuinely where the money came through), just with a note explaining it's also broken out on Donations.
_STORE_DONATION_RE = re.compile(r"^\$?\s*(\d+(?:\.\d{1,2})?)\s*donation\b", re.IGNORECASE)
store_order_donations = {}  # STORE-order txn_id -> donation amount, merged into donations_map below

_annual_first_last_lookup = {}  # "first last" (lower) -> canonical roster Contact Name ("Last, First"), Annual roster
for _rr in roster_rows:
    _cn = _rr["Contact Name"].strip()
    if "," in _cn:
        _last, _first = [p.strip() for p in _cn.split(",", 1)]
        if _first and _last:
            _annual_first_last_lookup[f"{_first} {_last}".lower()] = _cn
_seminar_first_last_lookup = {}  # same, but against the Seminar Roster's "Participant Name" column
for _srow in seminar_roster_rows:
    _pn = _srow["Participant Name"].strip()
    if "," in _pn:
        _last, _first = [p.strip() for p in _pn.split(",", 1)]
        if _first and _last:
            _seminar_first_last_lookup[f"{_first} {_last}".lower()] = _pn

_raw_store_orders = []
for _path in sorted(glob.glob(_STORE_ORDERS_GLOB)):
    _raw_store_orders += _load_tx_csv(_path)

_seen_store_msg_id = set()
_store_order_parsed = []
_store_order_rows_by_txn = {}  # txn_id -> the parsed row tuple, so a later pass can read buyer_name/buyer_email
                                 # without re-parsing (see the buyer-match check after every roster lookup exists,
                                 # below name_to_shachbag_family_key).
for _sr in _raw_store_orders:
    _msg_id = (_sr.get("gmail_msg_id") or "").strip()
    if not _msg_id or _msg_id in _seen_store_msg_id:
        continue  # no message ID (malformed row) or an exact re-pull of an already-captured email -- skip either way
    _seen_store_msg_id.add(_msg_id)
    _s_date_raw = (_sr.get("date") or "").strip()
    try:
        _s_dt = _dt.strptime(_s_date_raw, "%Y-%m-%d")
    except ValueError:
        _s_dt = BUILD_DATE  # unparseable/blank date -- fall back to today rather than dropping the row
    try:
        _s_amount = float((_sr.get("amount") or "0").replace("$", "").replace(",", ""))
    except ValueError:
        _s_amount = 0.0
    _buyer_name = (_sr.get("buyer_name") or "").strip()
    _buyer_email = (_sr.get("buyer_email") or "").strip().lower()
    _item = (_sr.get("item") or "").strip()
    _size_color = (_sr.get("size_color") or "").strip()
    _participant = (_sr.get("participant") or "").strip()
    _grade = (_sr.get("grade") or "").strip()
    _order_ref = (_sr.get("order_ref") or "").strip()
    _txn_id = f"STOREORDER-{_msg_id}"
    _item_display = _item + (f" ({_size_color})" if _size_color else "")
    store_item_info[_txn_id] = (_item_display, _participant, _grade)
    _donation_match = _STORE_DONATION_RE.match(_item)
    if _donation_match:
        store_order_donations[_txn_id] = float(_donation_match.group(1))
    # NOTE: whether to flag "For: {_participant}" as unmatched is decided in a second pass further down (see
    # "Store order participant-match check, part 2" below name_to_shachbag_family_key) -- that needs every
    # roster's name/email lookup built first, which isn't all available yet at this point in the file.
    _invoice_display = f"Order #{_order_ref}" if _order_ref else "Order (unnumbered)"
    _s_row = (_s_dt.strftime("%Y-%m-%d"), _s_dt.strftime("%I:%M %p"), STORE, _s_amount,
              _buyer_name, _buyer_email, "Venmo", _invoice_display, _txn_id)
    _store_order_parsed.append((_s_dt, _s_row))
    _store_order_rows_by_txn[_txn_id] = _s_row

_parsed_tx = sorted(_parsed_tx + _venmo_parsed + _store_order_parsed, key=lambda x: x[0])

# Drop known test-account transactions here, upstream of everything (Transactions, Signups, Donations, Store
# Purchases, Dashboard) -- see TEST_ACCOUNT_EMAILS above. Row format: (date, time, signup, amount, name, email,
# card, invoice, txn_id) -- email is index 5.
_test_txn_count = sum(1 for _, row in _parsed_tx if row[5].strip().lower() in TEST_ACCOUNT_EMAILS)
_parsed_tx = [(dt, row) for dt, row in _parsed_tx if row[5].strip().lower() not in TEST_ACCOUNT_EMAILS]

transactions = [row for _, row in _parsed_tx]
print("transactions loaded from CSV:", len(transactions), "| test-account transactions excluded:", _test_txn_count)

# Human-readable date range spanning every loaded transaction, for the Transactions tab header -- computed live so
# it stays correct as more thread_*.csv files get added on each daily refresh, instead of a hardcoded range.
if _parsed_tx:
    _tx_first, _tx_last = _parsed_tx[0][0], _parsed_tx[-1][0]
    if _tx_first.month == _tx_last.month and _tx_first.year == _tx_last.year:
        TX_DATE_RANGE = f"{_tx_first:%b %d}-{_tx_last.day}, {_tx_last.year}"
    else:
        TX_DATE_RANGE = f"{_tx_first:%b %d, %Y} - {_tx_last:%b %d, %Y}"
else:
    TX_DATE_RANGE = "no transactions yet"

# Build email -> matched roster rows lookup
from collections import defaultdict
email_to_kids = defaultdict(list)
for rr in roster_rows:
    for email_col in ("Parent 1 Email", "Parent 2 Email", "Email"):
        e = rr[email_col].strip().lower()
        if e:
            email_to_kids[e].append(rr["Contact Name"] + " (" + rr["Grade This Year"] + ")")

# Fallback for payments where the card's billing email doesn't match anything on file (e.g. a work email instead
# of the address the family registered with) -- match by the paying parent's first+last name instead. Keyed by
# parent name -> that family's own Parent 1 (or Parent 2) email, so a name-matched payment still resolves to the
# same canonical family key used everywhere else (sibling totals, Seminar fee lookup, etc).
name_to_family_key = {}
for rr in roster_rows:
    fam_email = rr["Parent 1 Email"].strip().lower() or rr["Parent 2 Email"].strip().lower() or rr["Email"].strip().lower()
    if not fam_email:
        continue
    for name_col in ("Parent 1 Contact Name", "Parent 2 Contact Name"):
        nm = rr[name_col].strip().lower()
        if nm:
            name_to_family_key.setdefault(nm, fam_email)

name_to_seminar_family_key = {}
for srow in seminar_roster_rows:
    fam_email = (srow["Parent 1 Email"].strip().lower().replace("\\_", "_")
                 or srow["Parent 2 Email"].strip().lower().replace("\\_", "_"))
    if not fam_email:
        continue
    for name_col in ("Parent 1 Contact Name", "Parent 2 Contact Name"):
        nm = srow[name_col].strip().lower()
        if nm:
            name_to_seminar_family_key.setdefault(nm, fam_email)

name_to_yomtzofe_family_key = {}
# Added Oct 30, 2026, per Michal: the "Yom Tzofe for payments" sheet has only ONE parent-email column (see note
# above), so unlike Annual/Seminar there's no Parent 2 to fall back to when the OTHER parent is the one who
# actually pays -- that was silently generating false "Not yet paid" rows (Signups tab) and false "No matching
# entry on the Yom Tzofe Roster tab" notes (Transactions tab) for a real chunk of families (Barel, Meller/Alter,
# Manzhosov/Skulovich, Devray-Attia, Gusel confirmed by name match; likely others).
#
# TWO name sources are used to fill this gap, in priority order:
#
# 1) (HIGH TRUST) The SAME kid is very often ALSO registered for Annual Membership, and that roster (roster_rows,
#    "Yearly Signups for payments") DOES capture both parents properly -- per Michal, Oct 30, 2026: Keren Wiser
#    (Maya Wiser's mother), Shai Zurim (Ella Zurim's father), and Keren Avayu-Deutsch (Eden Deutsch's mother) are
#    all real second parents sitting right there as "Parent 2 Contact Name" on the Annual Roster, even though the
#    Yom Tzofe sheet itself only ever lists the first parent. So for every Yom Tzofe row, this cross-references
#    the same Participant Name against the Annual Roster and, if found, pulls in THAT row's Parent 1 and Parent 2
#    Contact Name too -- real, structured parent data, just sourced from a different roster, so it's folded into
#    the same top trust tier as the Yom Tzofe sheet's own Parent 1 name (not the heuristic Emergency Contact
#    fallback below). A kid who only signed up for Yom Tzofe and never for Annual simply won't cross-reference to
#    anything here, same as before this fix.
# 2) (HEURISTIC, last resort) The registration form separately captures an "Emergency Contact" first/last name on
#    every row, which in practice is also very often the other parent -- useful for a family that has no Annual
#    Membership registration to cross-reference against at all.
#
# TWO SEPARATE PASSES, deliberately -- an Emergency Contact is often a grandparent/relative/family friend shared
# across multiple unrelated families (e.g. "Anat Margalit" appears as Emergency Contact for 3 different Yom Tzofe
# families in real data), and can even collide with an entirely different family's actual Parent 1 name (real
# case found while testing this fix, Oct 30, 2026: "Dorin Roth" is Parent 1 for the Roth family, but also listed
# as Emergency Contact on an unrelated Hakim-family row that happens to sort earlier in the sheet -- a single
# combined pass with plain setdefault would have let that earlier EC entry permanently claim the "dorin roth" key
# before the real Roth-family row was ever read, misrouting any payment from the real Dorin Roth to the Hakim
# family's balance instead of his own). So: pass 1 claims every key from real parent names first (Yom Tzofe's own
# Parent 1, plus the Annual-Roster cross-reference above -- always wins, regardless of row order); pass 2 then
# fills in Emergency Contact names only where that key is still unclaimed by a real parent AND unambiguous -- i.e.
# that same Emergency Contact name isn't also listed for a DIFFERENT family elsewhere on the sheet. An ambiguous
# name is left out of the fallback entirely rather than guessed at -- a payment under that name still falls
# through to "No matching entry" for Michal to resolve by hand, same as before this fix, rather than risking it
# landing on the wrong family's balance.
_annual_child_parent_names = {}  # Annual Roster "Contact Name" (lowercased) -> (Parent 1 Name, Parent 2 Name)
for rr in roster_rows:
    _cn = rr["Contact Name"].strip().lower()
    if _cn:
        _annual_child_parent_names.setdefault(
            _cn, (rr["Parent 1 Contact Name"].strip(), rr["Parent 2 Contact Name"].strip()))

# _annual_child_parent_emails -- added Nov 26, 2026, per Michal, parallel to _annual_child_parent_names above.
# Annual Roster "Contact Name" (lowercased) -> set of every parent email on file for that child (Parent 1
# Email, Parent 2 Email, and the child's own "Email" column). Used below as a new EMAIL-based cross-check
# fallback for Shachbag Camp matching, alongside the existing NAME-based ones.
_annual_child_parent_emails = defaultdict(set)
for rr in roster_rows:
    _cn = rr["Contact Name"].strip().lower()
    if not _cn:
        continue
    for _ecol in ("Parent 1 Email", "Parent 2 Email", "Email"):
        _e = rr[_ecol].strip().lower()
        if _e:
            _annual_child_parent_emails[_cn].add(_e)
for yrow in yomtzofe_roster_rows:
    fam_email = (yrow["Parent 1 Email"].strip().lower().replace("\\_", "_")
                 or yrow["Email"].strip().lower().replace("\\_", "_"))
    if not fam_email:
        continue
    nm = yrow["Parent 1 Contact Name"].strip().lower()
    if nm:
        name_to_yomtzofe_family_key.setdefault(nm, fam_email)
    _annual_parents = _annual_child_parent_names.get(yrow["Participant Name"].strip().lower())
    if _annual_parents:
        for _p_nm in _annual_parents:
            _p_nm = _p_nm.strip().lower()
            if _p_nm:
                name_to_yomtzofe_family_key.setdefault(_p_nm, fam_email)
_yomtzofe_ec_families = defaultdict(set)  # emergency-contact name -> set of distinct family emails it's listed for
for yrow in yomtzofe_roster_rows:
    fam_email = (yrow["Parent 1 Email"].strip().lower().replace("\\_", "_")
                 or yrow["Email"].strip().lower().replace("\\_", "_"))
    ec_nm = (yrow.get("Emergency Contact - First Name", "").strip() + " "
             + yrow.get("Emergency Contact - Last Name", "").strip()).strip().lower()
    if fam_email and ec_nm:
        _yomtzofe_ec_families[ec_nm].add(fam_email)
for ec_nm, _fams in _yomtzofe_ec_families.items():
    if len(_fams) == 1:
        name_to_yomtzofe_family_key.setdefault(ec_nm, next(iter(_fams)))

# name_to_tetcamp_family_key -- added Nov 3, 2026, per Michal: Tet Camp mirrors Yom Tzofe's registration-sheet
# shape (one parent-email column, so the same payer-name fallback gap applies), so this is the exact same
# two-pass construction as name_to_yomtzofe_family_key above (real parent names -- Tet Camp's own Parent 1 plus
# the Annual Roster cross-reference via _annual_child_parent_names, reused from above -- claimed first in pass 1;
# Emergency Contact fallback, ambiguity-guarded, in pass 2). Currently a no-op (empty dict) since
# tetcamp_roster_rows is empty until the "Tet Camp for payments" sheet exists -- see the Tet Camp Roster section
# above -- but ready to start resolving real payer-name mismatches the moment that sheet is live, with no further
# code changes needed.
name_to_midyear_family_key = {}
for mrow in midyear_roster_rows:
    fam_email = (mrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
                 or mrow.get("Email", "").strip().lower().replace("\\_", "_"))
    if not fam_email:
        continue
    nm = mrow.get("Parent 1 Contact Name", "").strip().lower()
    if nm:
        name_to_midyear_family_key.setdefault(nm, fam_email)
    _annual_parents = _annual_child_parent_names.get(mrow["Participant Name"].strip().lower())
    if _annual_parents:
        for _p_nm in _annual_parents:
            _p_nm = _p_nm.strip().lower()
            if _p_nm:
                name_to_midyear_family_key.setdefault(_p_nm, fam_email)
_midyear_ec_families = defaultdict(set)  # emergency-contact name -> set of distinct family emails it's listed for
for mrow in midyear_roster_rows:
    fam_email = (mrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
                 or mrow.get("Email", "").strip().lower().replace("\\_", "_"))
    ec_nm = (mrow.get("Emergency Contact - First Name", "").strip() + " "
             + mrow.get("Emergency Contact - Last Name", "").strip()).strip().lower()
    if fam_email and ec_nm:
        _midyear_ec_families[ec_nm].add(fam_email)
for ec_nm, _fams in _midyear_ec_families.items():
    if len(_fams) == 1:
        name_to_midyear_family_key.setdefault(ec_nm, next(iter(_fams)))

name_to_tetcamp_family_key = {}
for trow in tetcamp_roster_rows:
    fam_email = (trow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
                 or trow.get("Email", "").strip().lower().replace("\\_", "_"))
    if not fam_email:
        continue
    nm = trow.get("Parent 1 Contact Name", "").strip().lower()
    if nm:
        name_to_tetcamp_family_key.setdefault(nm, fam_email)
    _annual_parents = _annual_child_parent_names.get(trow["Participant Name"].strip().lower())
    if _annual_parents:
        for _p_nm in _annual_parents:
            _p_nm = _p_nm.strip().lower()
            if _p_nm:
                name_to_tetcamp_family_key.setdefault(_p_nm, fam_email)
_tetcamp_ec_families = defaultdict(set)  # emergency-contact name -> set of distinct family emails it's listed for
for trow in tetcamp_roster_rows:
    fam_email = (trow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
                 or trow.get("Email", "").strip().lower().replace("\\_", "_"))
    ec_nm = (trow.get("Emergency Contact - First Name", "").strip() + " "
             + trow.get("Emergency Contact - Last Name", "").strip()).strip().lower()
    if fam_email and ec_nm:
        _tetcamp_ec_families[ec_nm].add(fam_email)
for ec_nm, _fams in _tetcamp_ec_families.items():
    if len(_fams) == 1:
        name_to_tetcamp_family_key.setdefault(ec_nm, next(iter(_fams)))

# name_to_winter_camp_family_key -- added Nov 11, 2026, per Michal: same exact two-pass construction as
# name_to_tetcamp_family_key above. Turned out NOT to be a one-parent-email-column sheet after all -- Winter
# Camp's real registration sheet has its own "Parent 2 Contact Name"/"Parent 2 Email" columns (confirmed Nov
# 18, 2026), so pass 1 below now also indexes Parent 2's name directly, same as pass 1 of
# name_to_seminar_family_key does for Seminar. Before this, a Parent-2-paying family could only be resolved via
# the Emergency Contact fallback in pass 2, which only works when the payer's name happens to also be the
# Emergency Contact on file.
# Both passes below now key off _winter_camp_row_key(wrow) (added Nov 26, 2026, per Michal) instead of
# recomputing fam_email from just Parent 1 Email/Email and skipping rows where that's blank -- see the
# function's own comment above. That skip was exactly why the Tal Shuster/"Lihi Shuster" case (no email at
# all on file) never got an Emergency Contact fallback entry even though "tal shuster" was sitting right
# there as her EC name, matching the payer's name on the real transaction: `if fam_email and ec_nm` silently
# dropped the whole row before ec_nm was ever checked.
name_to_winter_camp_family_key = {}
for wrow in winter_camp_roster_rows:
    fam_email = _winter_camp_row_key(wrow)
    nm = wrow.get("Parent 1 Contact Name", "").strip().lower()
    if nm:
        name_to_winter_camp_family_key.setdefault(nm, fam_email)
    nm2 = wrow.get("Parent 2 Contact Name", "").strip().lower()
    if nm2:
        name_to_winter_camp_family_key.setdefault(nm2, fam_email)
    _annual_parents = _annual_child_parent_names.get(wrow["Participant Name"].strip().lower())
    if _annual_parents:
        for _p_nm in _annual_parents:
            _p_nm = _p_nm.strip().lower()
            if _p_nm:
                name_to_winter_camp_family_key.setdefault(_p_nm, fam_email)
_winter_camp_ec_families = defaultdict(set)  # emergency-contact name -> set of distinct family emails it's listed for
for wrow in winter_camp_roster_rows:
    fam_email = _winter_camp_row_key(wrow)
    ec_nm = (wrow.get("Emergency Contact - First Name", "").strip() + " "
             + wrow.get("Emergency Contact - Last Name", "").strip()).strip().lower()
    if ec_nm:
        _winter_camp_ec_families[ec_nm].add(fam_email)
for ec_nm, _fams in _winter_camp_ec_families.items():
    if len(_fams) == 1:
        name_to_winter_camp_family_key.setdefault(ec_nm, next(iter(_fams)))

# name_to_shachbag_family_key -- added Nov 18, 2026, per Michal. UPDATED the same day once the real "Shachbag
# Camp for Payments" sheet turned out to have its own distinct shape (see the roster-tab note above): there's
# no "Parent 1 Contact Name" column at all -- "Registered by Participant Name" is the equivalent field, and
# it's the PRIMARY match here, not a fallback, since the sheet's own "Email" column is confirmed NOT the
# billing email for any of the 3 real transactions so far (every one of them only matches by name through this
# dict, not by email through email_to_shachbag_kids above).
name_to_shachbag_family_key = {}
for hrow in shachbag_roster_rows:
    fam_email = hrow.get("Email", "").strip().lower().replace("\\_", "_")
    if not fam_email:
        continue
    nm = hrow.get("Registered by Participant Name", "").strip().lower()
    if nm:
        name_to_shachbag_family_key.setdefault(nm, fam_email)
    _annual_parents = _annual_child_parent_names.get(hrow["Participant Name"].strip().lower())
    if _annual_parents:
        for _p_nm in _annual_parents:
            _p_nm = _p_nm.strip().lower()
            if _p_nm:
                name_to_shachbag_family_key.setdefault(_p_nm, fam_email)
_shachbag_ec_families = defaultdict(set)  # emergency-contact name -> set of distinct family emails it's listed for
for hrow in shachbag_roster_rows:
    fam_email = hrow.get("Email", "").strip().lower().replace("\\_", "_")
    ec_nm = (hrow.get("Emergency Contact - First Name", "").strip() + " "
             + hrow.get("Emergency Contact - Last Name", "").strip()).strip().lower()
    if fam_email and ec_nm:
        _shachbag_ec_families[ec_nm].add(fam_email)
for ec_nm, _fams in _shachbag_ec_families.items():
    if len(_fams) == 1:
        name_to_shachbag_family_key.setdefault(ec_nm, next(iter(_fams)))

# Store order participant-match check, part 2 -- added Dec 11, 2026, per Michal. The original check (see
# store_order_notes above, in the storefront-order parsing loop) only tested the order's "For: <name>" field
# against the Annual and Seminar Rosters' CHILD names, and had nothing at all for the common case Michal
# flagged: a store order that simply carries the BUYER's own name/email, for a participant who isn't on any
# roster this season -- e.g. Michal Sheves (michaleet@gmail.com, on the Shachbag Camp roster for her child
# Rotem) ordering merchandise "For: Tal" (another of her kids, not registered for any camp this season), or
# Dikla Yerushalmi (diklaisaac@yahoo.com, on the Shachbag Camp roster for Jonathan) ordering for a sibling not
# on any roster. Per Michal: "not all store order must have a matching participant... some will just carry the
# parent name/email, you can treat those as matches too and flag only ones that don't match at all."
#
# So this ALSO treats an order as matched (no flag) whenever the BUYER -- not just the named participant --
# resolves to ANY known family, by email or by name, across EVERY roster (Annual, Seminar, Yom Tzofe, Tet Camp,
# Winter Camp, Shachbag Camp -- the original check only covered the first two). Only an order where NEITHER the
# participant name NOR the buyer matches anything, anywhere, gets flagged now. This runs here (after every
# roster's name/email lookup is built) rather than inside the parsing loop above, since most of those lookups
# don't exist yet at that earlier point in the file.
for _txn_id, (_store_item_display, _participant, _store_grade) in store_item_info.items():
    if not _participant:
        continue  # no participant named on this order at all -- nothing to check, never flagged
    _pkey = _participant.strip().lower()
    if _pkey in _annual_first_last_lookup or _pkey in _seminar_first_last_lookup:
        continue  # the participant's own name matches a roster child directly -- clearly matched
    _store_row = _store_order_rows_by_txn.get(_txn_id)
    if _store_row is None:
        continue
    _store_buyer_name_key = (_store_row[4] or "").strip().lower()
    _store_buyer_email_key = (_store_row[5] or "").strip().lower()
    _buyer_matches_email = bool(_store_buyer_email_key) and (
        _store_buyer_email_key in email_to_kids or _store_buyer_email_key in email_to_seminar_kids
        or _store_buyer_email_key in email_to_yomtzofe_kids or _store_buyer_email_key in email_to_tetcamp_kids
        or _store_buyer_email_key in email_to_winter_camp_kids or _store_buyer_email_key in email_to_shachbag_kids
        or _store_buyer_email_key in email_to_midyear_kids)
    _buyer_matches_name = bool(_store_buyer_name_key) and (
        _store_buyer_name_key in name_to_family_key or _store_buyer_name_key in name_to_seminar_family_key
        or _store_buyer_name_key in name_to_yomtzofe_family_key or _store_buyer_name_key in name_to_tetcamp_family_key
        or _store_buyer_name_key in name_to_winter_camp_family_key or _store_buyer_name_key in name_to_shachbag_family_key
        or _store_buyer_name_key in name_to_midyear_family_key)
    if _buyer_matches_email or _buyer_matches_name:
        continue  # the BUYER is a known family, even though this specific participant isn't on any roster --
                  # per Michal, treat this as a match too (e.g. a younger/not-yet-registered sibling)
    store_order_notes[_txn_id] = (f"Store order \"For: {_participant}\" doesn't match anyone on any roster by name, "
                                   f"and the buyer ({_store_row[4] or _store_row[5]}) doesn't match a known family "
                                   f"either -- could be a typo, or a genuinely new/unregistered participant; worth "
                                   f"a quick check.")
if _store_order_parsed:
    print("new-storefront orders loaded:", len(_store_order_parsed), "| unmatched participant name:",
          sum(1 for _txn_id in store_order_notes))

def dedupe(seq):
    seen = set(); out = []
    for x in seq:
        if x not in seen:
            seen.add(x); out.append(x)
    return out

# Email-based Annual-Roster cross-check fallback for Shachbag -- added Nov 26, 2026, per Michal: a real
# automated run flagged 4 "no roster match" transactions, 3 of them Shachbag (Meital Yitzhak Sasson, Sharon
# Haberman-Perry, Naomi M. Omesi/"Dayan" on the roster). All 3 had a payer billing NAME that included a
# surname/variant not recorded ANYWHERE on the Shachbag sheet -- not "Registered by Participant Name", not an
# Annual-Roster parent name (via _annual_child_parent_names above), not a unique Emergency Contact name -- so
# every tier of name_to_shachbag_family_key above missed all 3. But every one of them paid from the EXACT
# email on file as that same child's Parent 1/2 Email (or own "Email") on the Annual Roster -- a signal this
# code never checked. This adds that email directly into email_to_shachbag_kids/shachbag_family_fee (the
# PRIMARY email lookup used first in the Transactions-matching loop below, not the name-based alias chain) --
# it's exactly as reliable as any other roster email match, so it resolves immediately, with no alias_note/
# review needed, same as a normal Shachbag-sheet-email match.
for hrow in shachbag_roster_rows:
    _shachbag_key = hrow.get("Email", "").strip().lower().replace("\\_", "_")
    if not _shachbag_key:
        continue
    _annual_emails = _annual_child_parent_emails.get(hrow["Participant Name"].strip().lower())
    if not _annual_emails:
        continue
    _kids_for_fam = dedupe(email_to_shachbag_kids.get(_shachbag_key, []))
    _fee_for_fam = shachbag_family_fee.get(_shachbag_key, 0.0)
    for _annual_e in _annual_emails:
        if _annual_e == _shachbag_key:
            continue
        for _k in _kids_for_fam:
            if _k not in email_to_shachbag_kids[_annual_e]:
                email_to_shachbag_kids[_annual_e].append(_k)
        shachbag_family_fee.setdefault(_annual_e, _fee_for_fam)

# =========================================================================
# Family consolidation -- added Dec 11, 2026, per Michal's review.
#
# Every roster above keys a "family" differently: Annual by any of three email columns, Seminar/Yom Tzofe/Tet
# Camp/Winter Camp by Parent 1 Email (falling back to the row's own Email), Shachbag Camp by the camper's own
# Email. Whenever two siblings were registered under different emails, a payment matched BOTH children (the
# kid lists were indexed under every email on a row) but the family's fee was taken from only ONE row key.
# Real cases found Dec 11, 2026: seven two-kid Shachbag families expected at $1,030 instead of $2,060
# (Goldfinger, Karelic, Telyas, Meller, Shuster, Hamerman, Vos), Lahav/Hon Winter Camp at $405 instead of
# $810, Bitner Yom Tzofe at $95 instead of $190 -- and the reverse symptom, a sibling's fee stranded on a
# phantom "Not yet paid" row of its own (Gaon, Shuster, Bar Siman Tov). Scholarships hit the same wall: a
# scholarship resolved to one sibling's key never reached the row the payment actually landed on (five of the
# seven Shachbag scholarships, e.g. Lilach Vos's 80%).
#
# This block builds ONE notion of a family across all six rosters -- any two roster rows that share an email
# or a child belong to the same family -- and then rewrites the per-event lookups above (email_to_*_kids, the
# *_family_fee dicts and the embedded-donation dicts) so that EVERY email a family has on file, on any roster,
# carries that family's complete child list and complete fee for each event. Everything downstream (payment
# matching, scholarships, Signups, the "not yet paid" backfills) keeps reading the same dicts and simply sees
# whole families. Per-family figures are summed from the existing per-row-key figures, so a family that was
# never split comes out exactly as before.
#
# Parent NAMES are deliberately not used to join families (two unrelated parents can share a name). The one
# exception is a child with no email on any roster at all (e.g. Lihi Shuster): she is joined to a family only
# if her Emergency Contact is exactly one family's listed parent AND she shares a surname with a child already
# in that family. Those joins are printed below so they can be checked.
# =========================================================================
def _norm_email(v):
    return (v or "").strip().lower().replace("\\_", "_")

def _norm_name(v):
    return " ".join((v or "").strip().lower().split())

_fam_parent = {}
def _fam_find(x):
    _fam_parent.setdefault(x, x)
    while _fam_parent[x] != x:
        _fam_parent[x] = _fam_parent[_fam_parent[x]]
        x = _fam_parent[x]
    return x

def _fam_union(a, b):
    ra, rb = _fam_find(a), _fam_find(b)
    if ra != rb:
        _fam_parent[rb] = ra

_FAMILY_ROSTERS = [  # (rows, child-name column, email columns, parent-name columns)
    (roster_rows, "Contact Name", ("Parent 1 Email", "Parent 2 Email", "Email"), ("Parent 1 Contact Name", "Parent 2 Contact Name")),
    (seminar_roster_rows, "Participant Name", ("Parent 1 Email", "Parent 2 Email"), ("Parent 1 Contact Name", "Parent 2 Contact Name")),
    (yomtzofe_roster_rows, "Participant Name", ("Parent 1 Email", "Email"), ("Parent 1 Contact Name",)),
    (tetcamp_roster_rows, "Participant Name", ("Parent 1 Email", "Email"), ("Parent 1 Contact Name",)),
    (midyear_roster_rows, "Participant Name", ("Parent 1 Email", "Email", "Parent 2 Email"), ("Parent 1 Contact Name", "Parent 2 Contact Name")),
    (winter_camp_roster_rows, "Participant Name", ("Parent 1 Email", "Email", "Parent 2 Email"), ("Parent 1 Contact Name", "Parent 2 Contact Name")),
    (shachbag_roster_rows, "Participant Name", ("Email",), ("Registered by Participant Name",)),
]

def _child_node(row, name_col):
    _n = _norm_name(row.get(name_col, ""))
    return ("c:" + _n) if _n else None

for _rows, _ncol, _ecols, _pcols in _FAMILY_ROSTERS:
    for _r in _rows:
        _cn = _child_node(_r, _ncol)
        if not _cn:
            continue
        _fam_find(_cn)
        for _c in _ecols:
            _e = _norm_email(_r.get(_c, ""))
            if _e:
                _fam_union(_cn, "e:" + _e)
for _wrow in winter_camp_roster_rows:  # the placeholder key a Winter Camp row gets when it has no email at all
    _k = _winter_camp_row_key(_wrow)
    _cn = _child_node(_wrow, "Participant Name")
    if _cn and _k.startswith("no-email:"):
        _fam_union(_cn, "e:" + _k)

# Added Dec 29, 2026, per Michal (Bar Siman Tov): a brother and sister were registered for Winter Camp with two
# different parent emails; what tied them into one family was the Annual roster, where both carried the same
# emails. When the brother withdrew from the shevet and came off the Annual roster, that tie disappeared and the
# family's one Winter Camp payment no longer covered both kids -- a later withdrawal changing a past event.
# So children are ALSO joined when the same parent name (two words or more) is listed for them and they share
# a surname, on any roster. Every join made this way is printed below so it can be checked.
family_name_links = []  # (parent name, surname, children joined)
_pn_surname_children = defaultdict(set)
for _rows, _ncol, _ecols, _pcols in _FAMILY_ROSTERS:
    for _r in _rows:
        _cn = _child_node(_r, _ncol)
        if not _cn:
            continue
        _surname = _cn[2:].split(",")[0].strip()
        for _pc in _pcols:
            _pn = _norm_name(_r.get(_pc, ""))
            if _surname and len(_pn.split()) >= 2:
                _pn_surname_children[(_pn, _surname)].add(_cn)
for (_pn, _surname), _nodes in sorted(_pn_surname_children.items()):
    if len({_fam_find(_n) for _n in _nodes}) > 1:
        _nodes = sorted(_nodes)
        for _n in _nodes[1:]:
            _fam_union(_nodes[0], _n)
        family_name_links.append((_pn, _surname, [_n[2:] for _n in _nodes]))
print("families joined by a shared parent name + surname:", len(family_name_links),
      ("| " + "; ".join(f"{_p}: {', '.join(_c)}" for _p, _s, _c in family_name_links)) if family_name_links else "")

_parent_name_children = defaultdict(set)  # listed parent name -> child nodes of the rows it appears on
for _rows, _ncol, _ecols, _pcols in _FAMILY_ROSTERS:
    for _r in _rows:
        _cn = _child_node(_r, _ncol)
        if not _cn:
            continue
        for _pc in _pcols:
            _pn = _norm_name(_r.get(_pc, ""))
            if _pn:
                _parent_name_children[_pn].add(_cn)

family_ec_links = []  # (child name, emergency contact, joined-to sibling) -- printed below for review
_real_email_roots = {_fam_find(n) for n in list(_fam_parent) if n.startswith("e:") and not n.startswith("e:no-email:")}
for _rows, _ncol, _ecols, _pcols in _FAMILY_ROSTERS:
    for _r in _rows:
        _cn = _child_node(_r, _ncol)
        if not _cn or _fam_find(_cn) in _real_email_roots:
            continue  # this child already has a real email somewhere -- joined by email, nothing to infer
        _ec = _norm_name((_r.get("Emergency Contact - First Name") or "") + " " + (_r.get("Emergency Contact - Last Name") or ""))
        if not _ec:
            continue
        _targets = {_fam_find(_x) for _x in _parent_name_children.get(_ec, set())} - {_fam_find(_cn)}
        if len(_targets) != 1:
            continue  # that name is a listed parent for no family, or for more than one -- don't guess
        _target = next(iter(_targets))
        _surname = _cn[2:].split(",")[0].strip()
        _sibs = [_n for _n in list(_fam_parent) if _n.startswith("c:") and _fam_find(_n) == _target
                 and _n[2:].split(",")[0].strip() == _surname]
        if _surname and _sibs:
            _fam_union(_target, _cn)
            _real_email_roots = {_fam_find(_x) for _x in _real_email_roots}
            family_ec_links.append((_r.get(_ncol, "").strip(), _ec, _sibs[0][2:]))

_family_emails_by_root = defaultdict(set)
for _n in list(_fam_parent):
    if _n.startswith("e:"):
        _family_emails_by_root[_fam_find(_n)].add(_n[2:])

def _family_emails_of(email):
    """Every email (and Winter Camp no-email placeholder key) on file for the family this email belongs to --
    just {email} itself if it isn't on any roster."""
    _e = _norm_email(email)
    if not _e:
        return set()
    _node = "e:" + _e
    if _node not in _fam_parent:
        return {_e}
    return set(_family_emails_by_root[_fam_find(_node)]) | {_e}

def _rows_by_family(rows, name_col):
    out = defaultdict(list)
    for _r in rows:
        _cn = _child_node(_r, name_col)
        if _cn:
            out[_fam_find(_cn)].append(_r)
    return out

family_consolidation_log = []  # (event, kids, old fee values seen across the family's emails, new family fee)

def _log_family_change(event_label, labels, old_values, new_value):
    _olds = sorted({round(v, 2) for v in old_values if v is not None})
    if _olds and _olds != [round(new_value, 2)]:
        family_consolidation_log.append((event_label, "; ".join(labels), _olds, round(new_value, 2)))

# Annual -- sibling-tier pricing counts the kids listed under an email, so the kid list is all that needs joining.
for _root, _rws in _rows_by_family(roster_rows, "Contact Name").items():
    _labels = dedupe([_r["Contact Name"] + " (" + _r["Grade This Year"] + ")" for _r in _rws])
    for _e in _family_emails_by_root[_root]:
        email_to_kids[_e] = list(_labels)

# Opening Seminar -- per-row-key base fee / embedded donation / raw roster total, summed across the family's keys.
for _root, _rws in _rows_by_family(seminar_roster_rows, "Participant Name").items():
    _labels = dedupe([_r["Participant Name"] + " (" + _r["Grade This Year"] + ")" for _r in _rws])
    _keys = dedupe([_norm_email(_r["Parent 1 Email"]) or _norm_email(_r["Parent 2 Email"]) for _r in _rws])
    _base = sum(_seminar_family_decomp.get(_k, (_seminar_family_totals.get(_k, 0.0), 0.0))[0] for _k in _keys)
    _don = sum(_seminar_family_decomp.get(_k, (0.0, 0.0))[1] for _k in _keys)
    _raw = sum(_seminar_family_totals.get(_k, 0.0) for _k in _keys)
    _emails = _family_emails_by_root[_root]
    _log_family_change("Opening Seminar", _labels, [seminar_family_fee.get(_e) for _e in _emails], _base)
    for _e in _emails:
        email_to_seminar_kids[_e] = list(_labels)
        seminar_family_fee[_e] = _base
        if _don:
            seminar_family_donation[_e] = (_don, _base, _raw)
        else:
            seminar_family_donation.pop(_e, None)

# Yom Tzofe -- flat fee per registered participant.
for _root, _rws in _rows_by_family(yomtzofe_roster_rows, "Participant Name").items():
    _labels = dedupe([_r["Participant Name"] + " (" + _r["Grade This Year"] + ")" for _r in _rws])
    _total = YOM_TZOFE_FEE * len(_rws)
    _emails = _family_emails_by_root[_root]
    _log_family_change("Yom Tzofe", _labels, [yomtzofe_family_fee.get(_e) for _e in _emails], _total)
    for _e in _emails:
        email_to_yomtzofe_kids[_e] = list(_labels)
        yomtzofe_family_fee[_e] = _total

# Mid-Year Seminar -- same as Tet Camp just below (flat fee per participant).
for _root, _rws in _rows_by_family(midyear_roster_rows, "Participant Name").items():
    _labels = dedupe([_r["Participant Name"] + " (" + _r.get("Grade This Year", "") + ")" for _r in _rws])
    _keys = dedupe([_norm_email(_r.get("Parent 1 Email", "")) or _norm_email(_r.get("Email", "")) for _r in _rws])
    _total = MIDYEAR_SEMINAR_FEE * len(_rws)
    _raw = sum(_midyear_family_raw_sum.get(_k, 0.0) for _k in _keys if _k)
    _don = sum(_decompose_tiered_fee(_midyear_family_raw_sum.get(_k, 0.0),
                                      MIDYEAR_SEMINAR_FEE * _midyear_family_kids_count.get(_k, 0))[1] for _k in _keys if _k)
    _emails = _family_emails_by_root[_root]
    _log_family_change("Mid-Year Seminar", _labels, [midyear_family_fee.get(_e) for _e in _emails], _total)
    for _e in _emails:
        email_to_midyear_kids[_e] = list(_labels)
        midyear_family_fee[_e] = _total
        if _don:
            midyear_family_donation[_e] = (_don, _total, _raw)
        else:
            midyear_family_donation.pop(_e, None)

# Tet Camp -- flat fee per participant; embedded donation decomposed per row key (as above) and summed.
for _root, _rws in _rows_by_family(tetcamp_roster_rows, "Participant Name").items():
    _labels = dedupe([_r["Participant Name"] + " (" + _r.get("Grade This Year", "") + ")" for _r in _rws])
    _keys = dedupe([_norm_email(_r.get("Parent 1 Email", "")) or _norm_email(_r.get("Email", "")) for _r in _rws])
    _total = TET_CAMP_FEE * len(_rws)
    _raw = sum(_tetcamp_family_raw_sum.get(_k, 0.0) for _k in _keys if _k)
    _don = sum(_decompose_tiered_fee(_tetcamp_family_raw_sum.get(_k, 0.0),
                                      TET_CAMP_FEE * _tetcamp_family_kids_count.get(_k, 0))[1] for _k in _keys if _k)
    _emails = _family_emails_by_root[_root]
    _log_family_change("Tet Camp", _labels, [tetcamp_family_fee.get(_e) for _e in _emails], _total)
    for _e in _emails:
        email_to_tetcamp_kids[_e] = list(_labels)
        tetcamp_family_fee[_e] = _total
        if _don:
            tetcamp_family_donation[_e] = (_don, _total, _raw)
        else:
            tetcamp_family_donation.pop(_e, None)

# Winter Camp -- grade-tiered fee, embedded donation and raw roster total, summed across the family's row keys.
for _root, _rws in _rows_by_family(winter_camp_roster_rows, "Participant Name").items():
    _labels = dedupe([_r["Participant Name"] + " (" + _r.get("Grade This Year", "") + ")" for _r in _rws])
    _keys = dedupe([_winter_camp_row_key(_r) for _r in _rws])
    _total = sum(_winter_camp_family_fee_sum.get(_k, 0.0) for _k in _keys)
    _don = sum(_winter_camp_family_donation_sum.get(_k, 0.0) for _k in _keys)
    _raw = sum(_winter_camp_family_raw_sum.get(_k, 0.0) for _k in _keys)
    _emails = _family_emails_by_root[_root]
    _log_family_change("Winter Camp", _labels, [winter_camp_family_fee.get(_e) for _e in _emails], _total)
    for _e in _emails:
        email_to_winter_camp_kids[_e] = list(_labels)
        winter_camp_family_fee[_e] = _total
        if _don:
            winter_camp_family_donation[_e] = (_don, _total, _raw)
        else:
            winter_camp_family_donation.pop(_e, None)

# Shachbag Camp -- flat fee per registered participant.
for _root, _rws in _rows_by_family(shachbag_roster_rows, "Participant Name").items():
    _labels = dedupe([_r["Participant Name"] + " (" + _r.get("Grade This Year", "") + ")" for _r in _rws])
    _total = sum(_shachbag_row_fee(_r) for _r in _rws)
    _emails = _family_emails_by_root[_root]
    _log_family_change("Shachbag Camp", _labels, [shachbag_family_fee.get(_e) for _e in _emails], _total)
    for _e in _emails:
        email_to_shachbag_kids[_e] = list(_labels)
        shachbag_family_fee[_e] = _total

print("families whose fee for an event was split across emails and is now whole:", len(family_consolidation_log))
for _ev, _kids, _olds, _new in family_consolidation_log:
    print(f"   {_ev}: {_kids} -- was {' / '.join(f'${v:,.2f}' for v in _olds)}, now ${_new:,.2f}")
if family_ec_links:
    print("children with no email on file, joined to a family by emergency contact + surname:",
          "; ".join(f"{c} (emergency contact \"{ec}\", sibling of {sib})" for c, ec, sib in dedupe(family_ec_links)))

def _family_seen(key, signup):
    """True if ANY email on file for this roster key's family already has a Signups row for this signup -- used by
    the "registered but not yet paid" backfills so one family can never get two rows for the same event just
    because its children sit under different emails. (`seen` is built in the Signups section further down.)"""
    return any((_e, signup) in seen for _e in _family_emails_of(key))

# =========================================================================
# Withdrawals, part 1 -- added Oct 6, 2026, per Michal. She maintains a small helper sheet, "Withdrawals for
# Payments tracker" (Date, parent name, participant name, event, refund type [Refund/Adjust/Both], updated
# installment amount [Adjust], refund amount [Refund]), logged whenever a family withdraws a participant
# mid-season. Only parsed far enough here (parent name + event -> signup) to know WHICH (name, signup) pairs
# have withdrawn -- used right below in the Transactions loop. The fuller detail (Authorize.net credit
# cross-check, Signups tab Status override, the new Withdrawals tab) is built after tx_rows exists -- see
# "Withdrawals, part 2" after the Scholarships section below.
#
# Per Michal, Oct 6, 2026: she removes a withdrawn participant from the live Roster/Seminar Roster/Yom Tzofe
# Roster sheet herself (not something build.py does) -- the existing sibling-tier pricing (annual_family_total/
# seminar_family_fee/yomtzofe_family_fee) already recomputes automatically off however many kids are left on
# that live sheet, so Expected Total needs no separate override here. One side effect of that approach: the
# Transactions tab's roster-match check is recomputed live against the CURRENT roster every run, so if an
# ENTIRE family withdraws and Michal removes them completely, their PAST (already-fine) transactions would
# otherwise flip to a false "No roster match found" simply because they're no longer on the roster at all. The
# set built below is consulted in the Transactions loop to catch that specific case and substitute a
# "withdrawn" note instead of a false flag.
_WITHDRAWALS_PATH = os.path.join(DATA_DIR, "withdrawals_refresh.csv")
withdrawal_rows_raw = []
if os.path.exists(_WITHDRAWALS_PATH):
    with open(_WITHDRAWALS_PATH, newline="") as f:
        withdrawal_rows_raw = list(csv.DictReader(f))

def _withdrawal_event_to_signup(event_raw):
    """Returns the matched signup constant, or None if event_raw doesn't recognizably name one -- added Dec 2,
    2026, per Michal (see _resolve_ambiguous_withdrawal_signup below). This USED TO silently default anything
    unrecognized straight to ANNUAL, which produced a real wrong answer for two helper-sheet rows where the
    event column is just the literal placeholder text "event" (Floman/Gili, Oct 25 2026; shay/Daniela, Nov 25
    2026): Michal confirmed the shay/Daniela row is actually a Winter Camp withdrawal, but it got silently filed
    under Annual Membership and then "correctly" (for the wrong reason) reported as "no matching Authorize.net
    credit found" -- it was searching the wrong signup's credits the whole time, even though a real $400 Winter
    Camp credit for this family existed right there on Transactions. Only an EXPLICIT "yearly"/"annual" mention
    (or a genuinely blank cell) is still treated as an unambiguous Annual Membership call here -- anything else
    unrecognized now returns None so the caller resolves it properly instead of guessing."""
    event_raw = (event_raw or "").strip().lower()
    if not event_raw or "yearly" in event_raw or "annual" in event_raw:
        return ANNUAL
    elif "yom tzofe" in event_raw or "yomtzofe" in event_raw:
        return YOM_TZOFE
    elif "tet camp" in event_raw or "tetcamp" in event_raw:
        return TET_CAMP
    elif "winter camp" in event_raw or "wintercamp" in event_raw:
        return WINTER_CAMP
    elif "shachbag" in event_raw:
        return SHACHBAG_CAMP
    elif _is_midyear_text(event_raw):
        return MIDYEAR_SEMINAR
    elif "seminar" in event_raw:
        return SEMINAR
    return None  # unrecognized (e.g. the literal placeholder "event") -- caller must resolve, not guess

_ALL_WITHDRAWAL_SIGNUPS = [ANNUAL, SEMINAR, YOM_TZOFE, TET_CAMP, WINTER_CAMP, SHACHBAG_CAMP, MIDYEAR_SEMINAR]
_WITHDRAWAL_EVENT_LABEL = {ANNUAL: "Annual Membership", SEMINAR: "Opening Seminar", YOM_TZOFE: "Yom Tzofe",
                            TET_CAMP: "Tet Camp", WINTER_CAMP: "Winter Camp", SHACHBAG_CAMP: "Shachbag Camp",
                            MIDYEAR_SEMINAR: "Mid-Year Seminar"}

def _resolve_ambiguous_withdrawal_signup(parent_name, refund_amt_expected, w_date):
    """Added Dec 2, 2026, per Michal: when the helper sheet's event column is unrecognized (see
    _withdrawal_event_to_signup above), try every signup type and see which one actually has an Authorize.net
    credit matching the logged refund amount for this family within the usual withdrawal-credit window --
    confirmed this correctly identifies the shay/Daniela row as Winter Camp ($400.00 logged, a $400.00 credit
    found only under Winter Camp, nothing under any other signup). Returns (signup, matched) -- matched is True
    only if EXACTLY ONE signup produced a credit total equal to refund_amt_expected (within 1 cent); falls back
    to (ANNUAL, False) -- the old default -- if nothing matches or more than one signup ties, so this can never
    end up MORE wrong than the old behavior, and the caller adds a visible Notes flag either way so the
    ambiguity itself is never silently hidden again."""
    if refund_amt_expected is None:
        return ANNUAL, False
    hits = []
    for candidate in _ALL_WITHDRAWAL_SIGNUPS:
        email, _ = _resolve_withdrawal_family(parent_name, candidate)
        if not email:
            continue
        credits = _find_matching_withdrawal_credits(email, candidate, w_date)
        if credits and abs(sum(-r[3] for r in credits) - refund_amt_expected) < 0.01:
            hits.append(candidate)
    if len(hits) == 1:
        return hits[0], True
    return ANNUAL, False

withdrawn_name_signup = set()  # (parent name lower, signup) -- consulted in the Transactions loop right below
for _wr in withdrawal_rows_raw:
    _w_parent = (_wr.get("parent name") or "").strip()
    _w_rtype = (_wr.get("refund type") or "").strip()
    if not _w_parent or not _w_rtype:
        continue  # blank/incomplete row -- skip rather than guess
    _w_signup = _withdrawal_event_to_signup(_wr.get("event"))
    if _w_signup is None:
        # Ambiguous event text -- suppress the false "no roster match" flag against EVERY signup type rather
        # than guessing just one, since this safety net only ever prevents a false positive (see "Withdrawals,
        # part 1" above) and never itself claims a specific event.
        for _s in _ALL_WITHDRAWAL_SIGNUPS:
            withdrawn_name_signup.add((_w_parent.lower(), _s))
    else:
        withdrawn_name_signup.add((_w_parent.lower(), _w_signup))

# Added Dec 20, 2026, per Michal (Brav / Gan): Asaf Brav's Annual Membership was paid, and later refunded, on a
# card in the name of Yingjin Gan, while the withdrawal is logged under the parent, Omer Brav. With the family
# off the Annual roster the two receipts showed "No roster match found" and the withdrawal showed "(no match)":
# the payer NAME matched nothing. The receipts do carry Omer Brav's own email, and the Opening Seminar roster
# still lists him with that email. So: for every parent named on the Withdrawals sheet, collect the family
# emails that name carries on ANY roster (Annual or any event, fixed or live), and treat a payment from one of
# those emails the same way as a payment under the parent's name -- both here (no false "no roster match" flag)
# and in _resolve_withdrawal_family below. This needs no name alias and covers the next card-in-someone-else's-
# name case as long as the family appears on some roster.
def _withdrawal_parent_emails(parent_name):
    _k = (parent_name or "").strip().lower()
    _out = []
    for _m in (name_to_family_key, name_to_seminar_family_key, name_to_yomtzofe_family_key, name_to_tetcamp_family_key,
               name_to_winter_camp_family_key, name_to_shachbag_family_key, name_to_midyear_family_key):
        _e = (_m.get(_k) or "").strip().lower()
        if _e and "@" in _e and _e not in _out:
            _out.append(_e)
    return _out

withdrawn_email_signup = set()  # (family email lower, signup)
for (_w_parent_l, _w_s) in list(withdrawn_name_signup):
    for _e in _withdrawal_parent_emails(_w_parent_l):
        withdrawn_email_signup.add((_e, _w_s))

# Added Dec 29, 2026, per Michal (Bar Siman Tov): the Withdrawals sheet named the parent "Efrat givaty", a
# spelling that is on no roster and on no receipt ("Efrat Givati bar siman tov"), so neither the name nor the
# parent-email lookup above found the family, and with the participant already off the Shachbag sheet the
# Shachbag payment and its refund showed "No roster match found". The PARTICIPANT's name is the reliable
# part of the row: look the child up on every roster (fixed ones included), take the family's emails, and use
# those the same way.
def _withdrawal_participant_emails(participant_name):
    _words = sorted(_w for _w in re.split(r"[\s,]+", (participant_name or "").lower()) if _w)
    if len(_words) < 2:
        return []
    _roots = set()
    for _n in list(_fam_parent):
        if _n.startswith("c:") and sorted(_w for _w in re.split(r"[\s,]+", _n[2:]) if _w) == _words:
            _roots.add(_fam_find(_n))
    if len(_roots) != 1:
        return []  # not on any roster, or two different families have a child by that name -- don't guess
    return sorted(_e for _e in _family_emails_by_root.get(next(iter(_roots)), ()) if "@" in _e and not _e.startswith("no-email:"))

for _wr in withdrawal_rows_raw:
    if not (_wr.get("parent name") or "").strip() or not (_wr.get("refund type") or "").strip():
        continue
    _w_signup = _withdrawal_event_to_signup(_wr.get("event"))
    for _e in _withdrawal_participant_emails(_wr.get("participant name")):
        for _s in ([_w_signup] if _w_signup is not None else _ALL_WITHDRAWAL_SIGNUPS):
            withdrawn_email_signup.add((_e, _s))

notes_map = {
    "k.mijelshon@gmail.com|" + ANNUAL: "2 kids on file (Yuval Elena, Gal Irma) -- confirm whether this payment covers one or both.",
    "meitalyitzhak@gmail.com|" + STORE: ("Tapuach Store merchandise purchase ($30.00) -- unrelated to Annual/Seminar signup fees. Logged "
                                          "here for a complete ledger, but excluded from the Signups tab and the Dashboard's "
                                          "by-signup-type totals."),
}

# Per-transaction notes, keyed by Transaction ID -- for one-off cases where the same note shouldn't repeat on
# every row for that payer/signup (e.g. one specific duplicate charge and its matching refund).
txn_notes = {
    "81775016104": ("Description was \"Offline Registration for Event: ... by: Michal Sheves\" -- Michal keyed this payment in "
                     "manually rather than the family paying online themselves. Matched as a Seminar signup."),
    "121779727125": ("This looks like a duplicate/double-submitted charge (same amount, same second, as the row above) -- "
                     "see the Aug 19 credit for the same invoice below, which refunds it."),
    "121784618133": "Refund (Credit) of the duplicate Aug 17 charge above -- nets that duplicate back out. Entered as a negative amount.",
    # Added Nov 26, 2026, per Michal: a double-charge refund, confirmed NOT a withdrawal -- she caught two
    # $1,030 Shachbag Camp charges made 6 minutes apart on Nov 23, 2026 (txns 81923885971 and 81923894103,
    # same invoice dac6e2b8de46301ecc0e) and issued this credit on Nov 25 to net one of them back out.
    "121946552287": ("Refund of a duplicate Shachbag Camp charge -- two $1,030 charges 6 minutes apart on Nov 23, 2026 "
                      "(txns 81923885971 and 81923894103, same invoice), refunded here to net one back out. Not a "
                      "withdrawal -- this family did not drop out of Shachbag Camp."),
}
txn_notes.update(venmo_notes)  # per-row notes for Venmo signups with an unrecognized event or unmatched participant name
txn_notes.update(store_order_notes)  # per-row notes for new-storefront orders whose "For:" participant isn't on either roster

tx_rows = []
resolved_email = {}  # txn_id -> the roster email key actually used to match (may differ from the payer's own
                      # email via the name fallback below) -- used downstream for family totals/notes.
for (date, time, signup, amount, name, email, card, invoice, txn_id) in transactions:
    alias_note = ""
    # Confirmed-correction normalization (see KNOWN_PAYER_NAME_ALIASES above) -- applied once here and reused for
    # every payer-name lookup below (roster alias_map fallback AND the Withdrawals suppression check), so the two
    # can never drift out of sync.
    _payer_name_key = KNOWN_PAYER_NAME_ALIASES.get(name.strip().lower(), name.strip().lower())
    if signup in CHAPERONE_EVENT_OF:
        matched = ""
        flag = "OK"
        resolved_email[txn_id] = email.lower()
        alias_note = _CHAPERONE_NOTE
    elif signup == STORE:
        matched = ""
        flag = "OK"
        resolved_email[txn_id] = email.lower()
        if txn_id in unrecognized_desc and txn_id not in void_notes:
            flag = "Unrecognized description -- check"
            alias_note = (f"Receipt description \"{unrecognized_desc[txn_id]}\" doesn't match any event or the "
                          f"Tapuach Store, so this is sitting under Store by default. Please confirm what it was for.")
    else:
        if signup == SEMINAR:
            lookup = email_to_seminar_kids
        elif signup == YOM_TZOFE:
            lookup = email_to_yomtzofe_kids
        elif signup == TET_CAMP:
            lookup = email_to_tetcamp_kids
        elif signup == MIDYEAR_SEMINAR:
            lookup = email_to_midyear_kids
        elif signup == WINTER_CAMP:
            lookup = email_to_winter_camp_kids
        elif signup == SHACHBAG_CAMP:
            lookup = email_to_shachbag_kids
        else:
            lookup = email_to_kids
        lookup_key = email.lower()
        kids = dedupe(lookup.get(lookup_key, []))
        if not kids:
            # No roster row has this billing email on file -- fall back to matching the payer's name against a
            # parent name on the roster (e.g. Sharon Blumenkranz paying from a work email, not the one on file).
            if signup == SEMINAR:
                alias_map = name_to_seminar_family_key
            elif signup == YOM_TZOFE:
                alias_map = name_to_yomtzofe_family_key
            elif signup == TET_CAMP:
                alias_map = name_to_tetcamp_family_key
            elif signup == MIDYEAR_SEMINAR:
                alias_map = name_to_midyear_family_key
            elif signup == WINTER_CAMP:
                alias_map = name_to_winter_camp_family_key
            elif signup == SHACHBAG_CAMP:
                alias_map = name_to_shachbag_family_key
            else:
                alias_map = name_to_family_key
            alias_email = alias_map.get(_payer_name_key)
            if alias_email:
                alias_kids = dedupe(lookup.get(alias_email, []))
                if alias_kids:
                    kids = alias_kids
                    lookup_key = alias_email
                    # A "no-email:" key is the synthetic placeholder _winter_camp_row_key() hands out for a
                    # registration with no real email on file at all (added Nov 26, 2026, per Michal) -- it's an
                    # internal bookkeeping key, not a real roster email, so it shouldn't show up verbatim in a
                    # note Michal actually reads.
                    _roster_email_label = ("no email on file for this family" if alias_email.startswith("no-email:")
                                            else f"roster email {alias_email}")
                    alias_note = (f"Payer email ({email}) doesn't match anything on the roster -- matched by payer "
                                  f"name to the family on file instead ({_roster_email_label}).")
        resolved_email[txn_id] = lookup_key
        matched = "; ".join(kids)
        # Matching more than one kid isn't flagged as a review item (changed Aug 28, 2026, per Michal): both
        # Annual and Seminar totals are always tracked per FAMILY, not per kid, so this workbook's math never
        # actually depends on knowing which specific kid a given payment covers -- "Matched Child(ren)" still shows
        # everyone the fee is based on, it just isn't treated as something to review/reconcile. Only a payer who
        # can't be matched to anyone on the roster at all is a real problem worth flagging.
        if kids:
            flag = "OK"
        elif (_payer_name_key, signup) in withdrawn_name_signup or (email.strip().lower(), signup) in withdrawn_email_signup:
            # Added Oct 6, 2026 -- this family is logged on the Withdrawals helper sheet for this signup, so a
            # missing roster match here most likely means Michal already removed them from the live roster
            # sheet entirely, not a real data problem. See "Withdrawals, part 1" above.
            flag = "OK"
            alias_note = alias_note or (f"{name.strip()} withdrew from this signup and was removed from the live "
                                         f"roster -- no roster match is expected anymore; see the Withdrawals tab.")
        else:
            flag = "No roster match found"
            # Added Dec 31, 2026, per Michal (Emily Friedman-Novak's Mid-Year Seminar payment): an event payment
            # is matched against that EVENT's registration sheet, so a family that is on the Annual roster but
            # whose child is not on the event's sheet yet shows "no roster match" -- which reads as if the family
            # were unknown. Say what is actually missing. The flag stays, since it still needs a look.
            if signup != ANNUAL and not alias_note:
                _ann_key = email.strip().lower()
                if not email_to_kids.get(_ann_key):
                    _ann_key = name_to_family_key.get(_payer_name_key, "")
                _ann_kids = dedupe(email_to_kids.get(_ann_key, [])) if _ann_key else []
                if _ann_kids:
                    alias_note = (f"This family is on the Annual roster ({'; '.join(_ann_kids)}), but none of them is on "
                                  f"this event's registration sheet yet -- paid before the registration came through, "
                                  f"or registered under a different name. It will match once the child appears there.")
    note = txn_notes.get(txn_id) or notes_map.get(email.lower() + "|" + signup, "") or alias_note
    tx_rows.append([date, time, signup, amount, name, email, card, invoice, txn_id, matched, flag, note])

# Fixed at 200 through Sep 12, 2026 -- caught Sep 13, 2026, per Michal: every COUNTIFS/SUMIFS/SUM formula on the
# Signups and Dashboard tabs that reads from the Transactions tab used a hardcoded "$200" range end. That was
# never actually tied to the real transaction count, and by Sep 2026 the season had grown past 200 real rows --
# so any transaction landing at row 201+ (e.g. a family's 2nd/3rd installment payment, added near the bottom of
# a freshly-appended thread_*.csv) was silently excluded from Signups' "# Payments"/"Total Paid" columns and every
# Dashboard total, even though it was correctly sitting right there on the Transactions tab itself. TX_LAST_ROW is
# now computed from the actual row count every time this script runs, so it always covers every real row no matter
# how large the season's transaction count grows -- no more manual bumping of a magic number.
# =========================================================================
# Mid-Year Seminar: which price did each family pick (added Dec 29, 2026, per Michal)
# The family chooses $145 (subsidized) or $330 (full) per participant at checkout and nothing on the
# registration sheet records the choice, so it is read from the money: for a family with N participants the
# valid totals are N x 145 plus 185 for every participant at the full price. If what they have paid is exactly
# one of those, that is their expected total (so both prices show as "Paid in full"). Nothing paid, or less than
# N x 145: expected stays N x 145. Paid more than N x 145 but not an exact mix: expected is the highest valid
# total below what they paid, so the row shows as "Overpaid -- check" instead of guessing.
# =========================================================================
midyear_price_note = {}  # family email -> sentence for the Signups note
_my_paid_by_root = defaultdict(float)
for _row in tx_rows:
    if _row[2] == MIDYEAR_SEMINAR:
        _res = _norm_email(resolved_email.get(_row[8], _row[5]))
        if _res:
            _my_paid_by_root[_fam_find("e:" + _res)] += float(_row[3] or 0)
_my_done_roots = set()
for _e0 in list(midyear_family_fee):
    _root = _fam_find("e:" + _e0)
    if _root in _my_done_roots:
        continue
    _my_done_roots.add(_root)
    _n = len(dedupe(email_to_midyear_kids.get(_e0, [])))
    if not _n:
        continue
    _paid = round(_my_paid_by_root.get(_root, 0.0), 2)
    _step = MIDYEAR_SEMINAR_FEE_FULL - MIDYEAR_SEMINAR_FEE
    _options = [(MIDYEAR_SEMINAR_FEE * _n + _step * _k, _k) for _k in range(_n + 1)]
    _exact = [(_t, _k) for _t, _k in _options if abs(_t - _paid) < 0.01]
    if _exact:
        _total, _k_full = _exact[0]
        _how = "read from the amount paid"
    elif _paid <= MIDYEAR_SEMINAR_FEE * _n:
        _total, _k_full = MIDYEAR_SEMINAR_FEE * _n, 0
        _how = ("assumed until a payment shows otherwise" if _paid <= 0
                else "assumed, since what was paid so far is below the subsidized total")
    else:
        _total, _k_full = max((_t, _k) for _t, _k in _options if _t <= _paid)
        _how = (f"the ${_paid:,.2f} paid is not an exact mix of the two prices, so the nearest one below it is "
                f"used -- please check")
    _parts = []
    if _n - _k_full:
        _parts.append(f"{_n - _k_full} at the subsidized ${MIDYEAR_SEMINAR_FEE:.0f}")
    if _k_full:
        _parts.append(f"{_k_full} at the full ${MIDYEAR_SEMINAR_FEE_FULL:.0f}")
    _sentence = f"{' + '.join(_parts)} = ${_total:,.2f} ({_how})"
    for _e in (set(_family_emails_by_root.get(_root, ())) | {_e0}):
        if _e in midyear_family_fee:
            midyear_family_fee[_e] = _total
            midyear_price_note[_e] = _sentence
# Roster tab's Fee column: the price per participant when the whole family is at one price; text when it is a mix.
_my_ws = wb["Mid-Year Seminar Roster"]
for _i, _mrow in enumerate(midyear_roster_rows):
    _k = _norm_email(_mrow.get("Parent 1 Email", "")) or _norm_email(_mrow.get("Email", ""))
    _n = len(dedupe(email_to_midyear_kids.get(_k, [])))
    _tot = midyear_family_fee.get(_k)
    if _n and _tot is not None:
        _per = round(_tot / _n, 2)
        _my_ws.cell(row=3 + _i, column=3).value = (_per if _per in (MIDYEAR_SEMINAR_FEE, MIDYEAR_SEMINAR_FEE_FULL)
                                                   else "mix of $145 and $330")
print("mid-year seminar prices read from payments:",
      "; ".join(sorted(set(midyear_price_note.values()))) or "no registrations yet")

TX_LAST_ROW = 2 + len(tx_rows) + 20  # +20 matches the shaded "add new rows here" buffer below the data (Transactions tab)

# Auto-detect and log Donation Add-ons for the embedded-donation Seminar families found above
# (seminar_family_donation). The donation is baked into the family's agreed total from the moment they signed up
# -- it isn't something that only becomes real once enough cash has come in -- so it's logged as soon as there's
# any payment for that signup, on the most recent one so far, regardless of whether the family still has more
# installments left to pay. (Corrected Aug 28, 2026, per Michal: an earlier version of this logic waited for
# total payments to cross the base fee before logging anything, which she didn't ask for and doesn't want --
# Brutman/Yonatan should show the $25 donation now, even though only 1 of 3 installments has come in.)
_seminar_pay_by_family = defaultdict(list)  # lookup key -> [(datetime, txn_id, amount), ...]
for _d, _row in _parsed_tx:
    _txn_id = _row[8]
    if _row[2] != SEMINAR:
        continue
    _lookup_key = resolved_email.get(_txn_id, _row[5])
    if _lookup_key in seminar_family_donation:
        _seminar_pay_by_family[_lookup_key].append((_d, _txn_id, _row[3]))

donations_map = {}     # txn_id -> donation amount, auto-populated onto the Transactions "Donation Add-on" column
donation_notes = {}    # txn_id -> explanatory note, prepended to that row's Notes
for _key, _pays in _seminar_pay_by_family.items():
    _donation_amt, _base_total, _raw_total = seminar_family_donation[_key]
    _pays.sort(key=lambda p: p[0])
    _running = sum(_amt for _d_unused, _txn_id_unused, _amt in _pays)
    _latest_txn_id = _pays[-1][1]
    donations_map[_latest_txn_id] = _donation_amt
    _progress = ("fully paid" if _running >= _base_total
                 else f"${_running:.2f} of the ${_base_total:.2f} base paid so far, still mid-installment-plan")
    donation_notes[_latest_txn_id] = (
        f"Auto-detected Donation Add-on: this family's Seminar Roster Participant Fee (${_raw_total:.2f}) bakes in "
        f"a ${_donation_amt:.0f} voluntary donation on top of the real ${_base_total:.2f} fee (Price Reference "
        f"only lists $345/$305 per participant). Logged here regardless of remaining installments ({_progress}).")

# Auto-detect and log Donation Add-ons for the embedded-donation Winter Camp families found above
# (winter_camp_family_donation) -- added Nov 17, 2026, per Michal, same mechanism and same "log as soon as any
# payment exists, regardless of remaining installments" rule as the Seminar block just above.
_winter_camp_pay_by_family = defaultdict(list)  # lookup key -> [(datetime, txn_id, amount), ...]
for _d, _row in _parsed_tx:
    _txn_id = _row[8]
    if _row[2] != WINTER_CAMP:
        continue
    _lookup_key = resolved_email.get(_txn_id, _row[5])
    if _lookup_key in winter_camp_family_donation:
        _winter_camp_pay_by_family[_lookup_key].append((_d, _txn_id, _row[3]))

for _key, _pays in _winter_camp_pay_by_family.items():
    _donation_amt, _base_total, _raw_total = winter_camp_family_donation[_key]
    _pays.sort(key=lambda p: p[0])
    _running = sum(_amt for _d_unused, _txn_id_unused, _amt in _pays)
    _latest_txn_id = _pays[-1][1]
    donations_map[_latest_txn_id] = donations_map.get(_latest_txn_id, 0.0) + _donation_amt
    _progress = ("fully paid" if _running >= _base_total
                 else f"${_running:.2f} of the ${_base_total:.2f} base paid so far, still mid-installment-plan")
    _wc_dnote = (
        f"Auto-detected Donation Add-on: this family's Winter Camp Roster Participant Fee(s) (${_raw_total:.2f}) "
        f"bake in a ${_donation_amt:.0f} voluntary donation on top of the real ${_base_total:.2f} grade-tiered "
        f"fee (see Read Me). Logged here regardless of remaining installments ({_progress}).")
    donation_notes[_latest_txn_id] = ((donation_notes[_latest_txn_id] + " " + _wc_dnote)
                                       if donation_notes.get(_latest_txn_id) else _wc_dnote)

# Auto-detect and log Donation Add-ons for the embedded-donation Tet Camp families found above
# (tetcamp_family_donation) -- added Nov 17, 2026, per Michal, same mechanism as the Seminar/Winter Camp blocks
# above. No live case exists yet (all 3 current Tet Camp registrants show a clean $900), but this makes Tet
# Camp ready the same way, instead of a future embedded donation here going undetected.
_midyear_pay_by_family = defaultdict(list)  # lookup key -> [(datetime, txn_id, amount), ...]
for _d, _row in _parsed_tx:
    _txn_id = _row[8]
    if _row[2] != MIDYEAR_SEMINAR:
        continue
    _lookup_key = resolved_email.get(_txn_id, _row[5])
    if _lookup_key in midyear_family_donation:
        _midyear_pay_by_family[_lookup_key].append((_d, _txn_id, _row[3]))

for _key, _pays in _midyear_pay_by_family.items():
    _donation_amt, _base_total, _raw_total = midyear_family_donation[_key]
    _pays.sort(key=lambda p: p[0])
    _running = sum(_amt for _d_unused, _txn_id_unused, _amt in _pays)
    _latest_txn_id = _pays[-1][1]
    donations_map[_latest_txn_id] = donations_map.get(_latest_txn_id, 0.0) + _donation_amt
    _progress = ("fully paid" if _running >= _base_total
                 else f"${_running:.2f} of the ${_base_total:.2f} base paid so far, still mid-installment-plan")
    _my_dnote = (
        f"Auto-detected Donation Add-on: this family's Mid-Year Seminar Roster Participant Fee(s) (${_raw_total:.2f}) "
        f"bake in a ${_donation_amt:.0f} voluntary donation on top of the real ${_base_total:.2f} flat fee "
        f"(see Read Me). Logged here regardless of remaining installments ({_progress}).")
    donation_notes[_latest_txn_id] = ((donation_notes[_latest_txn_id] + " " + _my_dnote)
                                       if donation_notes.get(_latest_txn_id) else _my_dnote)

_tetcamp_pay_by_family = defaultdict(list)  # lookup key -> [(datetime, txn_id, amount), ...]
for _d, _row in _parsed_tx:
    _txn_id = _row[8]
    if _row[2] != TET_CAMP:
        continue
    _lookup_key = resolved_email.get(_txn_id, _row[5])
    if _lookup_key in tetcamp_family_donation:
        _tetcamp_pay_by_family[_lookup_key].append((_d, _txn_id, _row[3]))

for _key, _pays in _tetcamp_pay_by_family.items():
    _donation_amt, _base_total, _raw_total = tetcamp_family_donation[_key]
    _pays.sort(key=lambda p: p[0])
    _running = sum(_amt for _d_unused, _txn_id_unused, _amt in _pays)
    _latest_txn_id = _pays[-1][1]
    donations_map[_latest_txn_id] = donations_map.get(_latest_txn_id, 0.0) + _donation_amt
    _progress = ("fully paid" if _running >= _base_total
                 else f"${_running:.2f} of the ${_base_total:.2f} base paid so far, still mid-installment-plan")
    _tc_dnote = (
        f"Auto-detected Donation Add-on: this family's Tet Camp Roster Participant Fee(s) (${_raw_total:.2f}) "
        f"bake in a ${_donation_amt:.0f} voluntary donation on top of the real ${_base_total:.2f} flat fee "
        f"(see Read Me). Logged here regardless of remaining installments ({_progress}).")
    donation_notes[_latest_txn_id] = ((donation_notes[_latest_txn_id] + " " + _tc_dnote)
                                       if donation_notes.get(_latest_txn_id) else _tc_dnote)

# Merge in the storefront's "$X Donation" line items detected above (Michal, Sep 4, 2026) -- same mechanism as the
# embedded-Seminar/Winter-Camp/Tet-Camp donations just above: populates the Transactions "Donation Add-on" column and
# flows straight onto the Donations tab.
for _store_txn_id, _store_donation_amt in store_order_donations.items():
    donations_map[_store_txn_id] = donations_map.get(_store_txn_id, 0.0) + _store_donation_amt
    _store_dnote = f"Storefront \"Donation\" line item (${_store_donation_amt:.0f}) -- also broken out on the Donations tab."
    donation_notes[_store_txn_id] = ((donation_notes[_store_txn_id] + " " + _store_dnote)
                                      if donation_notes.get(_store_txn_id) else _store_dnote)

for _tr in tx_rows:
    _dnote = donation_notes.get(_tr[8])
    if _dnote:
        _tr[11] = (_dnote + " " + _tr[11]) if _tr[11] else _dnote
    _vnote = void_notes.get(_tr[8])
    if _vnote:
        _tr[11] = (_vnote + " " + _tr[11]) if _tr[11] else _vnote

ws = wb.create_sheet("Transactions")
ws["A1"] = (f"Raw payment ledger -- one row per Authorize.net receipt email or Venmo signup payment, {TX_DATE_RANGE} "
            f"({len(tx_rows)} transactions). Add new rows below as new receipts arrive. Column G shows \"Venmo\" for rows sourced "
            "from Michal's \"Venmo signups for tracker\" sheet (added Aug 31, 2026) instead of an Authorize.net receipt -- those "
            "have no card info and no installment plans, always paid in full. Column M auto-fills for Seminar families whose "
            "Roster fee bakes in a donation (see Read Me); for anything else, if a payment is higher than the signup price, check "
            "whether it includes an optional Donation Add-on (see Price Reference) and log it in column M yourself. Columns O/P "
            "(added Aug 30, 2026, per Michal) show Authorize.net's ~2% processing fee and what actually lands in the account after "
            "it -- fee is 0 on refunds/credits (negative amounts) and on Venmo rows, since neither is charged an Authorize.net fee.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:P1")
ws.row_dimensions[1].height = 52

# Authorize.net's processing fee -- applied to the gross charge (column D), not just the signup portion, since
# that's what Authorize.net actually assesses the fee against. Michal, Aug 30, 2026: ~2%, and NOT charged on
# refunds/credits -- those already show as a negative Amount, so the IF below zeroes the fee out for them rather
# than computing a (nonsensical) negative fee. Also zeroed for Venmo rows (column G = "Venmo", added Aug 31,
# 2026) -- Venmo signup payments never go through Authorize.net, so no such fee applies to them at all.
AUTHNET_FEE_RATE = 0.02

headers = ["Date", "Time", "Signup", "Amount", "Payer Name", "Payer Email", "Card / Payment Method", "Invoice #",
           "Transaction ID", "Matched Child(ren)", "Review Flag", "Notes", "Donation Add-on\n(enter manually)",
           "Net Toward Signup Fee", "Authorize.net Fee\n(2%, none on refunds/Venmo)", "Amount After Fee"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

donation_dv = DataValidation(type="list", formula1='"25,50,100,200,500,1000"', allow_blank=True,
                              showDropDown=False, error="Pick a donation amount or leave blank.",
                              errorTitle="Donation Add-on")
ws.add_data_validation(donation_dv)

for i, row in enumerate(tx_rows):
    rownum = 3 + i
    body_row(ws, rownum, row, len(row), start_col=1)
    ws.cell(row=rownum, column=4).number_format = CURRENCY
    flagcell = ws.cell(row=rownum, column=11)
    if flagcell.value == "OK":
        flagcell.fill = GREEN_FILL
    else:
        flagcell.fill = ORANGE_FILL
    don_cell = ws.cell(row=rownum, column=13, value=donations_map.get(row[8]))
    don_cell.fill = YELLOW_FILL
    don_cell.font = BODY_FONT
    don_cell.border = BORDER
    don_cell.number_format = CURRENCY
    donation_dv.add(don_cell)
    net_cell = ws.cell(row=rownum, column=14,
                        value=f'=D{rownum}-IF(M{rownum}="",0,M{rownum})')
    net_cell.font = BODY_FONT
    net_cell.border = BORDER
    net_cell.number_format = CURRENCY
    fee_cell = ws.cell(row=rownum, column=15,
                        value=f'=IF(AND(D{rownum}>0,G{rownum}<>"Venmo"),D{rownum}*{AUTHNET_FEE_RATE},0)')
    fee_cell.font = BODY_FONT
    fee_cell.border = BORDER
    fee_cell.number_format = CURRENCY
    afterfee_cell = ws.cell(row=rownum, column=16, value=f'=D{rownum}-O{rownum}')
    afterfee_cell.font = BODY_FONT
    afterfee_cell.border = BORDER
    afterfee_cell.number_format = CURRENCY

# Shaded "add new rows here" area
for r in range(3+len(tx_rows), 3+len(tx_rows)+20):
    for c in range(1, 17):
        ws.cell(row=r, column=c).fill = GREY_FILL
        ws.cell(row=r, column=c).border = BORDER
    ws.cell(row=r, column=14, value=f'=D{r}-IF(M{r}="",0,M{r})').number_format = CURRENCY
    ws.cell(row=r, column=15, value=f'=IF(AND(D{r}>0,G{r}<>"Venmo"),D{r}*{AUTHNET_FEE_RATE},0)').number_format = CURRENCY
    ws.cell(row=r, column=16, value=f'=D{r}-O{r}').number_format = CURRENCY
    donation_dv.add(ws.cell(row=r, column=13))

ws.freeze_panes = "A3"
autofit(ws, [11, 9, 40, 11, 20, 26, 18, 22, 15, 30, 26, 46, 15, 15, 16, 16])
ws.auto_filter.ref = f"A2:P{2+len(tx_rows)}"

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("transactions written:", len(tx_rows))
for row in tx_rows:
    print(row[4], "|", row[2][:20], "|", row[9], "|", row[10])
# Added Sep 20, 2026, per Michal -- a real Authorize.net payment (Ronit Grofman) sat on the Transactions tab all
# morning flagged "No roster match found" and nothing in this script's own printed summary ever said so; Michal
# only caught it by independently cross-checking the source Roster sheet herself. Venmo (STEP 4b) and the
# storefront (STEP 4c) already get an "unresolved/unmatched participant name" count in the summary -- Authorize.net
# receipts (STEP 4, the largest and most common source) never did. This closes that gap so an unmatched payer name
# is impossible to miss in STEP 5/STEP 7 of the daily run, the same as the other two sources already are.
_unrecognized_rows = [row for row in tx_rows if row[10] == "Unrecognized description -- check"]
print("card payments with an unrecognized description (filed under Store, flagged):", len(_unrecognized_rows),
      ("| " + "; ".join(f"{row[4] or '(no name)'} ${row[3]:,.2f} \"{unrecognized_desc.get(row[8], '')}\" ({row[8]})"
                         for row in _unrecognized_rows) if _unrecognized_rows else ""))
print("voided charges counted as $0:", len(void_notes), ("| " + ", ".join(sorted(void_notes)) if void_notes else ""))
_unmatched_roster_rows = [row for row in tx_rows if row[10] == "No roster match found"]
print("Annual/Seminar transactions with no roster match:", len(_unmatched_roster_rows),
      ("| " + "; ".join(f"{row[4]} ({row[2][:20].strip()}, {row[8]})" for row in _unmatched_roster_rows) if _unmatched_roster_rows else ""))

# =========================================================================
# SHEET: Reconciliation (Aug 29, 2026, per Michal) -- cross-checks the receipt-email-derived Transactions tab
# against Authorize.net's own "Transaction Detail" export, which Michal pulls manually from the Authorize.net
# merchant portal every couple of weeks (not daily) into a separate Google Sheet titled "Authorize transaction
# report" (source: https://docs.google.com/spreadsheets/d/1j2KFTe0iYJ6kgw0UzYjLuomS1iRrpDmKkZ7RXq1evU8). Since it's
# refreshed on Michal's own schedule rather than automatically, data/authorize_report.csv is treated as optional --
# if it isn't present (or is stale relative to today), this tab still renders with a note rather than erroring out.
# Purpose: catch any real payment whose receipt email was missed by the Gmail search/parsing in the Transactions
# tab above (e.g. buried in a long thread, or a "Summary of Automated Recurring Billing" digest that never got its
# own line-item receipt email -- see Read Me's Known Limitations). A transaction that's in the Authorize.net report
# but NOT in Transactions is a real gap worth investigating; the reverse (in Transactions but not yet in this
# report) is expected and not flagged, since Transactions is refreshed daily and this report lags behind it.
# =========================================================================
_AUTH_REPORT_PATH = os.path.join(DATA_DIR, "authorize_report.csv")

def _parse_authnet_dt(s):
    # e.g. "10-Aug-2026 03:50:51 AM EDT" -> strip trailing tz abbreviation, parse 12-hour clock.
    s = re.sub(r"\s+[A-Z]{2,4}$", "", s.strip())
    return _dt.strptime(s, "%d-%b-%Y %I:%M:%S %p")

def _settled_amount(rr):
    # Added Oct 1, 2026, per Michal -- her Sep refresh of the "Authorize transaction report" sheet came through
    # without a "Settlement Amount" column at all (it also dropped "Transaction Status", used only for display
    # below). That column had real values when the Payouts tab's Cumulative Gap logic was tested against it on
    # Sep 4, 2026 (see the Payouts tab comments -- that test's $90,930.41 "our settled total" came from this exact
    # field), so this isn't a brand-new design gap, just this particular Authorize.net portal export not including
    # it this time (maybe a different column selection in the portal, or a report-template change on their end).
    # Falling back silently to 0 whenever the column is simply missing (the prior behavior) would make every date's
    # "our settled total" read as $0 and the Cumulative Gap balloon to ~100% of batch volume -- not a real gap,
    # just a missing column -- which is exactly the kind of misleading-but-silent failure this pipeline tries hard
    # to avoid elsewhere (see the Reconciliation/Annual-Seminar-unmatched notes above). So: use the real Settlement
    # Amount when the column is present and populated; otherwise fall back to a reasoned proxy from Total Amount +
    # Action Code + Response Code (Authorize.net's own approved/declined/error flag) -- Response Code "1" means
    # approved, so only approved rows ever contribute: AUTH_CAPTURE settles at +Total Amount, CREDIT settles at
    # -Total Amount (a refund), VOID never settles (never charged) so contributes $0, and a declined/errored
    # attempt (Response Code 2/3) also contributes $0 even though it still gets a Settlement Date/Time stamped on
    # it in this export (confirmed against this month's data -- 11 declined + 3 error rows all have one).
    _raw = (rr.get("Settlement Amount") or "").strip()
    if _raw:
        try:
            return float(_raw)
        except ValueError:
            pass
    if rr.get("Response Code", "").strip() != "1":
        return 0.0
    try:
        _total = float(rr.get("Total Amount") or 0)
    except ValueError:
        return 0.0
    _action = rr.get("Action Code", "").strip()
    if _action == "AUTH_CAPTURE":
        return _total
    if _action == "CREDIT":
        return -_total
    return 0.0  # VOID, or any other/unrecognized Action Code -- never settled, don't guess

def _settled_amount_net_of_fee(rr):
    # Added Nov 19, 2026, per Michal: Payments Hub's own reported batch/payout figures already have
    # Authorize.net's ~2% processing fee taken out -- that's the actual money that lands in the org's bank
    # account, not the gross settled amount _settled_amount() above returns. Comparing our side's GROSS
    # settled $ against Payments Hub's already-fee-net figures was overstating "our" side by roughly that
    # 2% on every transaction, which inflated the Payouts tab's Cumulative Gap and skewed the Payout by
    # Event tab's Allocation Ratio / Estimated Payout away from what actually lands in the bank. This
    # wrapper nets the same AUTHNET_FEE_RATE (2%) out of a positive settled amount -- a real charge -- so
    # both of those comparisons are apples to apples against Payments Hub's figures; a refund/credit (a
    # negative settled amount) is left untouched, same carve-out as the Transactions tab's own per-row fee
    # column, since Authorize.net doesn't charge its fee on those either. Used ONLY for the Payouts tab's
    # Cumulative Gap and the Payout by Event tab's settled/donation totals -- _settled_amount() itself is
    # left returning the gross figure, since nothing else in this workbook needs the fee-net version.
    _samt = _settled_amount(rr)
    return _samt * (1 - AUTHNET_FEE_RATE) if _samt > 0 else _samt

recon_rows = []       # rows to display: (Transaction ID, Submit Date, Name, Email, Amount, Invoice Desc, Status)
recon_other_rows = []  # same shape -- other disagreements between receipts and the report (added Dec 11, 2026)
recon_report_count = 0
recon_report_range = ""
recon_available = os.path.exists(_AUTH_REPORT_PATH)

if recon_available:
    with open(_AUTH_REPORT_PATH, newline="") as f:
        _report_rows = list(csv.DictReader(f))
    recon_report_count = len(_report_rows)

    _report_parsed = []
    for _rr in _report_rows:
        _tid = _rr.get("Transaction ID", "").strip()
        if not _tid:
            continue
        try:
            _rdt = _parse_authnet_dt(_rr.get("Submit Date/Time", ""))
        except ValueError:
            _rdt = None
        _report_parsed.append((_tid, _rdt, _rr))

    _dated = [p for p in _report_parsed if p[1] is not None]
    if _dated:
        _dated.sort(key=lambda p: p[1])
        _r_first, _r_last = _dated[0][1], _dated[-1][1]
        recon_report_range = f"{_r_first:%b %d, %Y} - {_r_last:%b %d, %Y}"

    for _tid, _rdt, _rr in _report_parsed:
        if _tid in _seen_txnid:
            continue  # already accounted for via a receipt email -- no gap
        if _rr.get("Email", "").strip().lower() in TEST_ACCOUNT_EMAILS:
            # See TEST_ACCOUNT_EMAILS above -- this report is pulled independently of `transactions` (which
            # already excludes test-account rows), so it needs its own skip or a real, approved test charge would
            # show up here as a false "gap worth investigating" even though it was never meant to be tracked.
            continue
        if _rr.get("Response Code", "").strip() != "1":
            # Added Oct 5, 2026, per Michal -- a run flagged 4 "gaps" (Orital Karelic $2,130 Aug 23, Gili Sharett
            # $183 Aug 25, Avishag Iluz $740 Aug 27, Amy Nachon $1,550 Sep 27) that a manual Gmail search couldn't
            # explain. Investigation found all 4 (and in fact every single gap in the report at the time, 14 of 14)
            # share one thing: Response Code "2" (declined) or "3" (error) in Authorize.net's own report -- a
            # declined/errored authorization attempt never gets a receipt email at all (nothing was actually
            # charged), so it correctly never appears in data/thread_*.csv. In 3 of those 4 cases the same family's
            # very next attempt for the same amount has Response Code "1" and DOES have a matching receipt -- a
            # normal declined-then-retried-successfully pattern, not a missing receipt. This loop previously had no
            # Response Code check at all, so every declined/errored attempt that Authorize.net happens to log was
            # flagged as a false gap. Same Response Code "1" == approved convention _settled_amount() above already
            # relies on -- skip anything that isn't a genuinely approved transaction before treating it as a gap.
            continue
        _name = (_rr.get("Customer First Name", "").strip() + " " + _rr.get("Customer Last Name", "").strip()).strip()
        recon_rows.append([
            _tid,
            _rdt.strftime("%Y-%m-%d %I:%M %p") if _rdt else _rr.get("Submit Date/Time", ""),
            _name,
            _rr.get("Email", "").strip(),
            float(_rr.get("Total Amount") or 0),
            _rr.get("Invoice Description", "").strip(),
            _rr.get("Transaction Status", "").strip(),
        ])
    recon_rows.sort(key=lambda r: r[1])

    # Added Dec 11, 2026, per Michal's review. The check above only asks one question -- does every approved
    # transaction in Authorize.net's report have a receipt? These are the other ways the two can disagree, listed
    # under the gaps on the tab (and counted separately in the printed summary, so "gaps" keeps its meaning):
    #   - a receipt whose date falls inside the report's range but whose ID isn't in the report at all;
    #   - a receipt and report row that share an ID but not an amount;
    #   - a charge the report marks VOID (counted as $0 on Transactions -- see void_notes above);
    #   - a receipt row dropped for a malformed Transaction ID (see malformed_txn_rows above).
    _report_by_tid = {_tid: _rr for _tid, _rdt, _rr in _report_parsed}
    _receipt_by_tid = {_r["txnid"].strip(): _r for _r in _dedup_tx}
    for _tid, _r in _receipt_by_tid.items():
        if _r["email"].strip().lower() in TEST_ACCOUNT_EMAILS:
            continue
        try:
            _rx_dt = _parse_dt(_r["datetime"])
        except ValueError:
            _rx_dt = None
        _rx_amt = float(_r["amount"])
        _rx_base = [_tid, _rx_dt.strftime("%Y-%m-%d %I:%M %p") if _rx_dt else _r["datetime"], _r["name"].strip(),
                    _r["email"].strip(), _rx_amt, _r["desc"].strip()]
        _rep_row = _report_by_tid.get(_tid)
        if _rep_row is None:
            if _dated and _rx_dt is not None and _r_first <= _rx_dt <= _r_last:
                _kind = "refund" if _r["txtype"].strip() == "Credit" else "charge"
                recon_other_rows.append(_rx_base + [f"Receipt for this {_kind} exists, but it is NOT in Authorize.net's "
                                                     f"report, which covers this date -- check it in the portal."])
            continue
        _action = (_rep_row.get("Action Code") or "").strip().upper()
        if _action == "VOID":
            recon_other_rows.append(_rx_base + ["Authorize.net's report marks this charge VOID (never collected) -- "
                                                 "counted as $0 on Transactions."])
            continue
        try:
            _rep_amt = float(_rep_row.get("Total Amount") or 0)
        except ValueError:
            continue
        if abs(_rep_amt - _rx_amt) > 0.005:
            recon_other_rows.append(_rx_base + [f"Amount differs: receipt ${_rx_amt:,.2f}, Authorize.net's report ${_rep_amt:,.2f}."])
    for _m in malformed_txn_rows:
        recon_other_rows.append([_m["txnid"].strip(), _m["datetime"], _m["name"].strip(), _m["email"].strip(),
                                 float(_m["amount"]), _m["desc"].strip(),
                                 "Receipt row DROPPED: its Transaction ID isn't a valid Authorize.net ID (likely "
                                 "mistyped when the receipt was captured) -- not counted anywhere."])
    recon_other_rows.sort(key=lambda r: str(r[1]))

ws = wb.create_sheet("Reconciliation")
if recon_available:
    _summary = (f"Checked {recon_report_count} transactions from Authorize.net's own report ({recon_report_range}) against the "
                f"{len(_seen_txnid)} transactions logged on the Transactions tab (all pulled from receipt emails). Declined/errored "
                f"attempts (Response Code 2/3) are excluded below -- they never get a receipt email, so they're not real gaps. ")
    if recon_rows:
        _summary += (f"{len(recon_rows)} transaction(s) below appear in Authorize.net's report but were NOT found among the parsed "
                      "receipt emails -- these are worth a manual look ( search Gmail directly for the Transaction ID / amount / name).")
    else:
        _summary += "No gaps found -- every transaction in Authorize.net's report is accounted for on the Transactions tab."
    if recon_other_rows:
        _summary += (f" {len(recon_other_rows)} other item(s) are listed underneath (added Dec 11, 2026): receipts missing "
                      "from the report, amount differences, voided charges, and receipt rows dropped for a bad Transaction ID.")
else:
    _summary = ("No Authorize.net report has been loaded yet (data/authorize_report.csv not found). Michal pulls a \"Transaction "
                "Detail\" export from the Authorize.net merchant portal every couple of weeks into a separate Google Sheet "
                "(\"Authorize transaction report\") for this cross-check; once that's refreshed and re-pulled, this tab will "
                "compare it against the receipt-email data above.")
ws["A1"] = _summary
ws["A1"].font = SUB_FONT
ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A1:G1")
ws.row_dimensions[1].height = 42

headers = ["Transaction ID", "Submit Date/Time", "Customer Name", "Email", "Amount", "Invoice Description", "Authorize.net Status / what to check"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

for i, row in enumerate(recon_rows):
    rownum = 3 + i
    body_row(ws, rownum, row, len(row), start_col=1, fills={4: ORANGE_FILL})
    ws.cell(row=rownum, column=5).number_format = CURRENCY

last_row = 2 + len(recon_rows)
if not recon_rows:
    _msg = "No gaps to show." if recon_available else "Nothing to compare yet -- see note above."
    ws.cell(row=3, column=1, value=_msg).font = SUB_FONT
    last_row = 3
if recon_other_rows:
    ws.cell(row=last_row + 2, column=1, value="Other items to check (receipt and report disagree in some other way)").font = SECTION_FONT
    for i, row in enumerate(recon_other_rows):
        rownum = last_row + 3 + i
        body_row(ws, rownum, row, len(row), start_col=1)
        ws.cell(row=rownum, column=5).number_format = CURRENCY
        ws.cell(row=rownum, column=7).alignment = Alignment(wrap_text=True, vertical="top")

ws.freeze_panes = "A3"
autofit(ws, [15, 20, 22, 26, 12, 40, 60])
ws.auto_filter.ref = f"A2:G{max(last_row, 2)}"

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("reconciliation gaps found:", len(recon_rows), "| report loaded:", recon_available)
print("reconciliation, other items to check:", len(recon_other_rows),
      ("| " + "; ".join(f"{r[0]} {r[2] or '(no name)'} ${r[4]:,.2f}: {r[6][:60]}" for r in recon_other_rows) if recon_other_rows else ""))

# =========================================================================
# SHEET: Payouts (added Sep 4, 2026, per Michal) -- cross-checks Payments Hub's own daily bank-deposit report against
# Authorize.net's settled-transaction data, catching anything that went missing on the way from card charge to bank
# account. Different from the Reconciliation tab above: Reconciliation checks "did every Authorize.net transaction
# get a receipt email logged on Transactions"; this tab checks "did every dollar Authorize.net settled actually show
# up as bank-side batch volume/deposit" -- a check from the bank's own report, not the gateway's.
#
# Source: "Payments Hub" (hello@paymentshub.com), the merchant acquirer that actually funds the org's bank account --
# Authorize.net is just the payment gateway in front of it, so these are two views of the same underlying settled
# batches, not two unrelated systems. Payments Hub emails a "Daily Credit/Debit Snapshot" each morning covering the
# PREVIOUS calendar day, to tapuach@israelscouts.org; Michal set up a Gmail filter (Sep 4, 2026) forwarding these to
# gizbartapuach@israelscouts.org, which is what this pipeline actually reads (see STEP 4d in the daily refresh
# prompt). Staged into data/payouts_*.csv each refresh, same never-edit-old-files/dedupe-by-gmail_msg_id pattern as
# store_orders_*.csv above.
#
# Matching logic (REVISED Sep 4, 2026, after testing against real overlapping data -- see below): "Total batch
# volume" for a given date is compared against the SUM of authorize_report.csv's Settlement Amount, grouped by that
# report's own Settlement Date/Time field (not Submit Date/Time). The original design ( see git/version history)
# treated this as a same-day, tight-tolerance match and flagged any day that didn't line up exactly as "Review."
# Once Michal forwarded her full inbox of Payments Hub emails back to the start of signups (Aug 10, 2026) and her
# Authorize.net report sheet's coverage (through Aug 29, 2026) actually overlapped real payout dates for the first
# time, that same-day hypothesis turned out to be too strict: only isolated, single-transaction days lined up
# exactly on their own calendar date -- as soon as a day had multiple transactions, the settlement date Authorize.net
# recorded routinely fell a day (sometimes more) off from the date Payments Hub's batch closed, so a same-day $1
# tolerance flagged 17 of 18 real overlapping days as "Review" even though nothing was actually wrong -- it's normal
# settlement lag, not missing money.
#
# What DOES hold up: tracked as a running CUMULATIVE total across the whole overlap window (Aug 10-29, 2026),
# cumulative Total Batch Volume ($93,604.12) and cumulative Authorize.net settled total ($90,930.41) stayed within
# a bounded, oscillating gap that shrank back down repeatedly rather than drifting further apart -- ending at a
# $2,673.71 gap (2.9% of volume) by the end of the window, which is fully explainable as the last couple of days'
# batch volume not having "caught up" into a recorded settlement date yet inside the report's own cutoff. That
# self-correcting, bounded-percentage pattern is the actual signal for "is anything major missing" -- not any single
# day's exact match. So this tab now shows the day-by-day settlement-date comparison as REFERENCE ONLY (no
# Matched/Review verdict per row -- that call turned out not to be reliable at daily grain), and instead tracks a
# running Cumulative Gap ($) and Cumulative Gap (%) column: if that running percentage stays in the low single
# digits and keeps returning there after temporary spikes, that's healthy; a gap that keeps climbing and never
# comes back down over an extended stretch would be the real red flag worth investigating.
#
# "Total deposit amount" (the net $ that actually hit the bank that calendar day) is shown for reference but
# deliberately NOT forced into a same-day match against our computed (batch total - fee): real data already shows
# deposits lag batch volume by an uneven number of days (Aug 30, 2026 shows $0 deposit against $5,420 in batch
# volume that same day -- nothing landed in the bank yet), so a naive same-day comparison would falsely flag every
# single day as a mismatch. "Month-to-date net deposits" ( also from the email, a running total) is the more
# reliable big-picture check for "is money actually showing up over time" -- shown alongside for that reason.
#
# Known gap in the source data: Michal forwarded every Payments Hub snapshot email she has going back to the start
# of signups, and the very first one in her inbox covers Aug 10, 2026 -- but there's no snapshot for Aug 11 or
# Aug 12, 2026 (the next one jumps to Aug 13). Every other day in the whole range has one, including other $0-volume
# days, so this looks like a real 2-day hole rather than "no email sent" -- worth Michal checking her tapuach inbox
# (including spam/trash) for those two dates.
# =========================================================================
_payout_files = sorted(glob.glob(os.path.join(DATA_DIR, "payouts_*.csv")))
payout_rows_raw = []
_seen_payout_msg_id = set()
for _po_path in _payout_files:
    with open(_po_path, newline="") as f:
        _por_rows = list(csv.DictReader(f))
    for _por in _por_rows:
        _msg_id = (_por.get("gmail_msg_id") or "").strip()
        if not _msg_id or _msg_id in _seen_payout_msg_id:
            continue
        _seen_payout_msg_id.add(_msg_id)
        payout_rows_raw.append(_por)
payout_rows_raw.sort(key=lambda r: r.get("date", ""))
payouts_available = len(payout_rows_raw) > 0

# Our own settled totals, grouped by Authorize.net's Settlement Date (date part only) -- used to check batch volume.
# Net of Authorize.net's ~2% fee (added Nov 19, 2026, per Michal -- see _settled_amount_net_of_fee above), to
# match Payments Hub's own figures, which are already fee-net.
_settled_by_date = defaultdict(float)
_settled_net_by_month = defaultdict(float)  # (year, month) of settlement -> charges less ~2% fee, less refunds
_max_settle_date = None
if recon_available:
    for _rr in _report_rows:
        _sd_raw = (_rr.get("Settlement Date/Time") or "").strip()
        if not _sd_raw:
            continue
        try:
            _sdt = _parse_authnet_dt(_sd_raw)
        except ValueError:
            continue
        _sdate = _sdt.date()
        if _max_settle_date is None or _sdate > _max_settle_date:
            _max_settle_date = _sdate
        # Dec 11, 2026, per Michal's review: back to the GROSS settled amount (charges minus refunds) for the
        # day-by-day comparison -- see the note on _batch_vol_net below. The fee-net figure is still summed per
        # settlement month, for the monthly deposits check under the table.
        _samt = _settled_amount(_rr)
        _settled_by_date[_sdate] += _samt
        _settled_net_by_month[(_sdate.year, _sdate.month)] += _settled_amount_net_of_fee(_rr)

payout_display_rows = []  # (date, deposit, batch_vol, txn_count, refunds_disp, batch_vol_net, our_total_disp, diff_disp, cum_gap, cum_gap_pct, status, mtd, notes)
_cum_batch = 0.0
_cum_settle = 0.0
_last_cum_gap = None
_last_cum_gap_pct = None
_last_cum_date = None
for _por in payout_rows_raw:
    _p_date_str = (_por.get("date") or "").strip()
    try:
        _p_date = _dt.strptime(_p_date_str, "%Y-%m-%d").date()
    except ValueError:
        _p_date = None
    try:
        _deposit = float(_por.get("total_deposit_amount") or 0)
    except ValueError:
        _deposit = 0.0
    try:
        _batch_vol = float(_por.get("total_batch_volume") or 0)
    except ValueError:
        _batch_vol = 0.0
    _txn_count = (_por.get("transactions_count") or "").strip()
    try:
        _refunds_amt = float(_por.get("refunds_amount") or 0)
    except ValueError:
        _refunds_amt = 0.0
    _refunds_count = (_por.get("refunds_count") or "0").strip()
    _refunds_disp = f"{_refunds_count} totaling ${_refunds_amt:,.2f}" if _refunds_count not in ("", "0") else ""
    try:
        _mtd = float(_por.get("mtd_net_deposits") or 0)
    except ValueError:
        _mtd = 0.0

    # Added Oct 15, 2026, per Michal ("are the payouts ... also taking into account the refunds?") -- Payments
    # Hub's own "Total Batch Volume" field is GROSS: it does not subtract that day's refunds, which the email
    # instead reports in its own separate "Refunds" field (confirmed against real data -- Oct 14, 2026 shows
    # $2,065.02 batch volume alongside $1,939.18 in refunds that same day, which is exactly the day's 4 withdrawal
    # refunds added to Transactions). Our own side of the comparison (_settled_amount/_settled_by_date, used for
    # "Our Authorize.net Total" below) is already NET -- a CREDIT (refund) row subtracts there. Comparing a gross
    # bank figure against a net Authorize.net figure would make any refund-heavy day look like a large fake
    # settlement gap, so _batch_vol_net (batch volume minus that day's reported refunds) is what actually feeds
    # the Day Difference / Cumulative Gap math below; the raw, as-reported Total Batch Volume stays in its own
    # column (C) for reference/audit, unchanged.
    # Dec 11, 2026, per Michal's review: Payments Hub's "Total Batch Volume" is compared AS REPORTED. The Oct 15
    # change subtracted the "Refunds" line from it and the Nov 19 change took ~2% off the Authorize.net side, but
    # the daily figures show neither holds for batch volume: on ordinary days it equals Authorize.net's settled
    # charges to the cent (Oct 13: $2,230.00 both; Oct 14: $2,065.02 both -- so it is BEFORE the fee), and on the
    # day refunds settle it is already reduced by them (Oct 16: -$889.65 = $1,312.50 charges - $2,202.15 refunds;
    # same on Oct 21 and Oct 26 -- so it is already NET of refunds). The "Refunds" line reports refunds issued
    # that day, which then come off the NEXT batch. Subtracting them again and netting the fee produced a
    # standing "Cumulative Gap" of about -$13,000 that wasn't real. The ~2% fee shows up in the DEPOSIT figures,
    # which is what the monthly deposits check under the table compares.
    _batch_vol_net = _batch_vol

    _in_range = _p_date is not None and recon_available and _max_settle_date is not None and _p_date <= _max_settle_date
    if _in_range:
        _our_total = _settled_by_date.get(_p_date, 0.0)
        _diff = _batch_vol_net - _our_total
        _our_total_disp = _our_total
        _diff_disp = _diff
        _cum_batch += _batch_vol_net
        _cum_settle += _our_total
        _cum_gap = _cum_batch - _cum_settle
        _cum_gap_pct = (_cum_gap / _cum_batch) if _cum_batch else 0.0
        _last_cum_gap, _last_cum_gap_pct, _last_cum_date = _cum_gap, _cum_gap_pct, _p_date
        _status = "Reference -- see Cumulative Gap"
    elif not recon_available:
        _our_total_disp = None
        _diff_disp = None
        _cum_gap = None
        _cum_gap_pct = None
        _status = "Pending -- no Authorize.net report loaded yet"
    else:
        _our_total_disp = None
        _diff_disp = None
        _cum_gap = None
        _cum_gap_pct = None
        _status = (f"Pending -- Authorize.net report only covers through {_max_settle_date:%b %d, %Y}" if _max_settle_date
                    else "Pending -- no Authorize.net report loaded yet")

    _notes_parts = []
    for _label, _key in (("disputes", "disputes_count"), ("new dispute inquiries", "new_disputes_inquiries"),
                           ("chargebacks", "new_disputes_chargebacks"), ("ACH rejections", "ach_rejections_count")):
        try:
            _n = int(float(_por.get(_key) or 0))
        except ValueError:
            _n = 0
        if _n:
            _notes_parts.append(f"{_n} {_label}")
    _notes = "; ".join(_notes_parts)

    payout_display_rows.append([
        _p_date.strftime("%Y-%m-%d") if _p_date else _p_date_str,
        _deposit, _batch_vol, _txn_count, _refunds_disp, (_refunds_amt or None), _our_total_disp, _diff_disp, _cum_gap, _cum_gap_pct, _status, _mtd, _notes,
    ])

ws = wb.create_sheet("Payouts")
if payouts_available:
    _in_range_n = sum(1 for r in payout_display_rows if r[10] == "Reference -- see Cumulative Gap")
    _pending_n = len(payout_display_rows) - _in_range_n
    if _last_cum_gap_pct is not None:
        _health = ("small and healthy" if abs(_last_cum_gap_pct) < 0.10 else
                    "worth keeping an eye on" if abs(_last_cum_gap_pct) < 0.20 else
                    "large enough to look into")
        _in_range_dates = sorted(_dt.strptime(r[0], "%Y-%m-%d").date() for r in payout_display_rows
                                 if r[10] == "Reference -- see Cumulative Gap")
        _missing_days = []
        if _in_range_dates:
            from datetime import timedelta as _td_po
            _d_po = _in_range_dates[0]
            _have_po = set(_in_range_dates)
            while _d_po <= _in_range_dates[-1]:
                if _d_po not in _have_po and abs(_settled_by_date.get(_d_po, 0.0)) > 0.005:
                    _missing_days.append(_d_po)
                _d_po += _td_po(days=1)
        _missing_settled = sum(_settled_by_date.get(_d, 0.0) for _d in _missing_days)
        _missing_sentence = (
            f" {len(_missing_days)} day(s) in that span have Authorize.net settlements but no Payments Hub snapshot "
            f"({', '.join(f'{_d:%b %d}' for _d in _missing_days)}); Authorize.net settled ${_missing_settled:,.2f} on those days, "
            f"with those days set aside the difference is ${_last_cum_gap + _missing_settled:+,.2f}."
            if _missing_days else "")
        _cum_sentence = (f"As of {_last_cum_date:%b %d, %Y} (the most recent date both sources cover), the running Cumulative Gap "
                          f"is ${_last_cum_gap:,.2f} ({_last_cum_gap_pct*100:.1f}% of cumulative batch volume) -- "
                          f"{_health}.{_missing_sentence} Day-by-day, the settlement date Authorize.net records for a transaction routinely lands a day "
                          "or more off from the date Payments Hub's batch closed, so per-day differences (columns G/H) are shown for "
                          "reference only, not as a pass/fail -- the Cumulative Gap columns are the more reliable \"is anything major "
                          "missing\" check, since a gap that stays small and keeps shrinking back down is just normal settlement lag, "
                          "not missing money.")
    else:
        _cum_sentence = ""
    _summary = (f"{len(payout_display_rows)} daily payout snapshot(s) from Payments Hub (the bank-side processor) -- {_in_range_n} "
                f"within Authorize.net's report coverage, {_pending_n} still \"Pending\" until that report catches up. {_cum_sentence} "
                "Changed Dec 11, 2026, per Michal's review: \"Total Batch Volume\" (column C) is now compared as Payments Hub "
                "reports it, against Authorize.net's settled charges minus refunds (column G). The daily figures show batch "
                "volume is already net of refunds (Oct 16: -$889.65 = $1,312.50 charges - $2,202.15 refunds) and is before the "
                "~2% fee (Oct 13 and 14 match Authorize.net's charges to the cent), so the earlier adjustments -- subtracting "
                "the \"Refunds\" line again (Oct 15) and taking ~2% off the Authorize.net side (Nov 19) -- created a gap that "
                "wasn't real. Column F now just shows the refund amount Payments Hub reported that day (it comes off the next "
                "batch). The ~2% fee is taken out of the DEPOSITS, so the \"Monthly deposits check\" under the table compares "
                "each month's Month-to-Date Net Deposits with 98% of that month's settled charges less refunds -- that is the "
                "check that shows whether the money reached the bank.")
else:
    _summary = ("No payout data loaded yet ( no data/payouts_*.csv files found). Michal forwards Payments Hub's daily bank-deposit "
                "snapshot emails to gizbartapuach@israelscouts.org; once the daily refresh has pulled at least one, this tab will "
                "populate.")
ws["A1"] = _summary
ws["A1"].font = SUB_FONT
ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A1:M1")
ws.row_dimensions[1].height = 84

headers = ["Date", "Total Deposit Amount", "Total Batch Volume (as reported: net of refunds, before fee)", "Transactions", "Refunds",
           "Refunds reported that day ($)", "Our Authorize.net Total (charges minus refunds, by Settlement Date)",
           "Day Difference (Batch Volume - Ours)",
           "Cumulative Gap ($)", "Cumulative Gap (%)", "Status", "Month-to-Date Net Deposits", "Notes"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

for i, row in enumerate(payout_display_rows):
    rownum = 3 + i
    _status_fill = GREY_FILL
    vals = (row[:6]
            + [row[6] if row[6] is not None else "--", row[7] if row[7] is not None else "--",
               row[8] if row[8] is not None else "--", row[9] if row[9] is not None else "--"]
            + row[10:])
    body_row(ws, rownum, vals, len(vals), start_col=1, fills={10: _status_fill})
    for col in (2, 3, 6, 7, 8, 9, 10, 12):
        c = ws.cell(row=rownum, column=col)
        if isinstance(c.value, (int, float)):
            c.number_format = '0.0%' if col == 10 else CURRENCY

last_row = 2 + len(payout_display_rows)
if payout_display_rows:
    ws.cell(row=last_row + 2, column=1, value="Total").font = BOLD_FONT
    for col in (2, 3, 6):
        col_letter = get_column_letter(col)
        tot_cell = ws.cell(row=last_row + 2, column=col, value=f"=SUM({col_letter}3:{col_letter}{last_row})")
        tot_cell.font = BOLD_FONT
        tot_cell.number_format = CURRENCY
else:
    ws.cell(row=3, column=1, value="Nothing to show yet -- see note above.").font = SUB_FONT
    last_row = 3

# Monthly deposits check -- added Dec 11, 2026, per Michal's review. Payments Hub's own Month-to-Date Net Deposits at
# the last snapshot of each month, against Authorize.net's settled charges less the ~2% fee, less refunds, for
# settlements dated in that month. Only months the Authorize.net report fully covers are listed. This is the
# comparison that says whether the money reached the bank; it doesn't depend on every daily snapshot being present.
payout_month_check = []  # (month label, PH month-end MTD deposits, our fee-net settled, difference, snapshot date)
if payout_display_rows and recon_available and _max_settle_date is not None:
    import calendar as _cal_po
    _mtd_by_month = {}
    for _por in payout_rows_raw:  # date-sorted, so the last snapshot in each month wins
        try:
            _pd_po = _dt.strptime((_por.get("date") or "").strip(), "%Y-%m-%d").date()
            _mtd_by_month[(_pd_po.year, _pd_po.month)] = (float(_por.get("mtd_net_deposits") or 0), _pd_po)
        except ValueError:
            continue
    for (_y, _m), (_mtd_val, _snap_date) in sorted(_mtd_by_month.items()):
        _month_end = _dt(_y, _m, _cal_po.monthrange(_y, _m)[1]).date()
        if _max_settle_date < _month_end:
            continue  # the Authorize.net report doesn't cover this whole month yet
        _ours_net = _settled_net_by_month.get((_y, _m), 0.0)
        payout_month_check.append((f"{_cal_po.month_abbr[_m]} {_y}", _mtd_val, _ours_net, _mtd_val - _ours_net, _snap_date))
if payout_month_check:
    _mc_top = last_row + 5
    ws.cell(row=_mc_top, column=1, value="Monthly deposits check").font = SECTION_FONT
    for _ci, _h in enumerate(["Month", "Payments Hub month-to-date net deposits (last snapshot)",
                              "Authorize.net: settled charges less ~2% fee, less refunds", "Difference", "Last snapshot"]):
        ws.cell(row=_mc_top + 1, column=1 + _ci, value=_h)
    style_header(ws, _mc_top + 1, 5, start_col=1)
    for _ri, (_lbl, _a, _b, _c, _sd_po) in enumerate(payout_month_check):
        body_row(ws, _mc_top + 2 + _ri, [_lbl, _a, _b, _c, _sd_po.strftime("%Y-%m-%d")], 5, start_col=1)
        for _col in (2, 3, 4):
            ws.cell(row=_mc_top + 2 + _ri, column=_col).number_format = CURRENCY
    _mc_tot = _mc_top + 2 + len(payout_month_check)
    body_row(ws, _mc_tot, ["Total", sum(x[1] for x in payout_month_check), sum(x[2] for x in payout_month_check),
                           sum(x[3] for x in payout_month_check), None], 5, start_col=1)
    for _col in (1, 2, 3, 4):
        ws.cell(row=_mc_tot, column=_col).font = BOLD_FONT
        if _col > 1:
            ws.cell(row=_mc_tot, column=_col).number_format = CURRENCY
ws.freeze_panes = "A3"
autofit(ws, [12, 16, 16, 12, 16, 18, 26, 20, 16, 14, 26, 18, 30])
ws.auto_filter.ref = f"A2:M{max(last_row, 2)}"

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("payout rows loaded:", len(payout_display_rows), "| in Authorize.net coverage:",
      sum(1 for r in payout_display_rows if r[10] == "Reference -- see Cumulative Gap"),
      "| final cumulative gap:", f"{_last_cum_gap:,.2f} ({_last_cum_gap_pct*100:.1f}%)" if _last_cum_gap is not None else "n/a")
if payout_month_check:
    print("monthly deposits check (Payments Hub deposits vs Authorize.net net of fee and refunds):",
          "; ".join(f"{m}: {a:,.2f} vs {b:,.2f} ({c:+,.2f})" for m, a, b, c, _ in payout_month_check),
          f"| total difference {sum(x[3] for x in payout_month_check):+,.2f}")

# =========================================================================
# SHEET: Payout by Event (added Sep 11, 2026, per Michal) -- estimates how much of the ACTUAL bank-side payout
# (from the Payouts tab / Payments Hub) is attributable to each event (Annual Membership, Opening Seminar,
# Tapuach Store), as a CUMULATIVE running total by calendar month starting August 2026 (September's figures
# include both September and August, and so on). Michal asked for this to see, month over month, roughly how
# much of what's actually landed in the bank so far can be attributed to each event. Designed to be delivered by
# a new monthly scheduled task that fires the 2nd of each month covering the previous month.
#
# IMPORTANT SCOPE NOTE: this can only be based on Authorize.net-settled activity (card payments that flow
# Authorize.net -> Payments Hub -> bank), because that's the only data with both (a) a bank-side payout record
# and (b) a per-transaction event label -- the Invoice Description field on data/authorize_report.csv, per
# Michal's reminder (Sep 11, 2026), classified with the same ANNUAL/SEMINAR/STORE substring match used
# elsewhere in this script. Venmo-paid signups/orders never touch Payments Hub at all -- there's no bank payout
# record to allocate for them -- so Venmo-sourced revenue is NOT represented here, even though it appears on the
# Signups/Donations/Store Purchases tabs. See the note cell below and Read Me.
#
# Methodology: for each calendar month end (Aug 2026 onward), compute CUMULATIVE (since Aug 1, 2026) totals:
#   1. Cumulative settled $ per event, from authorize_report.csv's Settlement Amount, grouped by the event
#      classification of Invoice Description, restricted to Settlement Date/Time falling in or before that month.
#   2. Cumulative actual bank payout (Total Batch Volume from data/payouts_*.csv), restricted the same way the
#      Payouts tab restricts its comparison (payout date <= the Authorize.net report's own latest settlement
#      coverage date), so this never compares bank data against a period the gateway report hasn't caught up to.
#   3. An allocation ratio = cumulative batch volume / cumulative settled $ (this is the same kind of gap the
#      Payouts tab already tracks as "Cumulative Gap" -- processing fees, timing lag, etc.). Each event's
#      ESTIMATED payout = that event's cumulative settled $ x this ratio. This is an estimate, not an exact
#      reconciliation -- Payments Hub's own report has no per-event breakdown, only daily aggregate batch/deposit
#      totals, so this is the best available approximation of real bank dollars per event.
# =========================================================================
_EVENT_DISPLAY_PBE = {ANNUAL: "Annual Membership", SEMINAR: "Opening Seminar", YOM_TZOFE: "Yom Tzofe", TET_CAMP: "Tet Camp", WINTER_CAMP: "Winter Camp", SHACHBAG_CAMP: "Shachbag Camp", MIDYEAR_SEMINAR: "Mid-Year Seminar", STORE: "Tapuach Store"}
_EVENT_ORDER_PBE = [ANNUAL, SEMINAR, YOM_TZOFE, TET_CAMP, WINTER_CAMP, SHACHBAG_CAMP, MIDYEAR_SEMINAR, STORE]
_PBE_SCOPE_START = _dt(2026, 8, 1).date()

def _classify_desc_pbe(desc):
    d = (desc or "")
    if ANNUAL in d or "yearly registration" in d.lower():
        return ANNUAL
    if SEMINAR in d:
        return SEMINAR
    if YOM_TZOFE in d:
        return YOM_TZOFE
    if TET_CAMP in d:
        return TET_CAMP
    if WINTER_CAMP in d:
        return WINTER_CAMP
    if SHACHBAG_CAMP in d:
        return SHACHBAG_CAMP
    if MIDYEAR_SEMINAR in d:
        return MIDYEAR_SEMINAR
    return STORE

# Settled $ per (event, settlement-month) from the Authorize.net report, Aug 2026 onward. Net of Authorize.net's
# ~2% fee (added Nov 19, 2026, per Michal -- see _settled_amount_net_of_fee above), to match Payments Hub's own
# batch/payout figures, which are already fee-net -- this is what actually lands in the bank, not the gross
# settled amount.
_settled_by_event_month = defaultdict(float)  # (event, (year, month)) -> $
# Settled Donation Add-on $ per month (ADDED Nov 19, 2026, per Michal) -- a SUBSET of the per-event totals above
# (a donation folded into a signup payment is still counted under that event's own Cumulative Settled column), not
# extra money. Matched by Transaction ID against donations_map (populated earlier, in the Transactions section),
# restricted to the same settlement-date scope as everything else on this tab, so only donations that have
# actually settled show up here -- same reasoning as the rest of this sheet's scope note. Also netted of the ~2%
# fee, same as the settled totals above, so it stays a true subset of them.
_donations_settled_by_month = defaultdict(float)  # (year, month) -> $
# Settled chaperone costs / background checks per month (added Dec 11, 2026, per Michal) -- same idea as the
# donations subset: already inside the camp's own Settled column (see CHAPERONE_PAYMENTS), shown separately too.
_chaperone_settled_by_month = defaultdict(float)  # (year, month) -> $
_pbe_months = set()
if recon_available:
    for _rr in _report_rows:
        _sd_raw = (_rr.get("Settlement Date/Time") or "").strip()
        if not _sd_raw:
            continue
        try:
            _sdt = _parse_authnet_dt(_sd_raw)
        except ValueError:
            continue
        _sdate = _sdt.date()
        if _sdate < _PBE_SCOPE_START:
            continue
        _samt = _settled_amount_net_of_fee(_rr)
        _event = _classify_desc_pbe(_rr.get("Invoice Description", ""))
        _month_key = (_sdate.year, _sdate.month)
        _tid_pbe = (_rr.get("Transaction ID") or "").strip()
        if _tid_pbe in CHAPERONE_PAYMENTS:
            _event = CHAPERONE_PAYMENTS[_tid_pbe]
            _chaperone_settled_by_month[_month_key] += _samt
        _settled_by_event_month[(_event, _month_key)] += _samt
        _pbe_months.add(_month_key)
        _donation_amt_pbe = donations_map.get(_tid_pbe)
        if _donation_amt_pbe:
            _donations_settled_by_month[_month_key] += _donation_amt_pbe * (1 - AUTHNET_FEE_RATE)

# Actual bank batch volume per payout-date-month, Aug 2026 onward, restricted to dates within Authorize.net's own
# report coverage (same restriction the Payouts tab uses -- payout date <= _max_settle_date) so we don't compare
# against days the gateway report hasn't caught up to yet. Net of that day's refunds (added Oct 15, 2026, per
# Michal -- same fix as the Payouts tab above): Payments Hub's "Total Batch Volume" is gross, reporting refunds
# separately in its own "Refunds" field, while the settled $ this gets compared against (_settled_by_event_month,
# via _settled_amount) is already net of credits -- so this subtracts refunds_amount here too, for the same
# apples-to-apples reason, before it ever reaches the allocation-ratio math below.
_batch_by_month = defaultdict(float)
for _por in payout_rows_raw:
    _p_date_str = (_por.get("date") or "").strip()
    try:
        _p_date = _dt.strptime(_p_date_str, "%Y-%m-%d").date()
    except ValueError:
        continue
    if _p_date < _PBE_SCOPE_START:
        continue
    if not (recon_available and _max_settle_date is not None and _p_date <= _max_settle_date):
        continue
    # Dec 11, 2026, per Michal's review: the "actual bank payout" for a month is now Payments Hub's own
    # Month-to-Date Net Deposits at that month's latest covered snapshot -- the money that actually reached the
    # bank, already after the ~2% fee and refunds -- instead of batch volume minus the "Refunds" line (batch
    # volume is before the fee and already net of refunds; see the Payouts tab). It is the like-for-like match
    # for the fee-net "Cumulative Settled" figures this tab compares it with, and it doesn't lose a day when a
    # daily snapshot email is missing. payout_rows_raw is date-sorted, so each month's last snapshot wins.
    try:
        _mtd_pbe = float(_por.get("mtd_net_deposits") or 0)
    except ValueError:
        continue
    _month_key = (_p_date.year, _p_date.month)
    _batch_by_month[_month_key] = _mtd_pbe
    _pbe_months.add(_month_key)

_pbe_sorted_months = sorted(_pbe_months)

pbe_rows = []  # one row per month: cumulative figures as of that month's end (or latest data available)
_cum_settled_by_event_pbe = defaultdict(float)
_cum_batch_pbe = 0.0
_cum_donations_pbe = 0.0
_cum_chaperone_pbe = 0.0
for _mk in _pbe_sorted_months:
    for _event in _EVENT_ORDER_PBE:
        _cum_settled_by_event_pbe[_event] += _settled_by_event_month.get((_event, _mk), 0.0)
    _cum_batch_pbe += _batch_by_month.get(_mk, 0.0)
    _cum_donations_pbe += _donations_settled_by_month.get(_mk, 0.0)
    _cum_chaperone_pbe += _chaperone_settled_by_month.get(_mk, 0.0)
    _cum_settled_total_pbe = sum(_cum_settled_by_event_pbe.values())
    _ratio_pbe = (_cum_batch_pbe / _cum_settled_total_pbe) if _cum_settled_total_pbe else None
    _est_pbe = {}
    for _event in _EVENT_ORDER_PBE:
        _est_pbe[_event] = (_cum_settled_by_event_pbe[_event] * _ratio_pbe) if _ratio_pbe is not None else None
    _month_label = _dt(_mk[0], _mk[1], 1).strftime("%B %Y")
    pbe_rows.append((_month_label, dict(_cum_settled_by_event_pbe), _cum_settled_total_pbe, _cum_batch_pbe,
                      _ratio_pbe, _est_pbe, _cum_donations_pbe, _cum_chaperone_pbe))

ws = wb.create_sheet("Payout by Event")
_pbe_summary = (
    "Estimates how much of the ACTUAL bank-side payout (see Payouts tab, sourced from Payments Hub) is "
    "attributable to each event, as a CUMULATIVE running total by calendar month since August 2026 (September's "
    "figures include both September and August, and so on -- each row is cumulative-to-date, not an isolated "
    "single month). SCOPE: based only on Authorize.net-settled card payments, classified by the event named in "
    "each transaction's Invoice Description (same classification used on the Transactions tab). Venmo-paid "
    "signups/orders never flow through Payments Hub, so they have no bank payout record to allocate and are NOT "
    "included here -- see the Signups/Donations/Store Purchases tabs for the full picture including Venmo. Each "
    "event's estimated payout = that event's cumulative settled $ x ((cumulative actual bank batch volume / "
    "cumulative settled $ across all events). This is an approximation, not an exact figure, since Payments "
    "Hub's own daily report has no per-event breakdown. Changed Dec 11, 2026, per Michal's review: the \"Cumulative "
    "Actual Bank Payout\" figure below is now Payments Hub's Month-to-Date Net Deposits (each month's latest covered "
    "snapshot, added up) -- the money that actually reached the bank, after the ~2% fee and refunds -- instead of "
    "daily batch volume minus the \"Refunds\" line, which counted refunds twice (see the Payouts tab). Added Nov 19, 2026, per Michal: \"Cumulative Donations\" is the running total of settled "
    "Donation Add-ons (see Donations tab) -- a SUBSET already counted inside the per-event Settled columns above, "
    "shown separately just so the donation total is visible at a glance without cross-referencing the Donations "
    "tab. Also added Nov 19, 2026, per Michal: Payments Hub's own batch/payout figures already have Authorize.net's "
    "~2% processing fee taken out -- that's the real money that lands in the bank -- so every \"Cumulative Settled\" "
    "and \"Cumulative Donations\" figure here (and the Allocation Ratio / Est. Payout figures built from them) now "
    "nets that same ~2% out too (none on refunds, same carve-out as the Transactions tab's own fee column), instead "
    "of comparing fee-net bank figures against gross Authorize.net ones."
)
ws["A1"] = _pbe_summary
ws["A1"].font = SUB_FONT
ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A1:S1")
ws.row_dimensions[1].height = 110

headers = ["Month", "Cumulative Settled -- Annual Membership", "Cumulative Settled -- Opening Seminar",
           "Cumulative Settled -- Yom Tzofe", "Cumulative Settled -- Tet Camp", "Cumulative Settled -- Winter Camp",
           "Cumulative Settled -- Shachbag Camp", "Cumulative Settled -- Mid-Year Seminar",
           "Cumulative Settled -- Tapuach Store",
           "Cumulative Settled -- Total (Authorize.net, net of refunds & ~2% fee)",
           "Cumulative Donations (subset of Settled totals above -- added Nov 19, 2026, per Michal)",
           "Cumulative Actual Bank Payout (Payments Hub month-to-date net deposits)", "Allocation Ratio (Payout / Settled)",
           "Est. Payout -- Annual Membership", "Est. Payout -- Opening Seminar", "Est. Payout -- Yom Tzofe",
           "Est. Payout -- Tet Camp", "Est. Payout -- Winter Camp", "Est. Payout -- Shachbag Camp",
           "Est. Payout -- Mid-Year Seminar", "Est. Payout -- Tapuach Store",
           "Cumulative Chaperone costs / background checks (subset of the camp columns -- added Dec 11, 2026, per Michal)"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

for i, (_month_label, _cum_settled, _cum_settled_total, _cum_batch_val, _ratio, _est, _cum_donations, _cum_chaperone) in enumerate(pbe_rows):
    rownum = 3 + i
    vals = [
        _month_label,
        _cum_settled[ANNUAL], _cum_settled[SEMINAR], _cum_settled[YOM_TZOFE], _cum_settled[TET_CAMP], _cum_settled[WINTER_CAMP],
        _cum_settled[SHACHBAG_CAMP], _cum_settled[MIDYEAR_SEMINAR], _cum_settled[STORE], _cum_settled_total,
        _cum_donations,
        _cum_batch_val,
        _ratio if _ratio is not None else "--",
        _est[ANNUAL] if _est[ANNUAL] is not None else "--",
        _est[SEMINAR] if _est[SEMINAR] is not None else "--",
        _est[YOM_TZOFE] if _est[YOM_TZOFE] is not None else "--",
        _est[TET_CAMP] if _est[TET_CAMP] is not None else "--",
        _est[WINTER_CAMP] if _est[WINTER_CAMP] is not None else "--",
        _est[SHACHBAG_CAMP] if _est[SHACHBAG_CAMP] is not None else "--",
        _est[MIDYEAR_SEMINAR] if _est[MIDYEAR_SEMINAR] is not None else "--",
        _est[STORE] if _est[STORE] is not None else "--",
        _cum_chaperone,
    ]
    body_row(ws, rownum, vals, len(vals), start_col=1)
    # Columns moved right on Dec 17, 2026 when Mid-Year Seminar was added (one Settled and one Est. Payout column).
    for col in (2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14, 15, 16, 17, 18, 19, 20, 21, 22):
        c = ws.cell(row=rownum, column=col)
        if isinstance(c.value, (int, float)):
            c.number_format = CURRENCY
    _rc = ws.cell(row=rownum, column=13)
    if isinstance(_rc.value, (int, float)):
        _rc.number_format = '0.0%'

last_row = 2 + len(pbe_rows)
if not pbe_rows:
    ws.cell(row=3, column=1,
             value="Nothing to show yet -- needs both authorize_report.csv and payouts_*.csv data from August 2026 onward.").font = SUB_FONT
    last_row = 3

ws.freeze_panes = "A3"
ws.auto_filter.ref = f"A2:V{max(last_row, 2)}"

# --- Month-over-month breakdown (added Sep 11, 2026, per Michal) --------------------------------------------
# Same underlying event classification/scope as the cumulative table above, but TRANSPOSED (one column per
# calendar month instead of one row) and showing each month's OWN isolated activity -- NOT a cumulative running
# total -- so it's the natural at-a-glance complement to the cumulative table: read across a row here to see
# month-to-month swings for one event/metric, instead of reading down a column above to see the running total.
mom_col_count = 2 + len(_pbe_sorted_months)  # Metric + Total + one column per month
if pbe_rows:
    mom_title_row = last_row + 2
    mom_header_row = mom_title_row + 1
    ws.cell(row=mom_title_row, column=1,
            value="Month-over-month breakdown -- each month column below is that month's OWN activity in isolation, not cumulative-to-date. Total sums all months shown.").font = SUB_FONT
    ws.merge_cells(start_row=mom_title_row, start_column=1, end_row=mom_title_row, end_column=mom_col_count)

    mom_headers = ["Metric", "Total"] + [_row[0] for _row in pbe_rows]
    for i, h in enumerate(mom_headers):
        ws.cell(row=mom_header_row, column=1 + i, value=h)
    style_header(ws, mom_header_row, len(mom_headers), start_col=1)

    mom_row_defs = [
        ("Annual Membership", lambda _mk: _settled_by_event_month.get((ANNUAL, _mk), 0.0)),
        ("Opening Seminar", lambda _mk: _settled_by_event_month.get((SEMINAR, _mk), 0.0)),
        ("Yom Tzofe", lambda _mk: _settled_by_event_month.get((YOM_TZOFE, _mk), 0.0)),
        ("Tet Camp", lambda _mk: _settled_by_event_month.get((TET_CAMP, _mk), 0.0)),
        ("Winter Camp", lambda _mk: _settled_by_event_month.get((WINTER_CAMP, _mk), 0.0)),
        ("Shachbag Camp", lambda _mk: _settled_by_event_month.get((SHACHBAG_CAMP, _mk), 0.0)),
        ("Mid-Year Seminar", lambda _mk: _settled_by_event_month.get((MIDYEAR_SEMINAR, _mk), 0.0)),
        ("Tapuach Store", lambda _mk: _settled_by_event_month.get((STORE, _mk), 0.0)),
        ("Total Settled", lambda _mk: sum(_settled_by_event_month.get((_e, _mk), 0.0) for _e in _EVENT_ORDER_PBE)),
        ("Donations (subset of Total Settled above -- added Nov 19, 2026, per Michal)",
         lambda _mk: _donations_settled_by_month.get(_mk, 0.0)),
        ("Chaperone costs / background checks (subset of the camp rows above -- added Dec 11, 2026, per Michal)",
         lambda _mk: _chaperone_settled_by_month.get(_mk, 0.0)),
        ("Total Actual Bank Payout", lambda _mk: _batch_by_month.get(_mk, 0.0)),
    ]
    for j, (_label, _fn) in enumerate(mom_row_defs):
        rownum = mom_header_row + 1 + j
        _month_vals = [_fn(_mk) for _mk in _pbe_sorted_months]
        vals = [_label, sum(_month_vals)] + _month_vals
        body_row(ws, rownum, vals, len(vals), start_col=1)
        for col in range(2, 1 + mom_col_count):
            c = ws.cell(row=rownum, column=col)
            if isinstance(c.value, (int, float)):
                c.number_format = CURRENCY
        ws.cell(row=rownum, column=2).font = Font(bold=True)
    mom_last_row = mom_header_row + len(mom_row_defs)
else:
    mom_last_row = last_row

autofit(ws, [26, 16] + [20] * max(len(_pbe_sorted_months), 20))

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("payout-by-event months:", len(pbe_rows), "| month-over-month table rows:", (mom_last_row - (last_row + 3)) if pbe_rows else 0)

# =========================================================================
# SHEET: Venmo (Aug 31, 2026, per Michal) -- every Venmo transaction on the org's account since Aug 1, 2026, both
# signup-related AND general org activity, since Venmo is also used day-to-day for unrelated sending/receiving
# (lunch runs, reimbursements, Instacart, gift collections, etc.) -- Michal wanted all of it visible here, not just
# signups. Pulled from Gmail into data/venmo_activity_<daterange>.csv files each refresh -- same accumulating,
# never-edit-an-existing-file staging pattern as the thread_*.csv files for Authorize.net receipts (glob-matched
# and merged below, deduped on exact-row match as a safety net in case a re-run's date range overlaps a prior
# one) -- built outside this script, this just parses whatever's been staged. Treated as optional, like
# authorize_report.csv, since there may be nothing new to pull on a given day.
# Columns: Payee/Payer Name (the other party on the transaction), Comment (the payer's own note if they left one,
# otherwise the merchant/event description Venmo shows), Direction (Incoming/Outgoing), and a signed Amount
# (positive = money in, negative = money out) -- exactly as Michal asked for.
# Signup payments made via Venmo are matched separately (by participant name, from the "Venmo signups for
# tracker" sheet) and already appear on the Transactions tab; this tab is the full raw ledger for reference and
# doesn't feed into Signups/Dashboard math at all, since most of it isn't signup-related.
# =========================================================================
_venmo_activity_files = sorted(glob.glob(os.path.join(DATA_DIR, "venmo_activity*.csv")))
venmo_activity_rows = []
venmo_activity_available = len(_venmo_activity_files) > 0
_seen_venmo_activity_rows = set()
for _va_path in _venmo_activity_files:
    with open(_va_path, newline="") as f:
        _va_rows = list(csv.DictReader(f))
    for _var in _va_rows:
        _va_date = (_var.get("date") or "").strip()
        _va_dir = (_var.get("direction") or "").strip().lower()
        _va_who = (_var.get("counterparty") or "").strip()
        _va_comment = (_var.get("comment") or "").strip()
        try:
            _va_amt = float(_var.get("amount") or 0)
        except ValueError:
            continue
        _dedupe_key = (_va_date, _va_dir, _va_who, _va_comment, _va_amt)
        if _dedupe_key in _seen_venmo_activity_rows:
            continue
        _seen_venmo_activity_rows.add(_dedupe_key)
        _signed = _va_amt if _va_dir == "in" else -_va_amt
        venmo_activity_rows.append([_va_date, _va_who, _va_comment, "Incoming" if _va_dir == "in" else "Outgoing", _signed])
venmo_activity_rows.sort(key=lambda r: r[0])

ws = wb.create_sheet("Venmo")
if venmo_activity_available and venmo_activity_rows:
    _v_summary = (f"Every Venmo transaction on the org's account since Aug 1, 2026 ({len(venmo_activity_rows)} total) -- general "
                  "org activity as well as signups, since Venmo is also used for day-to-day sending/receiving. Signup payments "
                  "made via Venmo are matched by participant name (from Michal's \"Venmo signups for tracker\" sheet) and already "
                  "appear on the Transactions tab; this tab is the full raw ledger for reference and isn't otherwise reconciled.")
elif venmo_activity_available:
    _v_summary = "No Venmo transactions found since Aug 1, 2026."
else:
    _v_summary = ("Venmo activity hasn't been pulled yet (no data/venmo_activity*.csv files found) -- once Gmail is checked for "
                  "Venmo transaction emails, this tab will list them here.")
ws["A1"] = _v_summary
ws["A1"].font = SUB_FONT
ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A1:E1")
ws.row_dimensions[1].height = 40

headers = ["Date", "Payee / Payer Name", "Comment", "Direction", "Amount"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

for i, row in enumerate(venmo_activity_rows):
    rownum = 3 + i
    body_row(ws, rownum, row, len(row), start_col=1)
    amt_cell = ws.cell(row=rownum, column=5)
    amt_cell.number_format = CURRENCY
    amt_cell.fill = GREEN_FILL if row[4] >= 0 else RED_FILL

last_row = 2 + len(venmo_activity_rows)
if not venmo_activity_rows:
    ws.cell(row=3, column=1, value="Nothing to show yet -- see note above.").font = SUB_FONT
    last_row = 3

ws.freeze_panes = "A3"
autofit(ws, [12, 26, 40, 12, 14])
ws.auto_filter.ref = f"A2:E{max(last_row, 2)}"

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("venmo activity rows written:", len(venmo_activity_rows), "| available:", venmo_activity_available)

# =========================================================================
# SHEET 5: Signups (rollup)
# =========================================================================
# Early Bird sibling-discount tiers for Annual Membership (per Michal, Aug 21, 2026): price is per FAMILY,
# stacked by how many kids are registering, not a flat per-kid price. All transactions logged so far are
# Early Bird (before the Sep 25, 2026 switch to Regular pricing).
SIBLING_TIERS_EARLYBIRD = [740, 710, 680, 650]  # 1st, 2nd, 3rd, 4th kid
# Added Dec 11, 2026, per Michal's review: Regular pricing (Price Reference tab: $790/$760/$730 from Sep 25,
# 2026) was never applied -- every family was priced Early Bird, so 15 families who joined after the switch
# showed $50 "overpaid" and others mid-plan showed a balance $50-$100 too low. The Annual Roster carries no
# registration date, so the tier is decided by the family's first Annual charge: Sep 26, 2026 or later is
# Regular. (A Sep 24 Early Bird signup on an installment plan has its first charge the morning of Sep 25;
# the first $790 charges appear on Sep 26 -- checked against every Annual family in the data on Dec 11, 2026.)
# No 4th-kid Regular price is listed, so a 4-kid Regular family is left for Michal to confirm.
SIBLING_TIERS_REGULAR = [790, 760, 730]
REGULAR_PRICING_FIRST_CHARGE = "2026-09-26"
# Added Dec 11, 2026, per Michal: late joiners pay a prorated rate -- $580/$550/$520 "in December", then
# $380/$350/$320 from March 1. Same rule as Regular: the tier is decided by the family's first Annual charge.
# Confirmed by Michal the same day: the first prorated rate runs Dec 1, 2026 through the last day of February
# (the first prorated charge in the data is Dec 11 -- 8 x $128.75 = $1,030 = $580+$550 less a $100 scholarship). No 4th-kid price
# was given for either prorated tier, so a 4-kid family there is left for Michal to confirm.
SIBLING_TIERS_PRORATED_DEC = [580, 550, 520]
PRORATED_DEC_FIRST_CHARGE = "2026-12-01"
SIBLING_TIERS_PRORATED_MAR = [380, 350, 320]
PRORATED_MAR_FIRST_CHARGE = "2027-03-01"
_first_annual_charge = {}  # any family email -> date of the family's earliest Annual charge
for _tr in tx_rows:
    if _tr[2] == ANNUAL and _tr[3] > 0:
        for _e in _family_emails_of(resolved_email.get(_tr[8], _tr[5])) | {(_tr[5] or "").lower()}:
            if _e and (_e not in _first_annual_charge or _tr[0] < _first_annual_charge[_e]):
                _first_annual_charge[_e] = _tr[0]

def _annual_tiers(email):
    _first = _first_annual_charge.get((email or "").lower())
    if _first and _first >= PRORATED_MAR_FIRST_CHARGE:
        return SIBLING_TIERS_PRORATED_MAR, "Prorated (from Mar 1)"
    if _first and _first >= PRORATED_DEC_FIRST_CHARGE:
        return SIBLING_TIERS_PRORATED_DEC, "Prorated (from Dec 1)"
    if _first and _first >= REGULAR_PRICING_FIRST_CHARGE:
        return SIBLING_TIERS_REGULAR, "Regular"
    return SIBLING_TIERS_EARLYBIRD, "Early Bird"

def annual_family_total(email):
    """Sum of sibling-discount tiers for however many roster kids match this payer's email."""
    n = len(dedupe(email_to_kids.get(email.lower(), [])))
    _tiers, _ = _annual_tiers(email)
    if n == 0 or n > len(_tiers):
        return None
    return sum(_tiers[:n])

def sibling_note(email, paid_note_suffix=""):
    n = len(dedupe(email_to_kids.get(email.lower(), [])))
    total = annual_family_total(email)
    _tiers, _label = _annual_tiers(email)
    tiers = "+".join(f"${t}" for t in _tiers[:n])
    if _label == "Regular":
        _why = f" (first Annual charge {_first_annual_charge[email.lower()]}, after the Sep 25 switch)"
    elif _label.startswith("Prorated"):
        _why = f" (first Annual charge {_first_annual_charge[email.lower()]}; late-joiner rate, per Michal, Dec 11, 2026)"
    else:
        _why = ""
    return f"{n} kid(s) on file -- {_label} sibling pricing{_why} {tiers} = ${total}." + paid_note_suffix

def seminar_note(email, paid_note_suffix=""):
    key = email.lower()
    kids = dedupe(email_to_seminar_kids.get(key, []))
    total = seminar_family_fee.get(key)
    if key in seminar_family_donation:
        donation_amt, base_total, raw_total = seminar_family_donation[key]
        return (f"Seminar Roster confirms {', '.join(kids)}. Its listed Participant Fee (${raw_total:.2f}) isn't a "
                f"valid standalone Seminar price (Price Reference only lists $345 or $305 per participant) -- it "
                f"bakes in a ${donation_amt:.0f} voluntary donation on top of the real ${base_total:.2f} fee. "
                f"Expected Total here is ${base_total:.2f} (excludes the donation); the ${donation_amt:.0f} is "
                f"tracked separately as a Donation Add-on on the Transactions tab, logged as soon as there's a "
                f"payment for this signup regardless of whether more installments are still due.") + paid_note_suffix
    return f"Seminar Roster confirms {', '.join(kids)} -- Participant Fee totals ${total:.2f}." + paid_note_suffix

def yomtzofe_note(email, paid_note_suffix=""):
    key = email.lower()
    kids = dedupe(email_to_yomtzofe_kids.get(key, []))
    total = yomtzofe_family_fee.get(key)
    return (f"Yom Tzofe Roster confirms {', '.join(kids)} -- flat ${YOM_TZOFE_FEE:.0f}/participant totals "
            f"${total:.2f}.") + paid_note_suffix

def tetcamp_note(email, paid_note_suffix=""):
    key = email.lower()
    kids = dedupe(email_to_tetcamp_kids.get(key, []))
    total = tetcamp_family_fee.get(key)
    return (f"Tet Camp Roster confirms {', '.join(kids)} -- flat ${TET_CAMP_FEE:.0f}/participant totals "
            f"${total:.2f}.") + paid_note_suffix

def midyear_note(email, paid_note_suffix=""):
    key = email.lower()
    kids = dedupe(email_to_midyear_kids.get(key, []))
    total = midyear_family_fee.get(key)
    return (f"Mid-Year Seminar Roster confirms {', '.join(kids)} -- ${MIDYEAR_SEMINAR_FEE:.0f} subsidized or "
            f"${MIDYEAR_SEMINAR_FEE_FULL:.0f} full per participant, the family's choice: "
            f"{midyear_price_note.get(key) or f'${total:.2f}'}.") + paid_note_suffix

def winter_camp_note(email, paid_note_suffix=""):
    key = email.lower()
    kids = dedupe(email_to_winter_camp_kids.get(key, []))
    total = winter_camp_family_fee.get(key)
    _ov_kids = [k for k in kids if " ".join(k.rsplit(" (", 1)[0].strip().lower().split()) in WINTER_CAMP_FEE_OVERRIDES]
    _ov_txt = ("".join(f" {k.rsplit(' (', 1)[0]} is kept at "
                       f"${WINTER_CAMP_FEE_OVERRIDES[' '.join(k.rsplit(' (', 1)[0].strip().lower().split())]:.0f}, the option "
                       f"picked at registration (per Michal, Dec 11, 2026)." for k in _ov_kids))
    return (f"Winter Camp Roster confirms {', '.join(kids)} -- grade-tiered fee (${WINTER_CAMP_FEE_LOWER:.0f} grades "
            f"3rd-9th / ${WINTER_CAMP_FEE_UPPER:.0f} grades 10th-12th) totals ${total:.2f}.{_ov_txt}") + paid_note_suffix

def shachbag_note(email, paid_note_suffix=""):
    key = email.lower()
    kids = dedupe(email_to_shachbag_kids.get(key, []))
    total = shachbag_family_fee.get(key)
    return (f"Shachbag Camp Roster confirms {', '.join(kids)} -- ${SHACHBAG_CAMP_FEE:.0f}/participant "
            f"(${SHACHBAG_CAMP_FEE_LATE:,.0f} for the late registrations priced that way on the roster) totals "
            f"${total:.2f}.") + paid_note_suffix

# =========================================================================
# Scholarships -- read from the "Scholarships 2026-2027" Google Sheet (Michal, Aug 28, 2026): one row per
# family + event, with either a % or a $ discount off the normal price (Type column says which). Families are
# recorded by parent name only, not email, so they're matched here the same way as the Sharon Blumenkranz
# work-email case -- via the payer-name lookup built above (name_to_family_key / name_to_seminar_family_key).
# Some scholarship families haven't registered a kid for one or both events yet; those show as "not yet
# registered" on the Scholarships tab rather than guessing at a dollar amount.
SCHOLARSHIP_NAME_HINTS = {
    "uri klien": ("Doesn't match any parent name on the Roster or Seminar Roster exactly. Possibly a spelling "
                  "variant of \"Ori Klein\" -- the Klein family (Aya, 7th Grade; Tamar, 5th Grade) is on the Annual "
                  "Roster with parents Anat Klein / Ori Klein. Worth confirming before assuming this family hasn't "
                  "registered."),
}

# The Opening Seminar is grades 10-12 only, while Annual Membership covers every grade (Michal, Aug 28, 2026) -- so
# a Seminar scholarship for a family whose kids are all younger isn't "not yet registered," it's simply not
# relevant yet, and shouldn't clutter the Scholarships tab with a row implying something's missing. Checked against
# the Annual Roster (which covers all grades, unlike the Seminar Roster) rather than assumed from the Seminar side.
SEMINAR_GRADES = {10, 11, 12}

def _grade_num(kid_label):
    m = re.match(r"(\d+)", kid_label.rsplit("(", 1)[-1].strip())
    return int(m.group(1)) if m else None

def _family_seminar_eligible(name_key):
    """True if this family (matched by parent name on the Annual Roster) has at least one kid in grades 10-12 --
    i.e. could ever register for the Seminar. False if matched but every kid is younger. None if the family isn't
    found on the Annual Roster at all, so eligibility can't be determined."""
    annual_email = name_to_family_key.get(name_key)
    if not annual_email:
        return None
    kids = dedupe(email_to_kids.get(annual_email, []))
    if not kids:
        return None
    grades = [_grade_num(k) for k in kids]
    return any(g in SEMINAR_GRADES for g in grades if g is not None)

with open(os.path.join(DATA_DIR, "scholarships_refresh.csv"), encoding="utf-8", errors="replace") as f:
    scholarship_rows = list(csv.DictReader(f))

# Added Dec 17, 2026: a section title typed on the Scholarships sheet WITHOUT its "Perentage or $" / "Discount"
# header cells (Michal's new "Mid-Year Seminar" header arrived this way) is not recognized as a section by the
# daily flattening step, so it comes through as a blank "family" row inside the PREVIOUS section, and any
# scholarships typed under it would be filed under that previous event. Here: a row with no Type and no Discount
# whose name is an event title is treated as the section header it is -- the row itself is dropped and the rows
# after it (for as long as the file still tags them with the previous section) take that title as their Event.
def _scholarship_section_title(name):
    n = " ".join((name or "").strip().lower().split())
    if not n or len(n.split()) > 4:
        return False
    return (_is_midyear_text(n) or n in ("yearly singup", "yearly signup", "annual membership", "openinng seminar",
                                         "opening seminar", "seminar", "yom tzofe", "tet camp", "winter camp",
                                         "shachbag camp"))

_sch_fixed, _sch_title, _sch_from = [], None, None
for _sr in scholarship_rows:
    _nm = (_sr.get("Family Name") or "").strip()
    if not (_sr.get("Type") or "").strip() and not (_sr.get("Discount") or "").strip():
        if _scholarship_section_title(_nm):
            _sch_title, _sch_from = _nm, (_sr.get("Event") or "")
        continue  # no discount entered at all -- a header or an empty line, never a scholarship
    if _sch_title is not None and (_sr.get("Event") or "") == _sch_from:
        _sr = dict(_sr, Event=("Annual Membership" if _sch_title.lower().startswith("yearly") else _sch_title))
    else:
        _sch_title = None
    _sch_fixed.append(_sr)
scholarship_rows = _sch_fixed

def _family_key_for_name_any_roster(name_key, kids_lookup):
    """Added Dec 11, 2026 (see "Family consolidation" above): a scholarship parent name that isn't listed on
    THIS event's roster is looked up on every other roster too, and resolved to whichever of that family's
    emails has children registered for this event."""
    for _m in (name_to_family_key, name_to_seminar_family_key, name_to_yomtzofe_family_key,
               name_to_tetcamp_family_key, name_to_winter_camp_family_key, name_to_shachbag_family_key,
               name_to_midyear_family_key):
        _e = _m.get(name_key)
        if not _e:
            continue
        for _fe in sorted(_family_emails_of(_e)):
            if kids_lookup.get(_fe):
                return _fe
    return None

def _resolve_scholarship_family(name, event):
    """(lookup_email, kids, pre_discount_total) for a scholarship's parent name, or (None, [], None) if that
    family hasn't registered a kid for this event yet (or the name doesn't match anything on file)."""
    name_key = name.strip().lower()
    if event == ANNUAL:
        email = name_to_family_key.get(name_key) or _family_key_for_name_any_roster(name_key, email_to_kids)
        if not email:
            return None, [], None
        return email, dedupe(email_to_kids.get(email, [])), annual_family_total(email)
    elif event == YOM_TZOFE:
        # Added Oct 5, 2026, per Michal -- Yom Tzofe scholarships work the same way, just against the Yom Tzofe
        # Roster/family-fee lookups instead of the Annual/Seminar ones.
        email = name_to_yomtzofe_family_key.get(name_key) or _family_key_for_name_any_roster(name_key, email_to_yomtzofe_kids)
        if not email:
            return None, [], None
        return email, dedupe(email_to_yomtzofe_kids.get(email, [])), yomtzofe_family_fee.get(email)
    elif event == TET_CAMP:
        # Added Nov 3, 2026, per Michal -- Tet Camp scholarships work the same way, against the Tet Camp
        # Roster/family-fee lookups (currently empty until the registration sheet exists -- see Read Me).
        email = name_to_tetcamp_family_key.get(name_key) or _family_key_for_name_any_roster(name_key, email_to_tetcamp_kids)
        if not email:
            return None, [], None
        return email, dedupe(email_to_tetcamp_kids.get(email, [])), tetcamp_family_fee.get(email)
    elif event == MIDYEAR_SEMINAR:
        email = name_to_midyear_family_key.get(name_key) or _family_key_for_name_any_roster(name_key, email_to_midyear_kids)
        if not email:
            return None, [], None
        return email, dedupe(email_to_midyear_kids.get(email, [])), midyear_family_fee.get(email)
    elif event == WINTER_CAMP:
        # Added Nov 11, 2026, per Michal -- Winter Camp scholarships work the same way, against the Winter Camp
        # Roster/family-fee lookups (currently empty until the registration sheet exists -- see Read Me). The
        # pre_total returned here (winter_camp_family_fee) is already the grade-tiered SUM of this family's
        # kids' own fees, not a single flat number -- the scholarship discount below is applied on top of that.
        email = name_to_winter_camp_family_key.get(name_key) or _family_key_for_name_any_roster(name_key, email_to_winter_camp_kids)
        if not email:
            return None, [], None
        return email, dedupe(email_to_winter_camp_kids.get(email, [])), winter_camp_family_fee.get(email)
    elif event == SHACHBAG_CAMP:
        # Added Nov 18, 2026, per Michal -- Shachbag Camp scholarships work the same way, against the Shachbag
        # Camp Roster/family-fee lookups (currently empty until the registration sheet exists -- see Read Me).
        email = name_to_shachbag_family_key.get(name_key) or _family_key_for_name_any_roster(name_key, email_to_shachbag_kids)
        if not email:
            return None, [], None
        return email, dedupe(email_to_shachbag_kids.get(email, [])), shachbag_family_fee.get(email)
    else:
        email = name_to_seminar_family_key.get(name_key) or _family_key_for_name_any_roster(name_key, email_to_seminar_kids)
        if not email:
            return None, [], None
        return email, dedupe(email_to_seminar_kids.get(email, [])), seminar_family_fee.get(email)

def _family_alias_emails(kids, event):
    """Every email tied to this family (both parents, plus the kid's own email for Annual) -- not just the one
    canonical email _resolve_scholarship_family happened to return. Needed because a payment might come in under
    EITHER parent's email (same class of bug fixed earlier for Danielle Polak/Sharon Blumenkranz), and the
    scholarship needs to apply no matter which one shows up on the actual transaction."""
    aliases = set()
    if event == ANNUAL:
        rows, name_col, email_cols = roster_rows, "Contact Name", ("Parent 1 Email", "Parent 2 Email", "Email")
    elif event == YOM_TZOFE:
        # Added Oct 5, 2026, per Michal -- yomtzofe_refresh.csv only has one parent-email column (see STEP 1b),
        # plus the registrant's own Email, same two aliases the "registered but not yet paid" backfill above
        # already checks.
        rows, name_col, email_cols = yomtzofe_roster_rows, "Participant Name", ("Parent 1 Email", "Email")
    elif event == TET_CAMP:
        # Added Nov 3, 2026, per Michal -- same one-parent-email-column shape as Yom Tzofe (currently empty
        # until the Tet Camp registration sheet exists -- see Read Me).
        rows, name_col, email_cols = tetcamp_roster_rows, "Participant Name", ("Parent 1 Email", "Email")
    elif event == MIDYEAR_SEMINAR:
        rows, name_col, email_cols = midyear_roster_rows, "Participant Name", ("Parent 1 Email", "Email")
    elif event == WINTER_CAMP:
        # Added Nov 11, 2026, per Michal -- same one-parent-email-column shape as Yom Tzofe/Tet Camp (currently
        # empty until the Winter Camp registration sheet exists -- see Read Me).
        rows, name_col, email_cols = winter_camp_roster_rows, "Participant Name", ("Parent 1 Email", "Email")
    elif event == SHACHBAG_CAMP:
        # Added Nov 18, 2026, per Michal -- only one email column exists on this sheet ("Email"; see the
        # roster-tab note above for why that column alone isn't reliably the billing email either).
        rows, name_col, email_cols = shachbag_roster_rows, "Participant Name", ("Email",)
    else:
        rows, name_col, email_cols = seminar_roster_rows, "Participant Name", ("Parent 1 Email", "Parent 2 Email")
    for r in rows:
        label = r[name_col] + " (" + r["Grade This Year"] + ")"
        if label in kids:
            for col in email_cols:
                e = r[col].strip().lower().replace("\\_", "_")
                if e:
                    aliases.add(e)
    return aliases

scholarships = []           # rows for the new Scholarships tab
scholarship_expected = {}  # (lookup_email, signup) -> (discounted_total, note) -- overrides normal pricing
for srow in scholarship_rows:
    name = srow["Family Name"].strip()
    # Added Oct 5, 2026, per Michal -- she added a third ("Yom Tzofe") section to the Scholarships 2026-2027
    # sheet, so this can no longer be a plain binary Annual/Seminar choice (everything that wasn't "Annual..."
    # used to fall through to SEMINAR by default, which would have silently mis-tagged every Yom Tzofe row as a
    # Seminar scholarship instead). Added Nov 3, 2026, per Michal -- same fix needed again for the new ("Tet
    # Camp") fourth section, confirmed against the live Scholarships 2026-2027 sheet to use the section header
    # text "Tet Camp" verbatim -- without this explicit check it would have silently fallen into the SEMINAR
    # branch below exactly like Yom Tzofe once did (her one existing Tet Camp entry, Nir Weinstock 20%, would
    # have been mis-tagged as a Seminar scholarship).
    _evt_raw = srow["Event"].strip().lower()
    if _evt_raw.startswith("annual"):
        event = ANNUAL
    elif _is_midyear_text(_evt_raw):
        # Added Dec 17, 2026: must come before the final "else -> Opening Seminar" fallback, or a "Mid-Year
        # Seminar" section on the Scholarships sheet would be read as Opening Seminar scholarships.
        event = MIDYEAR_SEMINAR
    elif "yom tzofe" in _evt_raw or "yomtzofe" in _evt_raw:
        event = YOM_TZOFE
    elif "tet camp" in _evt_raw or "tetcamp" in _evt_raw:
        event = TET_CAMP
    elif "winter camp" in _evt_raw or "wintercamp" in _evt_raw:
        # Added Nov 11, 2026, per Michal -- same fix needed again for a new ("Winter Camp") fifth section, should
        # she add one to the Scholarships 2026-2027 sheet -- without this explicit check it would silently fall
        # into the SEMINAR branch below, same risk Yom Tzofe and Tet Camp each had before their own check was added.
        event = WINTER_CAMP
    elif "shachbag" in _evt_raw:
        # Added Nov 18, 2026, per Michal -- same fix needed again for a new ("Shachbag Camp") sixth section,
        # should she add one to the Scholarships 2026-2027 sheet -- same risk every prior event had before its
        # own check was added.
        event = SHACHBAG_CAMP
    else:
        event = SEMINAR
    disc_type = srow["Type"].strip().lower()
    disc_raw = srow["Discount"].strip()

    email, kids, pre_total = _resolve_scholarship_family(name, event)

    if email is None:
        if event == SEMINAR and _family_seminar_eligible(name.strip().lower()) is False:
            # Matched on the Annual Roster, but no kid is grades 10-12 -- not a candidate for the Seminar yet, so
            # skip this row entirely rather than implying a missing registration.
            continue
        # Oct 5, 2026: name the specific roster this event actually checks, now that there are three of them.
        _roster_name = {ANNUAL: "Roster", SEMINAR: "Seminar Roster", YOM_TZOFE: "Yom Tzofe Roster", TET_CAMP: "Tet Camp Roster", WINTER_CAMP: "Winter Camp Roster", SHACHBAG_CAMP: "Shachbag Camp Roster", MIDYEAR_SEMINAR: "Mid-Year Seminar Roster"}[event]
        hint = SCHOLARSHIP_NAME_HINTS.get(name.lower(), f"No matching parent name found on the {_roster_name} for this event -- likely just hasn't registered a kid yet.")
        disc_label_unmatched = disc_raw if disc_raw else "(not entered)"
        scholarships.append({"name": name, "event": event, "disc_label": disc_label_unmatched, "kids": "", "n_kids": None,
                              "pre_total": None, "scholarship_amt": None, "owes": None,
                              "status": "Not yet registered", "detail": hint})
        continue

    if not disc_raw:
        # Discount % or $ hasn't been filled in yet on the Scholarships 2026-2027 sheet for this family/event --
        # added Sep 22, 2026 ( ported from the Drive backup's Sep-22 revision on Oct 1, 2026), after a blank
        # Discount cell (Type=Percentage, no value entered) crashed the build (float("") raised ValueError).
        # Rather than guessing a discount amount, flag it the same way an unresolvable price is already flagged
        # below, so Michal can fill it in.
        scholarships.append({"name": name, "event": event, "disc_label": "(not entered)", "kids": "; ".join(kids),
                              "n_kids": len(kids), "pre_total": pre_total, "scholarship_amt": None, "owes": None,
                              "status": "Registered, discount not yet entered",
                              "detail": "This family has a row on the Scholarships 2026-2027 sheet for this event, but the Discount column is blank -- please enter a % or $ amount."})
        continue

    # Oct 4, 2026 (automated daily run, defensible-default fix for a newly-discovered data anomaly -- see Read Me):
    # the live "Scholarships 2026-2027" sheet's Type dropdown now reads "Perentage" (typo for "Percentage") for
    # every row, so the original `disc_type.startswith("perc")` check (which matched "Percentage"/"percent") no
    # longer matches anything and every percentage-style row was falling into the flat-dollar-amount branch below,
    # crashing on float("100.00%"). Rather than guess at or hand-correct the sheet's typo, detect a percentage the
    # same way a human reading the Discount column would: an actual "%" character in the Discount value itself is
    # unambiguous regardless of what the Type column says, so that's added as an OR alongside the original
    # startswith("perc") check (kept so a future correctly-spelled "Percentage" Type with a plain-number Discount,
    # no "%" sign, still works exactly as before).
    pct = float(disc_raw.replace("%", "")) if ("%" in disc_raw or disc_type.startswith("perc")) else None
    disc_label = f"{pct:.0f}%" if pct is not None else (
disc_raw if disc_raw.startswith("$") else f"${disc_raw}")

    if pre_total is None:
        scholarships.append({"name": name, "event": event, "disc_label": disc_label, "kids": "; ".join(kids),
                              "n_kids": len(kids), "pre_total": None, "scholarship_amt": None, "owes": None,
                              "status": "Registered, price unclear",
                              "detail": "Couldn't compute the normal price for this family/event (more kids than the sibling-tier table covers, or similar) -- see the Signups tab note for this family."})
        continue

    if pct is not None:
        owes = round(pre_total * (1 - pct / 100), 2)
    else:
        flat = float(disc_raw.replace("$", "").replace(",", ""))
        owes = max(0.0, round(pre_total - flat, 2))
    scholarship_amt = round(pre_total - owes, 2)
    scholarships.append({"name": name, "event": event, "disc_label": disc_label, "kids": "; ".join(kids),
                          "n_kids": len(kids), "pre_total": pre_total, "scholarship_amt": scholarship_amt,
                          "owes": owes, "status": "Registered", "detail": ""})
    note = (f"Scholarship on file ({disc_label} off, via the Scholarships 2026-2027 sheet): normal price "
            f"${pre_total:.2f} for {len(kids)} kid(s) ({'; '.join(kids)}), reduced by ${scholarship_amt:.2f} to "
            f"${owes:.2f}.")
    # Dec 11, 2026: every email the family has on ANY roster, not just this event's -- a payment that came in
    # under a parent email only the Annual Roster knows about (the usual case for Shachbag Camp, whose sheet
    # lists the camper's own email) was never picking the scholarship up. See "Family consolidation" above.
    for alias in _family_alias_emails(kids, event) | {email} | _family_emails_of(email):
        scholarship_expected[(alias, event)] = (owes, note)

print("scholarship rows loaded:", len(scholarship_rows), "| registered families matched:",
      sum(1 for s in scholarships if s["status"] == "Registered"))

# =========================================================================
# Withdrawals, part 2 -- added Oct 6, 2026, per Michal (see "Withdrawals, part 1" above for the helper sheet's
# columns and the roster-removal convention). Now that tx_rows/resolved_email exist, this builds the full detail:
# resolving each withdrawal row's parent name to a family email (same name-matching convention as Scholarships
# above), cross-checking any logged refund against the ACTUAL Authorize.net credit receipt(s) found on the
# Transactions tab (per Michal: don't trust a flat "$30 fee" assumption -- go by the real credited amount, which
# can be split across more than one credit since Authorize.net won't let a single credit exceed the original
# charge), and building the Signups tab Status/Notes override (withdrawal_overrides) and the new Withdrawals tab
# rows (withdrawals_tab_rows). "Updated installment amount" is informational only (Michal, Oct 6, 2026): it's the
# new PER-installment dollar figure she sets directly in Authorize.net for a remaining sibling's plan (the
# installment COUNT doesn't change) -- it doesn't override Expected Total or any other formula here.
# =========================================================================
def _participant_name_matches(participant_name, kid_label):
    """True if every word in `participant_name` (e.g. "Carmel Packin") appears somewhere in `kid_label` (e.g.
    "Packin, Carmel (2nd Grade)") -- word-order-independent, since the helper sheet is typed First Last while
    the roster stores Last, First."""
    kid_lower = kid_label.lower()
    words = [w for w in re.split(r"[\s,]+", participant_name.lower()) if w]
    return bool(words) and all(w in kid_lower for w in words)

# Fallback email resolution for a withdrawal row's parent name when the CURRENT roster has nothing for them --
# added Oct 2026 after testing against real withdrawal data found this was actually the common case, not the
# exception: once every one of a family's kids has withdrawn, Michal removes them from the live roster entirely
# (the documented convention), at which point name_to_family_key/name_to_seminar_family_key/
# name_to_yomtzofe_family_key -- built only from CURRENT roster rows -- have nothing left for that parent name at
# all, so _resolve_withdrawal_family below would always return (None, []) for exactly the families most likely to
# need it. Their Signups combo row still exists (combos are built from Transaction history, not the roster), so
# this falls back to the same email that family's own past Transactions already resolved to (resolved_email,
# keyed by txn_id, with the raw payer email as its own fallback -- see the Transactions-matching loop above).
#
# BUG FIX -- Nov 17, 2026, per Michal's automated run flagging 3 unmatched withdrawals (Shani Vahnish/Naomi
# Vahnish, Reut Golan/Tamar+Yaela Golan) that she confirmed are intentional full roster removals, not data
# errors -- so the real problem had to be in this fallback, not the removal itself. Root cause: this dict used
# to key off the RAW billing name on each transaction (_txrow[4], e.g. "Shani Vahniah", "Matan Golan" -- see
# KNOWN_PAYER_NAME_ALIASES above, which exists for exactly these two confirmed spelling/co-parent mismatches),
# while _resolve_withdrawal_family below looks up using the Withdrawals helper sheet's OWN spelling ("Shani
# Vahnish", "Reut Golan") -- the alias translates billing-name -> Withdrawals-sheet-name, so without applying it
# here too, this dict was keyed under the wrong spelling and the lookup below could never hit, even though the
# Transactions-matching loop upstream (which DOES apply the alias) had already resolved these same payments to
# the correct family. Normalizing through KNOWN_PAYER_NAME_ALIASES here, the same way the Transactions loop
# does, makes this dict's keys match what _resolve_withdrawal_family actually looks up with.
_name_to_resolved_email_by_signup = defaultdict(dict)  # signup -> {payer name, lowercased: resolved email}
for _txrow in tx_rows:
    _payer_name_key = KNOWN_PAYER_NAME_ALIASES.get((_txrow[4] or "").strip().lower(), (_txrow[4] or "").strip().lower())
    if _payer_name_key:
        _name_to_resolved_email_by_signup[_txrow[2]].setdefault(
            _payer_name_key, resolved_email.get(_txrow[8], _txrow[5].lower()))

def _resolve_withdrawal_family(parent_name, signup, participant_name=""):
    """(email, kids) for a withdrawal row's parent name -- first tries the relevant CURRENT roster (same
    name_to_*_family_key lookup Scholarships uses above; `kids` here are the ones still on file, used only to
    flag a participant name that no longer matches). If that roster has nothing for this parent (the normal
    state once every one of their kids has already withdrawn and been removed), falls back to the email that
    parent's own past Transactions resolved to, so the Signups override/credit cross-check below still has
    something to match against -- `kids` is correctly [] in that case, since there's genuinely nothing left on
    the roster to list. Returns (None, []) if neither finds anything."""
    name_key = parent_name.strip().lower()
    if signup == ANNUAL:
        email = name_to_family_key.get(name_key)
        kids = dedupe(email_to_kids.get(email, [])) if email else []
    elif signup == YOM_TZOFE:
        email = name_to_yomtzofe_family_key.get(name_key)
        kids = dedupe(email_to_yomtzofe_kids.get(email, [])) if email else []
    elif signup == TET_CAMP:
        email = name_to_tetcamp_family_key.get(name_key)
        kids = dedupe(email_to_tetcamp_kids.get(email, [])) if email else []
    elif signup == MIDYEAR_SEMINAR:
        email = name_to_midyear_family_key.get(name_key)
        kids = dedupe(email_to_midyear_kids.get(email, [])) if email else []
    elif signup == WINTER_CAMP:
        email = name_to_winter_camp_family_key.get(name_key)
        kids = dedupe(email_to_winter_camp_kids.get(email, [])) if email else []
    elif signup == SHACHBAG_CAMP:
        email = name_to_shachbag_family_key.get(name_key)
        kids = dedupe(email_to_shachbag_kids.get(email, [])) if email else []
    else:
        email = name_to_seminar_family_key.get(name_key)
        kids = dedupe(email_to_seminar_kids.get(email, [])) if email else []
    if not email:
        email = _name_to_resolved_email_by_signup.get(signup, {}).get(name_key)
        kids = []
    if not email:
        # Added Dec 20, 2026 (Brav / Gan, see "Withdrawals, part 1"): the card was in someone else's name, so the
        # payer-name fallback above finds nothing. Use an email this parent carries on any roster, provided that
        # email really has payments under this signup.
        for _e in _withdrawal_parent_emails(parent_name):
            if any(_row[2] == signup and (resolved_email.get(_row[8], _row[5]) or "").strip().lower() == _e
                   for _row in tx_rows):
                email, kids = _e, []
                break
    if not email and participant_name:
        # Added Dec 29, 2026 (Bar Siman Tov, see "Withdrawals, part 1"): the parent name is spelled in a way no
        # roster or receipt has. Go by the participant: the family's emails, then the family's own payments
        # under this signup; if they have not paid anything under it, the email this signup's roster knows.
        _fam_emails = _withdrawal_participant_emails(participant_name)
        _kid_map = {ANNUAL: email_to_kids, SEMINAR: email_to_seminar_kids, YOM_TZOFE: email_to_yomtzofe_kids,
                    TET_CAMP: email_to_tetcamp_kids, MIDYEAR_SEMINAR: email_to_midyear_kids,
                    WINTER_CAMP: email_to_winter_camp_kids, SHACHBAG_CAMP: email_to_shachbag_kids}.get(signup, {})
        for _row in tx_rows:
            if _row[2] != signup:
                continue
            _res = (resolved_email.get(_row[8], _row[5]) or "").strip().lower()
            if _res in _fam_emails or (_row[5] or "").strip().lower() in _fam_emails:
                email = _res
                break
        if not email:
            email = next((_e for _e in _fam_emails if _kid_map.get(_e)), None)
        if email:
            kids = dedupe(_kid_map.get(email, []))
    return email, kids

def _find_matching_withdrawal_credits(email, signup, w_date):
    """Credit (negative-amount) rows on the Transactions tab for this family/signup within a window around the
    withdrawal date -- 3 days before (in case the helper-sheet date lags slightly behind when the credit actually
    posted) to 30 days after (a big refund is sometimes split into several credits over time, since a single
    credit can't exceed the original charge)."""
    from datetime import timedelta
    lo, hi = w_date - timedelta(days=3), w_date + timedelta(days=30)
    out = []
    for row in tx_rows:
        if row[2] != signup or row[3] >= 0:
            continue  # wrong signup, or not a credit (credits are logged as negative amounts -- see Transactions build)
        if resolved_email.get(row[8], row[5]) != email:
            continue
        try:
            d = datetime.strptime(row[0], "%Y-%m-%d")
        except ValueError:
            continue
        if lo <= d <= hi:
            out.append(row)
    return out

_ROSTER_LABEL = {ANNUAL: "Roster", SEMINAR: "Seminar Roster", YOM_TZOFE: "Yom Tzofe Roster", TET_CAMP: "Tet Camp Roster", WINTER_CAMP: "Winter Camp Roster", SHACHBAG_CAMP: "Shachbag Camp Roster", MIDYEAR_SEMINAR: "Mid-Year Seminar Roster"}

# Pass 1 -- parse every raw row once and resolve its family, so rows can be grouped by (email, signup) before
# any credit-matching happens. The grouping matters because a family can log MORE THAN ONE withdrawing
# participant against the same event sharing the SAME original combined charge -- e.g. a parent on an
# installment plan withdrawing 2 kids, where Authorize.net then issues the refund as its own pool of credits
# that doesn't split evenly 1-per-child (added Oct 2026, per Michal: "each have their 30$ deduction from the
# refund... but there is one receipt for both kids"). Matching credits independently per row (the old behavior)
# finds the SAME family-wide credits for every row in the group and compares each one to its own individual
# logged amount -- producing a false "mismatch" (and double-counting the credit total in the Withdrawals tab
# footer) even when the family's combined logged refunds exactly match the family's combined actual credits.
# Grouping first lets the comparison happen at the level the money actually moves at: the family+event, not
# the individual child.
_parsed_withdrawals = []
for _wr in withdrawal_rows_raw:
    parent_name = (_wr.get("parent name") or "").strip()
    participant_name = (_wr.get("participant name") or "").strip()
    rtype_raw = (_wr.get("refund type") or "").strip()
    if not parent_name or not rtype_raw:
        continue  # blank/incomplete row -- skip rather than guess (same as part 1 above)
    rtype_lower = rtype_raw.lower()
    w_date_raw = (_wr.get("Date") or "").strip()
    try:
        w_date = datetime.strptime(w_date_raw, "%Y-%m-%d")
    except ValueError:
        try:
            w_date = datetime.strptime(w_date_raw, "%m/%d/%Y")
        except ValueError:
            w_date = BUILD_DATE  # unparseable/blank date -- fall back to today rather than dropping the row
    updated_install_raw = (_wr.get("updated installment amount") or "").strip()
    refund_amt_raw = (_wr.get("refund amount") or "").strip()
    is_refund = rtype_lower in ("refund", "both")
    is_adjust = rtype_lower in ("adjust", "both")
    refund_amt_expected = None
    if refund_amt_raw:
        try:
            refund_amt_expected = float(refund_amt_raw.replace("$", "").replace(",", ""))
        except ValueError:
            pass  # leave blank rather than guess at an unparseable figure
    # Added Dec 2, 2026, per Michal -- see _withdrawal_event_to_signup/_resolve_ambiguous_withdrawal_signup
    # above: an unrecognized event string (e.g. the literal placeholder "event") no longer silently defaults to
    # Annual Membership here -- it's resolved by matching the logged refund amount against actual
    # Authorize.net credits across every signup type, with the ambiguity itself always surfaced in the Notes
    # below (whether or not the auto-resolution found a confident match).
    signup = _withdrawal_event_to_signup(_wr.get("event"))
    ambiguous_event_raw = None
    auto_resolved = False
    if signup is None:
        ambiguous_event_raw = (_wr.get("event") or "").strip()
        signup, auto_resolved = _resolve_ambiguous_withdrawal_signup(parent_name, refund_amt_expected, w_date)
    email, family_kids = _resolve_withdrawal_family(parent_name, signup, participant_name)
    _parsed_withdrawals.append({
        "parent_name": parent_name, "participant_name": participant_name, "rtype_raw": rtype_raw,
        "signup": signup, "w_date": w_date, "updated_install_raw": updated_install_raw,
        "refund_amt_expected": refund_amt_expected, "is_refund": is_refund, "is_adjust": is_adjust,
        "email": email, "family_kids": family_kids,
        "ambiguous_event_raw": ambiguous_event_raw, "auto_resolved": auto_resolved,
    })

# Pass 2 -- group refund-eligible, family-matched rows by (email, signup) and find each group's shared
# Authorize.net credits ONCE, using a window wide enough to cover every row in the group (3 days before the
# earliest withdrawal date in the group to 30 days after the latest -- same margins _find_matching_withdrawal_
# credits uses for a single row).
from collections import defaultdict
from datetime import timedelta
_refund_group_dates = defaultdict(list)
for _p in _parsed_withdrawals:
    if _p["is_refund"] and _p["email"]:
        _refund_group_dates[(_p["email"], _p["signup"])].append(_p["w_date"])

_refund_group_info = {}  # (email, signup) -> {"credit_rows": [...], "credit_total": float}
for _gkey, _dates in _refund_group_dates.items():
    _g_email, _g_signup = _gkey
    _lo, _hi = min(_dates) - timedelta(days=3), max(_dates) + timedelta(days=30)
    _rows = []
    for _row in tx_rows:
        if _row[2] != _g_signup or _row[3] >= 0:
            continue
        if resolved_email.get(_row[8], _row[5]) != _g_email:
            continue
        try:
            _d = datetime.strptime(_row[0], "%Y-%m-%d")
        except ValueError:
            continue
        if _lo <= _d <= _hi:
            _rows.append(_row)
    _refund_group_info[_gkey] = {"credit_rows": _rows, "credit_total": sum(-_r[3] for _r in _rows)}

_refund_group_size = {_gkey: len(_dates) for _gkey, _dates in _refund_group_dates.items()}
_refund_group_expected_total = {}
_refund_group_any_missing_expected = {}
for _gkey in _refund_group_dates:
    _g_email, _g_signup = _gkey
    _members = [p for p in _parsed_withdrawals if p["is_refund"] and p["email"] == _g_email and p["signup"] == _g_signup]
    _refund_group_any_missing_expected[_gkey] = any(p["refund_amt_expected"] is None for p in _members)
    _refund_group_expected_total[_gkey] = sum(p["refund_amt_expected"] for p in _members if p["refund_amt_expected"] is not None)

withdrawal_overrides = {}   # (email, signup) -> {"is_refund": bool, "is_adjust": bool, "notes": [str, ...]}
withdrawals_tab_rows = []   # rendered rows for the new Withdrawals tab
for _p in _parsed_withdrawals:
    parent_name, participant_name = _p["parent_name"], _p["participant_name"]
    rtype_raw, signup, w_date = _p["rtype_raw"], _p["signup"], _p["w_date"]
    updated_install_raw, refund_amt_expected = _p["updated_install_raw"], _p["refund_amt_expected"]
    is_refund, is_adjust, email, family_kids = _p["is_refund"], _p["is_adjust"], _p["email"], _p["family_kids"]
    ambiguous_event_raw, auto_resolved = _p["ambiguous_event_raw"], _p["auto_resolved"]

    row_notes = []
    if ambiguous_event_raw is not None:
        # Added Dec 2, 2026, per Michal -- see _withdrawal_event_to_signup above. Always surfaced, whether or
        # not auto-resolution found a confident match, so this never goes quiet again.
        if auto_resolved:
            row_notes.append(f"Helper sheet's event column just says \"{ambiguous_event_raw}\", not a "
                              f"recognized event name -- auto-resolved to {_WITHDRAWAL_EVENT_LABEL[signup]} by "
                              f"matching the ${refund_amt_expected:,.2f} Authorize.net credit found under that "
                              f"event and no other. Please fix the helper sheet's event column so this doesn't "
                              f"need guessing next time.")
        else:
            row_notes.append(f"Helper sheet's event column just says \"{ambiguous_event_raw}\", not a "
                              f"recognized event name -- couldn't confirm which event this is from Authorize.net "
                              f"credits (no single event had a matching credit), so this defaulted to Annual "
                              f"Membership, which may be WRONG. Please fix the helper sheet's event column and "
                              f"double-check this row.")
    if email is None:
        row_notes.append(f"No matching parent name found on the {_ROSTER_LABEL[signup]} -- can't tie this to a "
                          f"Signups row; check the spelling.")
    elif participant_name and family_kids and not any(_participant_name_matches(participant_name, k) for k in family_kids):
        row_notes.append(f"\"{participant_name}\" isn't listed among this family's kids still on file "
                          f"({'; '.join(family_kids)}) -- likely already removed from the roster.")

    credit_rows_found = []
    credit_amt_found = None
    gkey = (email, signup)
    group_size = _refund_group_size.get(gkey, 0)
    if is_refund and email and group_size > 1:
        # Shared family+event refund pool across multiple withdrawing participants -- compare at the family
        # level, not this row alone, so a legitimately uneven credit split doesn't look like a false mismatch.
        info = _refund_group_info[gkey]
        credit_rows_found = info["credit_rows"]
        group_total_credit = info["credit_total"]
        group_total_expected = _refund_group_expected_total[gkey]
        group_missing = _refund_group_any_missing_expected[gkey]
        others = ", ".join(f"${p['refund_amt_expected']:,.2f}" for p in _parsed_withdrawals
                            if p is not _p and p["is_refund"] and p["email"] == email and p["signup"] == signup
                            and p["refund_amt_expected"] is not None)
        if not credit_rows_found:
            credit_amt_found = 0.0
            row_notes.append(f"No matching Authorize.net credit found yet for this family/event -- refund may "
                              f"still be processing. This family has {group_size} withdrawing participants "
                              f"logged for this event" + (f" (this one: ${refund_amt_expected:,.2f} logged)"
                                                           if refund_amt_expected is not None else "") + ".")
        elif group_missing:
            credit_amt_found = None
            row_notes.append(f"This family has {group_size} withdrawing participants logged for this event, but "
                              f"at least one has no refund amount entered on the helper sheet -- can't verify the "
                              f"family's total against Authorize.net. The family's actual credit receipt(s) for "
                              f"this event total ${group_total_credit:,.2f} ({len(credit_rows_found)} "
                              f"credit{'s' if len(credit_rows_found) != 1 else ''}, "
                              f"{', '.join(r[0] for r in credit_rows_found)}).")
        elif abs(group_total_credit - group_total_expected) <= 0.01:
            credit_amt_found = refund_amt_expected  # this participant's own logged share, confirmed in aggregate
            row_notes.append(f"Refund confirmed as part of a combined family refund: {group_size} withdrawing "
                              f"participants logged ${group_total_expected:,.2f} total for this event (this one: "
                              f"${refund_amt_expected:,.2f}" + (f"; others: {others}" if others else "") + "), "
                              f"matching the ${group_total_credit:,.2f} Authorize.net actually credited across "
                              f"{len(credit_rows_found)} receipt{'s' if len(credit_rows_found) != 1 else ''} "
                              f"({', '.join(r[0] for r in credit_rows_found)}) -- credited as separate, "
                              f"not-necessarily-even amounts rather than one credit per child, per Michal.")
        else:
            credit_amt_found = None
            row_notes.append(f"${group_total_expected:,.2f} logged in total for this family's {group_size} "
                              f"withdrawing participants on this event (this one: ${refund_amt_expected:,.2f}"
                              + (f"; others: {others}" if others else "") + "), but Authorize.net's actual credit "
                              f"receipt(s) for this family/event total ${group_total_credit:,.2f} "
                              f"({len(credit_rows_found)} credit{'s' if len(credit_rows_found) != 1 else ''}, "
                              f"{', '.join(r[0] for r in credit_rows_found)}) -- going by the receipt total, not "
                              f"the logged figures (per Michal, Oct 6, 2026: don't assume a flat fee).")
    elif is_refund and email:
        credit_rows_found = _find_matching_withdrawal_credits(email, signup, w_date)
        credit_amt_found = sum(-r[3] for r in credit_rows_found)
        if not credit_rows_found:
            row_notes.append("No matching Authorize.net credit found yet on the Transactions tab -- refund may "
                              "still be processing." + (f" (${refund_amt_expected:,.2f} logged as expected.)"
                                                         if refund_amt_expected is not None else ""))
        elif refund_amt_expected is not None and abs(credit_amt_found - refund_amt_expected) > 0.01:
            row_notes.append(f"${refund_amt_expected:,.2f} logged as the expected refund, but Authorize.net's "
                              f"actual credit receipt(s) total ${credit_amt_found:,.2f} ({len(credit_rows_found)} "
                              f"credit{'s' if len(credit_rows_found) != 1 else ''}, "
                              f"{', '.join(r[0] for r in credit_rows_found)}) -- going by the receipt total, not "
                              f"the logged figure (per Michal, Oct 6, 2026: don't assume a flat fee).")
        else:
            row_notes.append(f"Refund confirmed: ${credit_amt_found:,.2f} credited ({len(credit_rows_found)} "
                              f"receipt{'s' if len(credit_rows_found) != 1 else ''}, "
                              f"{', '.join(r[0] for r in credit_rows_found)}).")
    elif is_refund:
        row_notes.append("Can't check for a matching Authorize.net credit -- family/event not matched above.")

    if is_adjust:
        if updated_install_raw:
            row_notes.append(f"Future installments updated to ${updated_install_raw.replace('$', '').strip()} "
                              f"each (same installment count as before) -- set directly in Authorize.net, not a "
                              f"workbook formula.")
        else:
            row_notes.append("Marked as an installment adjustment, but no updated amount was entered on the "
                              "helper sheet.")

    full_note = (f"{participant_name or 'Participant'} withdrew {w_date:%b %d, %Y}"
                 + (f" ({parent_name}'s family)" if parent_name else "") + ". " + " ".join(row_notes)).strip()

    withdrawals_tab_rows.append({
        "date": w_date, "parent_name": parent_name, "participant_name": participant_name, "signup": signup,
        "refund_type_raw": rtype_raw, "updated_install_raw": updated_install_raw,
        "refund_amt_expected": refund_amt_expected, "credit_amt_found": credit_amt_found,
        "matched_email": email or "", "note": full_note,
    })

    if email:
        key = (email, signup)
        ov = withdrawal_overrides.setdefault(key, {"is_refund": False, "is_adjust": False, "notes": []})
        ov["is_refund"] = ov["is_refund"] or is_refund
        ov["is_adjust"] = ov["is_adjust"] or is_adjust
        ov["notes"].append(full_note)

print("withdrawal rows loaded:", len(withdrawal_rows_raw), "| matched to a family:",
      sum(1 for r in withdrawals_tab_rows if r["matched_email"]))
_unmatched_withdrawals = [r for r in withdrawals_tab_rows if not r["matched_email"]]
if _unmatched_withdrawals:
    # Added Nov 26, 2026, per Michal: surface exactly which row(s) didn't resolve right in the build output,
    # instead of just a count -- she shouldn't have to go hunting through the Withdrawals tab by hand to find
    # the one row flagged "No matching parent name found" every time this happens.
    print("  -- unmatched withdrawal row(s), check spelling against the roster/Transactions tab:")
    for _r in _unmatched_withdrawals:
        print(f"     {_r['parent_name']!r} / {_r['participant_name']!r} ({_r['signup']})")

# Hand-written overrides for genuine special cases -- everything else defaults to the generic sibling-tier /
# Seminar Roster pricing computed automatically below, so this only needs to grow when a payment is a real oddity
# (test charge, short payment, roster/fee mismatch, duplicate charge, unrelated purchase), not for every payer.
SPECIAL_NOTES = {
    ("noa.reikhav@gmail.com", ANNUAL): (annual_family_total("noa.reikhav@gmail.com"),
        sibling_note("noa.reikhav@gmail.com", " Includes an apparent duplicate $207.15 charge on Aug 17 that was refunded (credited) on Aug 19 -- see the per-row notes on Transactions. The two cancel out, leaving one real $207.15 payment.")),
}

# Legacy Annual sibling pricing (Michal, Aug 28, 2026): Tsafrir Oranski, Dikla Yerushalmi, and Michal Sheves all
# signed their kids up while the sibling table was still $730 (1st kid) / $700 (2nd kid), before it was corrected
# to the current $740/$710/$680/$650 table. Their Expected Total should use the price they actually agreed to at
# signup, not today's table -- this is what made their payments look like odd partial amounts (Tsafrir's $730 is
# actually a full, exact payment at the old price; Dikla's $715 is exactly half of the old 2-kid total $1,430).
LEGACY_SIBLING_TIERS_2025 = [730, 700]  # 1st, 2nd kid -- no 3rd/4th-kid legacy price given, but none of these 3
                                         # families have more than 2 kids on file, so it isn't needed.

def _legacy_annual_total(email):
    n = len(dedupe(email_to_kids.get(email.lower(), [])))
    if n == 0 or n > len(LEGACY_SIBLING_TIERS_2025):
        return None
    return sum(LEGACY_SIBLING_TIERS_2025[:n])

for _legacy_email in ("tsafrir@gmail.com", "diklaisaac@yahoo.com", "michaleet@gmail.com"):
    _legacy_total = _legacy_annual_total(_legacy_email)
    if _legacy_total is None:
        continue  # more kids than the 2-tier legacy table covers -- shouldn't happen for these 3, but don't guess
    _n = len(dedupe(email_to_kids.get(_legacy_email, [])))
    _tiers_txt = "+".join(f"${t}" for t in LEGACY_SIBLING_TIERS_2025[:_n])
    SPECIAL_NOTES[(_legacy_email, ANNUAL)] = (_legacy_total,
        f"{_n} kid(s) on file -- signed up under the pre-correction Annual sibling pricing ({_tiers_txt} = "
        f"${_legacy_total}), not the current $740/$710/$680/$650 table (per Michal, Aug 28, 2026: this family "
        f"registered before the price was corrected). Expected Total here uses the price they actually agreed to.")

# Everything else: default to the generic sibling-discount total (Annual) or Seminar Roster Participant Fee
# (Seminar) for whichever payer/signup combos actually show up in the transactions, in the order first seen.
seen = set()
combos = []
expected_map = {}
combo_lookup_email = {}  # (raw payer email, signup) -> roster email actually used to match (see note below)
# Added Dec 11, 2026, per Michal's review: a Signups row is keyed by the payer email of the family's FIRST payment
# for that signup. A later payment from a different email (the other parent, or a mistyped address on a manually
# keyed charge -- e.g. Ronit Grofman's catch-up payment came in as "rgofman@gmail.com") used to start a second
# row for the same family with the full Expected Total repeated on it. Such a payment is now counted on the
# family's existing row instead: matched by family (any email the family has on file) or, for a payer who isn't
# on any roster any more (a fully withdrawn family), by payer name. The row's formulas add up every email merged
# into it, and its Notes say which.
_combo_email_for = {}                    # (raw payer email, signup) -> the Signups row email it is counted under
combo_extra_emails = defaultdict(list)   # (row email, signup) -> other payer emails counted on that row
_combo_by_family = {}                    # (any family email, signup) -> row email
_combo_by_name = {}                      # (payer name, signup) -> row email -- only for payers on no roster
for row in tx_rows:
    signup = row[2]
    if signup == STORE or signup in CHAPERONE_EVENT_OF:
        continue  # not a signup fee -- shown on Transactions, not tracked on Signups
    email = row[5]
    # The roster email actually used to match this payment to a family (may differ from the payer's raw email
    # via the name fallback above, e.g. Sharon Blumenkranz paying from a work email) -- used for family-total /
    # note lookups below, while `email` (the raw payer email) stays what's shown on the Signups tab and what
    # the live COUNTIFS/SUMIFS formulas there match against Transactions, so those formulas keep working.
    lookup_email = resolved_email.get(row[8], email)
    _row_email = _combo_email_for.get((email, signup))
    if _row_email is None:
        _payer_key = KNOWN_PAYER_NAME_ALIASES.get((row[4] or "").strip().lower(), (row[4] or "").strip().lower())
        _fam = _family_emails_of(lookup_email) | {lookup_email, email}
        _row_email = next((_combo_by_family[(_e, signup)] for _e in sorted(_fam) if (_e, signup) in _combo_by_family), None)
        if _row_email is None and not row[9] and _payer_key:
            _row_email = _combo_by_name.get((_payer_key, signup))
        if _row_email is None:
            _row_email = email
        _combo_email_for[(email, signup)] = _row_email
        for _e in _fam:
            _combo_by_family.setdefault((_e, signup), _row_email)
        if _payer_key and not row[9]:
            _combo_by_name.setdefault((_payer_key, signup), _row_email)
        if _row_email != email:
            combo_extra_emails[(_row_email, signup)].append(email)
    if _row_email != email:
        seen.add((email, signup))
        email = _row_email  # from here on this payment belongs to the family's existing row
    key = (email, signup)
    combo_lookup_email.setdefault(key, lookup_email)
    if key not in seen:
        seen.add(key)
        if lookup_email != email:
            seen.add((lookup_email, signup))  # so the "registered but not yet paid" check below recognizes this family as paid
        combos.append({"name": row[4], "email": email, "signup": signup, "matched": row[9]})
    if key in expected_map:
        continue
    if (lookup_email, signup) in scholarship_expected:
        expected_map[key] = scholarship_expected[(lookup_email, signup)]
    elif key in SPECIAL_NOTES:
        expected_map[key] = SPECIAL_NOTES[key]
    elif signup == ANNUAL:
        exp = annual_family_total(lookup_email)
        expected_map[key] = ((exp, sibling_note(lookup_email)) if exp is not None
                              else (None, "No clean match to the sibling-discount pricing table (more kids than the table covers, or none on the Roster tab) -- please confirm the agreed total."))
    elif signup == SEMINAR:
        exp = seminar_family_fee.get(lookup_email)
        expected_map[key] = ((exp, seminar_note(lookup_email)) if exp else
                              (None, "No matching entry on the Seminar Roster tab for this email -- please confirm the agreed total."))
    elif signup == YOM_TZOFE:
        exp = yomtzofe_family_fee.get(lookup_email)
        expected_map[key] = ((exp, yomtzofe_note(lookup_email)) if exp else
                              (None, "No matching entry on the Yom Tzofe Roster tab for this email -- please confirm the agreed total."))
    elif signup == TET_CAMP:
        exp = tetcamp_family_fee.get(lookup_email)
        expected_map[key] = ((exp, tetcamp_note(lookup_email)) if exp else
                              (None, "No matching entry on the Tet Camp Roster tab for this email -- please confirm the agreed total."))
    elif signup == WINTER_CAMP:
        exp = winter_camp_family_fee.get(lookup_email)
        expected_map[key] = ((exp, winter_camp_note(lookup_email)) if exp else
                              (None, "No matching entry on the Winter Camp Roster tab for this email -- please confirm the agreed total."))
    elif signup == MIDYEAR_SEMINAR:
        exp = midyear_family_fee.get(lookup_email)
        expected_map[key] = ((exp, midyear_note(lookup_email)) if exp else
                              (None, "No matching entry on the Mid-Year Seminar Roster tab for this email -- please confirm the agreed total."))
    else:  # SHACHBAG_CAMP
        exp = shachbag_family_fee.get(lookup_email)
        expected_map[key] = ((exp, shachbag_note(lookup_email)) if exp else
                              (None, "No matching entry on the Shachbag Camp Roster tab for this email (or name -- see Read Me on why email alone often won't match here) -- please confirm the agreed total ($1,030/participant, flat)."))

# Added Nov 28, 2026, per Michal: every "registered but not yet paid" backfill loop below (one per camp/
# signup) used to decide a family was unpaid purely by checking whether a transaction's raw payer email (or,
# for a name-based match, the ONE roster email that match resolved to) was in `seen`. That breaks whenever the
# same family's kids each have a DIFFERENT email on the roster sheet -- very common on Shachbag Camp, where
# "Email" is often the CAMPER's own personal address rather than a shared parent email, and it happened on
# Winter Camp too. A payment correctly matched and shown as "Paid in full"/"In progress" for one sibling, under
# one email, didn't stop a second, phantom "Not yet paid" row from being generated for the OTHER sibling (or
# even the same kid under a second email on file) -- because that roster row's own email was never the one
# recorded in `seen`. Found Nov 28, 2026 after Michal asked why 59 Shachbag Camp families showed as unpaid: every
# single one already had a real payment on file under a different email than the one on their roster row. Fixed
# by tracking, per signup, every individual child name+grade string already covered by an actual matched
# transaction (combos' own "matched" field, which is what's shown on the Signups tab and is the same label
# format every email_to_*_kids dict uses) -- regardless of which email the payment came in under -- and having
# each backfill loop below skip a roster row whose child already appears there, in addition to its existing
# email-based check.
paid_children_by_signup = defaultdict(set)
for _combo in combos:
    for _kid in _combo["matched"].split("; "):
        _kid = _kid.strip()
        if _kid:
            paid_children_by_signup[_combo["signup"]].add(_kid)

# BUILD_DATE is set once at the top of the script (see above) -- reused here for the "how long has this been
# unpaid" check below.

# Earliest registration timestamp per family, for the "how long has this been unpaid" note below.
family_earliest_reg = {}
for srow in seminar_roster_rows:
    key = (srow["Parent 1 Email"].strip().lower().replace("\\_", "_")
           or srow["Parent 2 Email"].strip().lower().replace("\\_", "_"))
    if not key:
        continue
    try:
        reg_dt = datetime.strptime(srow["Registration Date"], "%Y-%m-%d %H:%M")
    except ValueError:
        continue
    if key not in family_earliest_reg or reg_dt < family_earliest_reg[key]:
        family_earliest_reg[key] = reg_dt

n_no_payment = 0
seen_seminar_family = set()
for srow in seminar_roster_rows:
    p1 = srow["Parent 1 Email"].strip().lower().replace("\\_", "_")
    p2 = srow["Parent 2 Email"].strip().lower().replace("\\_", "_")
    key = p1 or p2
    if not key or key in seen_seminar_family:
        continue
    seen_seminar_family.add(key)
    kids = dedupe(email_to_seminar_kids.get(key, []))
    # A payment may have come in under EITHER parent's email, not just the canonical key above --
    # check both before treating this family as unpaid (see the seminar_family_fee note above). Also check by
    # child name (see paid_children_by_signup note above) in case the payment resolved to neither email on file.
    if (_family_seen(key, SEMINAR) or (key, SEMINAR) in seen or (p1 and (p1, SEMINAR) in seen) or (p2 and (p2, SEMINAR) in seen)
            or (kids and all(k in paid_children_by_signup[SEMINAR] for k in kids))):
        continue  # already has at least one payment logged
    seen.add((key, SEMINAR))
    payer_name = srow["Parent 1 Contact Name"] or srow["Parent 2 Contact Name"]
    combos.append({"name": payer_name, "email": key, "signup": SEMINAR, "matched": "; ".join(kids)})
    reg_dt = family_earliest_reg.get(key)
    hours_ago = (BUILD_DATE - reg_dt).total_seconds() / 3600 if reg_dt else None
    if hours_ago is not None and hours_ago <= 24:
        recency = (f"Registered {reg_dt:%b %d, %I:%M %p} -- only {hours_ago:.0f} hours ago, so this may just be the normal "
                   f"overnight gap before the first installment processes, not a real non-payment.")
    elif reg_dt:
        recency = f"Registered {reg_dt:%b %d, %I:%M %p} -- {hours_ago/24:.1f} days ago with nothing paid, so probably worth a nudge."
    else:
        recency = "Registration date unavailable."
    if (key, SEMINAR) in scholarship_expected:
        exp, sch_note = scholarship_expected[(key, SEMINAR)]
        note = f"{sch_note} No payment logged yet. {recency}"
    else:
        exp = seminar_family_fee.get(key)
        note = f"Registered on the Seminar Roster ({'; '.join(kids)}, ${exp:.2f}) but no payment logged yet. {recency}"
    expected_map[(key, SEMINAR)] = (exp, note)
    n_no_payment += 1
print("seminar signups added with no payment yet:", n_no_payment)

# Same "registered but not yet paid" backfill, for Yom Tzofe -- added Oct 5, 2026. Simpler than Seminar's version
# since there's only one parent-email column to check (Parent 1 Email, falling back to the registrant's own
# Email) and no grade restriction. Scholarships ARE checked below (added later the same day, per Michal), same
# pattern as the Seminar loop above.
_yomtzofe_family_earliest_reg = {}
for yrow in yomtzofe_roster_rows:
    key = (yrow["Parent 1 Email"].strip().lower().replace("\\_", "_")
           or yrow["Email"].strip().lower().replace("\\_", "_"))
    if not key:
        continue
    try:
        reg_dt = datetime.strptime(yrow["Registration Date"], "%Y-%m-%d %H:%M")
    except ValueError:
        continue
    if key not in _yomtzofe_family_earliest_reg or reg_dt < _yomtzofe_family_earliest_reg[key]:
        _yomtzofe_family_earliest_reg[key] = reg_dt

n_no_payment_yomtzofe = 0
seen_yomtzofe_family = set()
for yrow in yomtzofe_roster_rows:
    p1 = yrow["Parent 1 Email"].strip().lower().replace("\\_", "_")
    pe = yrow["Email"].strip().lower().replace("\\_", "_")
    key = p1 or pe
    if not key or key in seen_yomtzofe_family:
        continue
    seen_yomtzofe_family.add(key)
    kids = dedupe(email_to_yomtzofe_kids.get(key, []))
    # A payment may have come in under either the parent's email or the registrant's own email -- check both
    # before treating this family as unpaid (same idea as the Seminar loop above). Also check by child name
    # (see paid_children_by_signup note above) in case the payment resolved to neither email on file.
    if (_family_seen(key, YOM_TZOFE) or (key, YOM_TZOFE) in seen or (p1 and (p1, YOM_TZOFE) in seen) or (pe and (pe, YOM_TZOFE) in seen)
            or (kids and all(k in paid_children_by_signup[YOM_TZOFE] for k in kids))):
        continue  # already has at least one payment logged
    seen.add((key, YOM_TZOFE))
    payer_name = yrow["Parent 1 Contact Name"] or yrow["Participant Name"]
    combos.append({"name": payer_name, "email": key, "signup": YOM_TZOFE, "matched": "; ".join(kids)})
    reg_dt = _yomtzofe_family_earliest_reg.get(key)
    hours_ago = (BUILD_DATE - reg_dt).total_seconds() / 3600 if reg_dt else None
    if hours_ago is not None and hours_ago <= 24:
        recency = (f"Registered {reg_dt:%b %d, %I:%M %p} -- only {hours_ago:.0f} hours ago, so this may just be the normal "
                   f"overnight gap before payment processes, not a real non-payment.")
    elif reg_dt:
        recency = f"Registered {reg_dt:%b %d, %I:%M %p} -- {hours_ago/24:.1f} days ago with nothing paid, so probably worth a nudge."
    else:
        recency = "Registration date unavailable."
    if (key, YOM_TZOFE) in scholarship_expected:
        # Added Oct 5, 2026, per Michal -- she added a Yom Tzofe scholarship section to the Scholarships sheet,
        # so a registered-but-unpaid family here might be a scholarship family owing a reduced amount, not the
        # full $95/kid flat fee (same pattern as the Seminar version of this loop above).
        exp, sch_note = scholarship_expected[(key, YOM_TZOFE)]
        note = f"{sch_note} No payment logged yet. {recency}"
    else:
        exp = yomtzofe_family_fee.get(key)
        note = f"Registered on the Yom Tzofe Roster ({'; '.join(kids)}, ${exp:.2f}) but no payment logged yet. {recency}"
    expected_map[(key, YOM_TZOFE)] = (exp, note)
    n_no_payment_yomtzofe += 1
print("yom tzofe signups added with no payment yet:", n_no_payment_yomtzofe)

# Same "registered but not yet paid" backfill, for Tet Camp -- added Nov 3, 2026. Identical shape to the Yom
# Tzofe version just above (one parent-email column, falling back to the registrant's own Email). Currently a
# no-op (tetcamp_roster_rows is empty) until the "Tet Camp for payments" sheet exists -- see Read Me -- but
# ready to start working the moment it does, with no further code changes needed.
_tetcamp_family_earliest_reg = {}
for trow in tetcamp_roster_rows:
    key = (trow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
           or trow.get("Email", "").strip().lower().replace("\\_", "_"))
    if not key:
        continue
    try:
        reg_dt = datetime.strptime(trow["Registration Date"], "%Y-%m-%d %H:%M")
    except (ValueError, KeyError):
        continue
    if key not in _tetcamp_family_earliest_reg or reg_dt < _tetcamp_family_earliest_reg[key]:
        _tetcamp_family_earliest_reg[key] = reg_dt

n_no_payment_tetcamp = 0
seen_tetcamp_family = set()
for trow in tetcamp_roster_rows:
    p1 = trow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
    pe = trow.get("Email", "").strip().lower().replace("\\_", "_")
    key = p1 or pe
    if not key or key in seen_tetcamp_family:
        continue
    seen_tetcamp_family.add(key)
    kids = dedupe(email_to_tetcamp_kids.get(key, []))
    # A payment may have come in under either the parent's email or the registrant's own email -- check both
    # before treating this family as unpaid (same idea as the Yom Tzofe loop above). Also check by child name
    # (see paid_children_by_signup note above) in case the payment resolved to neither email on file.
    if (_family_seen(key, TET_CAMP) or (key, TET_CAMP) in seen or (p1 and (p1, TET_CAMP) in seen) or (pe and (pe, TET_CAMP) in seen)
            or (kids and all(k in paid_children_by_signup[TET_CAMP] for k in kids))):
        continue  # already has at least one payment logged
    seen.add((key, TET_CAMP))
    payer_name = trow.get("Parent 1 Contact Name") or trow["Participant Name"]
    combos.append({"name": payer_name, "email": key, "signup": TET_CAMP, "matched": "; ".join(kids)})
    reg_dt = _tetcamp_family_earliest_reg.get(key)
    hours_ago = (BUILD_DATE - reg_dt).total_seconds() / 3600 if reg_dt else None
    if hours_ago is not None and hours_ago <= 24:
        recency = (f"Registered {reg_dt:%b %d, %I:%M %p} -- only {hours_ago:.0f} hours ago, so this may just be the normal "
                   f"overnight gap before payment processes, not a real non-payment.")
    elif reg_dt:
        recency = f"Registered {reg_dt:%b %d, %I:%M %p} -- {hours_ago/24:.1f} days ago with nothing paid, so probably worth a nudge."
    else:
        recency = "Registration date unavailable."
    if (key, TET_CAMP) in scholarship_expected:
        exp, sch_note = scholarship_expected[(key, TET_CAMP)]
        note = f"{sch_note} No payment logged yet. {recency}"
    else:
        exp = tetcamp_family_fee.get(key)
        note = f"Registered on the Tet Camp Roster ({'; '.join(kids)}, ${exp:.2f}) but no payment logged yet. {recency}"
    expected_map[(key, TET_CAMP)] = (exp, note)
    n_no_payment_tetcamp += 1
print("tet camp signups added with no payment yet:", n_no_payment_tetcamp)

# Same "registered but not yet paid" backfill for the Mid-Year Seminar (added Dec 17, 2026) -- Tet Camp's, renamed.
_midyear_family_earliest_reg = {}
for mrow in midyear_roster_rows:
    key = (mrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
           or mrow.get("Email", "").strip().lower().replace("\\_", "_"))
    if not key:
        continue
    try:
        reg_dt = datetime.strptime(mrow["Registration Date"], "%Y-%m-%d %H:%M")
    except (ValueError, KeyError):
        continue
    if key not in _midyear_family_earliest_reg or reg_dt < _midyear_family_earliest_reg[key]:
        _midyear_family_earliest_reg[key] = reg_dt

n_no_payment_midyear = 0
seen_midyear_family = set()
for mrow in midyear_roster_rows:
    p1 = mrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
    pe = mrow.get("Email", "").strip().lower().replace("\\_", "_")
    key = p1 or pe
    if not key or key in seen_midyear_family:
        continue
    seen_midyear_family.add(key)
    kids = dedupe(email_to_midyear_kids.get(key, []))
    if (_family_seen(key, MIDYEAR_SEMINAR) or (key, MIDYEAR_SEMINAR) in seen or (p1 and (p1, MIDYEAR_SEMINAR) in seen) or (pe and (pe, MIDYEAR_SEMINAR) in seen)
            or (kids and all(k in paid_children_by_signup[MIDYEAR_SEMINAR] for k in kids))):
        continue  # already has at least one payment logged
    seen.add((key, MIDYEAR_SEMINAR))
    payer_name = mrow.get("Parent 1 Contact Name") or mrow["Participant Name"]
    combos.append({"name": payer_name, "email": key, "signup": MIDYEAR_SEMINAR, "matched": "; ".join(kids)})
    reg_dt = _midyear_family_earliest_reg.get(key)
    hours_ago = (BUILD_DATE - reg_dt).total_seconds() / 3600 if reg_dt else None
    if hours_ago is not None and hours_ago <= 24:
        recency = (f"Registered {reg_dt:%b %d, %I:%M %p} -- only {hours_ago:.0f} hours ago, so this may just be the normal "
                   f"overnight gap before payment processes, not a real non-payment.")
    elif reg_dt:
        recency = f"Registered {reg_dt:%b %d, %I:%M %p} -- {hours_ago/24:.1f} days ago with nothing paid, so probably worth a nudge."
    else:
        recency = "Registration date unavailable."
    if (key, MIDYEAR_SEMINAR) in scholarship_expected:
        exp, sch_note = scholarship_expected[(key, MIDYEAR_SEMINAR)]
        note = f"{sch_note} No payment logged yet. {recency}"
    else:
        exp = midyear_family_fee.get(key)
        note = f"Registered on the Mid-Year Seminar Roster ({'; '.join(kids)}, ${exp:.2f}) but no payment logged yet. {recency}"
    expected_map[(key, MIDYEAR_SEMINAR)] = (exp, note)
    n_no_payment_midyear += 1
print("mid-year seminar signups added with no payment yet:", n_no_payment_midyear)

# Same "registered but not yet paid" backfill, for Winter Camp -- added Nov 11, 2026. Identical shape to the
# Tet Camp version just above (one parent-email column, falling back to the registrant's own Email) -- the only
# difference is the fee lookup itself (winter_camp_family_fee, grade-tiered) rather than a flat per-kid
# constant, which is already handled transparently since winter_camp_family_fee is keyed by email exactly like
# tetcamp_family_fee. Currently a no-op (winter_camp_roster_rows is empty) until the "Winter Camp for payments"
# sheet exists -- see Read Me -- but ready to start working the moment it does, with no further code changes
# needed.
_winter_camp_family_earliest_reg = {}
for wrow in winter_camp_roster_rows:
    key = (wrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
           or wrow.get("Email", "").strip().lower().replace("\\_", "_"))
    if not key:
        continue
    try:
        reg_dt = datetime.strptime(wrow["Registration Date"], "%Y-%m-%d %H:%M")
    except (ValueError, KeyError):
        continue
    if key not in _winter_camp_family_earliest_reg or reg_dt < _winter_camp_family_earliest_reg[key]:
        _winter_camp_family_earliest_reg[key] = reg_dt

n_no_payment_winter_camp = 0
seen_winter_camp_family = set()
for wrow in winter_camp_roster_rows:
    p1 = wrow.get("Parent 1 Email", "").strip().lower().replace("\\_", "_")
    pe = wrow.get("Email", "").strip().lower().replace("\\_", "_")
    key = p1 or pe
    if not key or key in seen_winter_camp_family:
        continue
    seen_winter_camp_family.add(key)
    kids = dedupe(email_to_winter_camp_kids.get(key, []))
    # A payment may have come in under either the parent's email or the registrant's own email -- check both
    # before treating this family as unpaid (same idea as the Tet Camp loop above). Also check by child name
    # (see paid_children_by_signup note above) in case the payment resolved to neither email on file -- this is
    # the case that was missing Nov 11-28, 2026 and generated phantom "Not yet paid" rows for Wiser/Maya,
    # Polak/Danielle, the Mellers, Gusel/Joshua+Jacob, Barel/Ziv, and Deutsch/Eden.
    if (_family_seen(key, WINTER_CAMP) or (key, WINTER_CAMP) in seen or (p1 and (p1, WINTER_CAMP) in seen) or (pe and (pe, WINTER_CAMP) in seen)
            or (kids and all(k in paid_children_by_signup[WINTER_CAMP] for k in kids))):
        continue  # already has at least one payment logged
    seen.add((key, WINTER_CAMP))
    payer_name = wrow.get("Parent 1 Contact Name") or wrow["Participant Name"]
    combos.append({"name": payer_name, "email": key, "signup": WINTER_CAMP, "matched": "; ".join(kids)})
    reg_dt = _winter_camp_family_earliest_reg.get(key)
    hours_ago = (BUILD_DATE - reg_dt).total_seconds() / 3600 if reg_dt else None
    if hours_ago is not None and hours_ago <= 24:
        recency = (f"Registered {reg_dt:%b %d, %I:%M %p} -- only {hours_ago:.0f} hours ago, so this may just be the normal "
                   f"overnight gap before payment processes, not a real non-payment.")
    elif reg_dt:
        recency = f"Registered {reg_dt:%b %d, %I:%M %p} -- {hours_ago/24:.1f} days ago with nothing paid, so probably worth a nudge."
    else:
        recency = "Registration date unavailable."
    if (key, WINTER_CAMP) in scholarship_expected:
        exp, sch_note = scholarship_expected[(key, WINTER_CAMP)]
        note = f"{sch_note} No payment logged yet. {recency}"
    else:
        exp = winter_camp_family_fee.get(key)
        note = f"Registered on the Winter Camp Roster ({'; '.join(kids)}, ${exp:.2f}) but no payment logged yet. {recency}"
    expected_map[(key, WINTER_CAMP)] = (exp, note)
    n_no_payment_winter_camp += 1
print("winter camp signups added with no payment yet:", n_no_payment_winter_camp)

# Same "registered but not yet paid" backfill, for Shachbag Camp -- added Nov 18, 2026, now that the real
# sheet is live. Keyed off the sheet's one "Email" column -- see the roster-tab note above on why that's not
# reliably the billing email, but it's exactly the same value name_to_shachbag_family_key's alias path resolves
# a real payment down to, so "already paid" detection below still lines up correctly.
_shachbag_family_earliest_reg = {}
for hrow in shachbag_roster_rows:
    key = hrow.get("Email", "").strip().lower().replace("\\_", "_")
    if not key:
        continue
    try:
        reg_dt = datetime.strptime(hrow["Registration Date"], "%Y-%m-%d %H:%M")
    except (ValueError, KeyError):
        continue
    if key not in _shachbag_family_earliest_reg or reg_dt < _shachbag_family_earliest_reg[key]:
        _shachbag_family_earliest_reg[key] = reg_dt

n_no_payment_shachbag = 0
seen_shachbag_family = set()
for hrow in shachbag_roster_rows:
    key = hrow.get("Email", "").strip().lower().replace("\\_", "_")
    if not key or key in seen_shachbag_family:
        continue
    seen_shachbag_family.add(key)
    kids = dedupe(email_to_shachbag_kids.get(key, []))
    # Also check by child name (see paid_children_by_signup note above), not just this roster row's own raw
    # email -- this is the check that was missing through Nov 28, 2026 and generated 59 phantom "Not yet paid"
    # rows here, one for nearly every family on the roster: Shachbag Camp's "Email" column is very often the
    # CAMPER's own personal address (set per child, so siblings each have a different one) rather than a shared
    # parent email, so the raw email on this specific roster row essentially never matched the email the actual
    # payment resolved to, even though that payment genuinely covered this same kid.
    if _family_seen(key, SHACHBAG_CAMP) or (key, SHACHBAG_CAMP) in seen or (kids and all(k in paid_children_by_signup[SHACHBAG_CAMP] for k in kids)):
        continue  # already has at least one payment logged
    seen.add((key, SHACHBAG_CAMP))
    payer_name = hrow.get("Registered by Participant Name") or hrow["Participant Name"]
    combos.append({"name": payer_name, "email": key, "signup": SHACHBAG_CAMP, "matched": "; ".join(kids)})
    reg_dt = _shachbag_family_earliest_reg.get(key)
    hours_ago = (BUILD_DATE - reg_dt).total_seconds() / 3600 if reg_dt else None
    if hours_ago is not None and hours_ago <= 24:
        recency = (f"Registered {reg_dt:%b %d, %I:%M %p} -- only {hours_ago:.0f} hours ago, so this may just be the normal "
                   f"overnight gap before payment processes, not a real non-payment.")
    elif reg_dt:
        recency = f"Registered {reg_dt:%b %d, %I:%M %p} -- {hours_ago/24:.1f} days ago with nothing paid, so probably worth a nudge."
    else:
        recency = "Registration date unavailable."
    if (key, SHACHBAG_CAMP) in scholarship_expected:
        exp, sch_note = scholarship_expected[(key, SHACHBAG_CAMP)]
        note = f"{sch_note} No payment logged yet. {recency}"
    else:
        exp = shachbag_family_fee.get(key)
        note = f"Registered on the Shachbag Camp Roster ({'; '.join(kids)}, ${exp:.2f}) but no payment logged yet. {recency}"
    expected_map[(key, SHACHBAG_CAMP)] = (exp, note)
    n_no_payment_shachbag += 1
print("shachbag camp signups added with no payment yet:", n_no_payment_shachbag)

# Backfill Annual rows for scholarship families that haven't made any Annual payment yet -- same idea as the
# Seminar "not yet paid" loop above, but scoped to scholarship families only (Bug found Aug 28, 2026: Lilach Vos
# has a 100% Annual scholarship, $0 due, but had never made an Annual payment, so no Annual row existed for her
# at all -- no "$0 due" confirmation anywhere). Not extended to the full Annual roster the way Seminar is, since
# doing that for all ~150 families would bury the sheet in early-season "hasn't paid yet" noise for families
# simply not yet due -- that's still a documented open gap, see Read Me.
n_no_payment_annual_scholarship = 0
for s in scholarships:
    if s["status"] != "Registered" or s["event"] != ANNUAL:
        continue
    kids_list = s["kids"].split("; ") if s["kids"] else []
    aliases = _family_alias_emails(kids_list, ANNUAL)
    if any((a, ANNUAL) in seen for a in aliases) or any(_family_seen(a, ANNUAL) for a in aliases):
        continue  # already has at least one Annual payment logged
    key = next(iter(sorted(aliases)), None)  # sorted (Dec 11, 2026) so the email shown doesn't change run to run
    if not key:
        continue
    seen.add((key, ANNUAL))
    exp, sch_note = scholarship_expected[(key, ANNUAL)]
    combos.append({"name": s["name"], "email": key, "signup": ANNUAL, "matched": s["kids"]})
    expected_map[(key, ANNUAL)] = (exp, f"{sch_note} No Annual payment logged yet.")
    n_no_payment_annual_scholarship += 1
print("annual scholarship signups added with no payment yet:", n_no_payment_annual_scholarship)

ws = wb.create_sheet("Signups")
ws["A1"] = ("One row per family + signup -- including Seminar families with a confirmed signup but no payment logged yet "
              "Status \"Not yet paid\"). # Payments, Total Paid, and Donations Included all update automatically from the "
            "Transactions tab as new receipts are added there (Total Paid excludes any amount logged as a Donation "
            "Add-on). Fill in the yellow Expected Total cells. Total Installments works the same way as Expected Total: "
            "yellow = confirmed by you or the family; blue = Claude's algorithmic estimate from the payment pattern "
            "(see Read Me) -- worth a sanity check, not guaranteed.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:L1")
ws.row_dimensions[1].height = 28

# Total Installments a family agreed to for a signup. Two tiers, shown with different fills:
#  1) confirmed_installments (yellow) -- a family/Michal actually said so. Highest confidence.
#  2) estimated_installments (blue) -- inferred algorithmically (Michal, Aug 28, 2026: figure it out "from the total
#     and what is already paid, removing any donation and calculating in discounts"). For a family still
#     mid-payment, checks whether what they've paid so far (in gross dollars, including any embedded donation)
#     divides evenly into their full agreed total (Expected Total -- already net of any scholarship discount --
#     plus any known embedded donation) for some small number of equal installments. Only kept when the fit is
#     tight (within a couple cents); otherwise left blank rather than guessed at.
confirmed_installments = {
    ("yaelhal@gmail.com", SEMINAR): 3,  # Brutman/Yonatan -- confirmed by Michal, Aug 23, 2026 (~$123.33 x 3 = $370)
}

_gross_paid_by_combo = defaultdict(float)  # (raw payer email, signup) -> total $ actually charged so far
_n_paid_by_combo = defaultdict(int)
for _row in tx_rows:
    _signup = _row[2]
    if _signup == STORE or _signup in CHAPERONE_EVENT_OF:
        continue
    _ckey = (_combo_email_for.get((_row[5], _signup), _row[5]), _signup)
    _gross_paid_by_combo[_ckey] += _row[3]
    _n_paid_by_combo[_ckey] += 1

estimated_installments = {}  # (raw payer email, signup) -> n
for _combo in combos:
    _ckey = (_combo["email"], _combo["signup"])
    if _ckey in confirmed_installments:
        continue
    _exp, _ = expected_map.get(_ckey, (None, ""))
    if _exp is None or _exp <= 0:
        continue
    _lookup_email = combo_lookup_email.get(_ckey, _combo["email"])
    _donation_amt = 0.0
    if _combo["signup"] == SEMINAR and _lookup_email in seminar_family_donation:
        _donation_amt = seminar_family_donation[_lookup_email][0]
    _gross_expected = _exp + _donation_amt
    _gross_paid = _gross_paid_by_combo.get(_ckey, 0.0)
    _n_paid = _n_paid_by_combo.get(_ckey, 0)
    if _n_paid == 0 or _gross_paid <= 0 or _gross_paid >= _gross_expected - 0.01:
        continue  # nothing paid yet, or already fully/over paid -- nothing to infer
    for _n in range(_n_paid + 1, 13):  # smallest plausible count of EQUAL installments beyond what's paid so far
        _per_installment = _gross_expected / _n
        if abs(_gross_paid - _n_paid * _per_installment) <= max(0.02, 0.01 * _n_paid):
            estimated_installments[_ckey] = _n
            break

print("installment counts: confirmed", len(confirmed_installments), "| estimated", len(estimated_installments))

headers = ["Payer Name", "Payer Email", "Matched Child(ren)", "Signup", "# Payments", "Total Installments\n(if known)",
           "Total Paid\n(excl. donations)", "Donations\nIncluded", "Expected Total\n(enter manually)",
           "Remaining Balance", "Status", "Notes"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

for i, combo in enumerate(combos):
    rownum = 3 + i
    ws.cell(row=rownum, column=1, value=combo["name"])
    ws.cell(row=rownum, column=2, value=combo["email"])
    ws.cell(row=rownum, column=3, value=combo["matched"])
    ws.cell(row=rownum, column=4, value=combo["signup"])
    ckey = (combo["email"], combo["signup"])
    # Every payer email counted on this row: the row's own (column B) plus any merged into it (see
    # combo_extra_emails above). One COUNTIFS/SUMIFS term per email, added together.
    _email_refs = [f"B{rownum}"] + ['"' + _x.replace('"', '""') + '"' for _x in combo_extra_emails.get(ckey, [])]
    def _per_email(fn, value_col=None, _refs=_email_refs, _rn=rownum):
        _vc = f"Transactions!${value_col}$3:${value_col}${TX_LAST_ROW}," if value_col else ""
        return "=" + "+".join(f"{fn}({_vc}Transactions!$F$3:$F${TX_LAST_ROW},{_ref},Transactions!$C$3:$C${TX_LAST_ROW},D{_rn})"
                               for _ref in _refs)
    ws.cell(row=rownum, column=5, value=_per_email("COUNTIFS"))
    if ckey in confirmed_installments:
        install_cell = ws.cell(row=rownum, column=6, value=confirmed_installments[ckey])
        install_cell.fill = YELLOW_FILL
    elif ckey in estimated_installments:
        install_cell = ws.cell(row=rownum, column=6, value=estimated_installments[ckey])
        install_cell.fill = BLUE_FILL
    else:
        ws.cell(row=rownum, column=6, value=None)  # no fill -- nothing known or inferred for this row
    ws.cell(row=rownum, column=7, value=_per_email("SUMIFS", "N"))
    ws.cell(row=rownum, column=8, value=_per_email("SUMIFS", "M"))
    exp, note = expected_map.get(ckey, (None, "No clean match to known pricing -- please confirm the agreed total."))
    exp_cell = ws.cell(row=rownum, column=9, value=exp)
    exp_cell.fill = YELLOW_FILL
    ws.cell(row=rownum, column=10, value=f'=IF(I{rownum}="","",I{rownum}-G{rownum})')
    # Withdrawals override (added Oct 6, 2026, per Michal) -- a static Status value instead of the usual live
    # formula, for any family+signup logged on the Withdrawals helper sheet (see "Withdrawals, part 2" above).
    # Checked against BOTH the raw payer email and the resolved family email (combo_lookup_email), the same way
    # the "registered but not yet paid" backfills above treat the two as interchangeable for a given family.
    wov = (withdrawal_overrides.get((combo_lookup_email.get(ckey, combo["email"]), combo["signup"]))
           or withdrawal_overrides.get(ckey))
    if wov:
        status_override = ("Refund + Adjusted (withdrawal)" if (wov["is_refund"] and wov["is_adjust"])
                            else "Refund (withdrawal)" if wov["is_refund"] else "Adjusted (withdrawal)")
        ws.cell(row=rownum, column=11, value=status_override)
    else:
        # Dec 11, 2026, per Michal's review: a family that has paid MORE than expected (by over $1 -- installment
        # rounding leaves a cent or two) used to read "Paid in full", identical to an exact payment. It means a
        # counted payment that shouldn't be, an Expected Total that's too low, an unrecorded donation, or a real
        # overpayment -- all worth a look, so it gets its own status.
        ws.cell(row=rownum, column=11, value=(f'=IF(I{rownum}="","Enter expected total",'
                                               f'IF(J{rownum}<-1,"Overpaid -- check",'
                                               f'IF(I{rownum}<=0,"Paid in full",'
                                               f'IF(G{rownum}=0,"Not yet paid",'
                                               f'IF(J{rownum}<=0,"Paid in full","In progress (installment plan)")))))'))
    if ckey in estimated_installments:
        note = (f"Estimated {estimated_installments[ckey]} total installments (blue cell) -- what's been paid so far "
                f"divides evenly into the full agreed amount for that count; not confirmed by the family, just a "
                f"pattern match. {note}")
    if wov:
        note = " | ".join(wov["notes"]) + (" " + note if note else "")
    if combo_extra_emails.get(ckey):
        note = ((note + " ") if note else "") + ("Also counts payments made from " + ", ".join(combo_extra_emails[ckey])
                                                 + " (same family, different payer email).")
    ws.cell(row=rownum, column=12, value=note)
    for c in range(1, 13):
        cell = ws.cell(row=rownum, column=c)
        cell.font = BODY_FONT
        cell.border = BORDER
        cell.alignment = Alignment(vertical="center", wrap_text=(c in (3, 12)))
    ws.cell(row=rownum, column=7).number_format = CURRENCY
    ws.cell(row=rownum, column=8).number_format = CURRENCY
    ws.cell(row=rownum, column=9).number_format = CURRENCY
    ws.cell(row=rownum, column=10).number_format = CURRENCY

last_row = 2 + len(combos)
SIGNUPS_LAST_ROW = last_row  # kept under its own name -- plain `last_row` is reused as scratch by later sheets below,
                                # but the Dashboard tab still needs this exact value to reference the Signups tab correctly.
ws.freeze_panes = "A3"
autofit(ws, [20, 26, 34, 40, 10, 14, 15, 12, 15, 15, 24, 46])
ws.row_dimensions[2].height = 30
ws.auto_filter.ref = f"A2:L{last_row}"

# Conditional formatting on Status column
from openpyxl.formatting.rule import CellIsRule, FormulaRule
ws.conditional_formatting.add(
    f"K3:K{last_row}",
    FormulaRule(formula=[f'$K3="Paid in full"'], fill=GREEN_FILL)
)
ws.conditional_formatting.add(
    f"K3:K{last_row}",
    FormulaRule(formula=[f'OR($K3="Enter expected total",$K3="Overpaid -- check")'], fill=ORANGE_FILL)
)
ws.conditional_formatting.add(
    f"K3:K{last_row}",
    FormulaRule(formula=[f'!$K3="Not yet paid"'], fill=RED_FILL)
)
ws.conditional_formatting.add(
    f"K3:K{last_row}",
    FormulaRule(formula=[f'$K3="In progress (installment plan)"'], fill=YELLOW_FILL)
)
# Withdrawal-driven statuses (added Oct 6, 2026, per Michal) -- see the Withdrawals override above.
ws.conditional_formatting.add(
    f"K3:K{last_row}",
    FormulaRule(formula=[f'OR($K3="Refund (withdrawal)",$K3="Adjusted (withdrawal)",$K3="Refund + Adjusted (withdrawal)")'],
                fill=PURPLE_FILL)
)

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("signups combos:", len(combos))

# =========================================================================
# SHEET: Scholarships
# =========================================================================
ws = wb.create_sheet("Scholarships")
ws["A1"] = ("One row per family + event scholarship, from the \"Scholarships 2026-2027\" sheet (Michal, Aug 28, 2026; a third "
            "section for Yom Tzofe was added Oct 5, 2026). \"Amount They'll Pay\" is already reflected as that family's Expected "
            "Total on the Signups tab. Rows marked \"Not yet registered\" have a scholarship on file but no matching kid on the "
            "Roster, Seminar Roster, or Yom Tzofe Roster yet for that event -- nothing to compute until they sign up. A Seminar "
            "scholarship for a family whose kids are all younger than 10th grade doesn't appear here at all (Seminar is grades "
            "10-12 only -- see Read Me).")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:I1")
ws.row_dimensions[1].height = 28

headers = ["Family (Parent Name)", "Event", "Discount", "Kids Covered", "# Kids", "Normal Price",
           "Scholarship Amount", "Amount They'll Pay", "Notes"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

EVENT_LABEL = {ANNUAL: "Annual Membership", SEMINAR: "Opening Seminar", YOM_TZOFE: "Yom Tzofe", TET_CAMP: "Tet Camp", WINTER_CAMP: "Winter Camp", SHACHBAG_CAMP: "Shachbag Camp", MIDYEAR_SEMINAR: "Mid-Year Seminar", STORE: "Tapuach Store checkout"}

# Sort each event section so registered/utilized families are grouped together first, with anything carrying a
# Notes comment (not yet registered, price unclear) pushed to the end of that section (Michal, Aug 28, 2026) --
# a stable sort, so the original relative order within each of those two groups is otherwise unchanged.
_event_order = {ANNUAL: 0, SEMINAR: 1, YOM_TZOFE: 2, TET_CAMP: 3, WINTER_CAMP: 4, SHACHBAG_CAMP: 5, MIDYEAR_SEMINAR: 6}
scholarships.sort(key=lambda s: (_event_order[s["event"]], s["status"] != "Registered"))

for i, s in enumerate(scholarships):
    rownum = 3 + i
    vals = [s["name"], EVENT_LABEL[s["event"]], s["disc_label"], s["kids"], s["n_kids"],
            s["pre_total"], s["scholarship_amt"], s["owes"], s["detail"]]
    body_row(ws, rownum, vals, len(vals), start_col=1)
    for col in (6, 7, 8):
        ws.cell(row=rownum, column=col).number_format = CURRENCY
    ws.cell(row=rownum, column=9).alignment = Alignment(vertical="center", wrap_text=True)
    if s["status"] != "Registered":
        for c in range(1, 10):
            ws.cell(row=rownum, column=c).fill = ORANGE_FILL

last_data_row = 2 + len(scholarships)
ws.freeze_panes = "A3"
autofit(ws, [22, 18, 10, 34, 8, 14, 16, 16, 50])
ws.auto_filter.ref = f"A2:I{last_data_row}"

trow = last_data_row + 2
ws.cell(row=trow, column=1, value="Totals").font = SECTION_FONT
trow += 1
for event in (ANNUAL, SEMINAR, YOM_TZOFE, TET_CAMP, WINTER_CAMP, SHACHBAG_CAMP, MIDYEAR_SEMINAR):
    matched = [s for s in scholarships if s["event"] == event and s["status"] == "Registered"]
    n_fam = len(matched)
    n_kids = sum(s["n_kids"] for s in matched)
    total_sch = sum(s["scholarship_amt"] for s in matched)
    total_owed = sum(s["owes"] for s in matched)
    label = ws.cell(row=trow, column=1,
                     value=f"{EVENT_LABEL[event]} -- {n_fam} scholarship famil{'y' if n_fam == 1 else 'ies'}, {n_kids} kid(s)")
    label.font = BOLD_FONT
    ws.cell(row=trow, column=6, value="Scholarship $ granted ->").font = BODY_FONT
    ws.cell(row=trow, column=7, value=total_sch).number_format = CURRENCY
    ws.cell(row=trow, column=7).font = BOLD_FONT
    ws.cell(row=trow, column=8, value=total_owed).number_format = CURRENCY
    ws.cell(row=trow, column=8).font = BOLD_FONT
    trow += 1
n_pending = sum(1 for s in scholarships if s["status"] != "Registered")
if n_pending:
    ws.cell(row=trow, column=1,
            value=f"{n_pending} scholarship row(s) not yet registered / unclear -- see Notes column above.").font = SUB_FONT

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("scholarship tab rows:", len(scholarships), "| not yet registered/unclear:", n_pending)

# =========================================================================
# SHEET: Withdrawals (added Oct 6, 2026, per Michal) -- one row per entry on her "Withdrawals for Payments
# tracker" helper sheet (data/withdrawals_refresh.csv, re-pulled fresh every run like Scholarships/Venmo signups
# -- not backed up to Drive, see STEP 0/STEP 8 in the scheduled task). "Refund Confirmed" is the actual
# Authorize.net credit receipt total found on the Transactions tab, not the logged "Refund Amount" Michal
# expected -- per Michal, Oct 6, 2026, go by the receipt, since a refund can be split across more than one
# credit and isn't reliably a flat amount off. "Updated Installment Amt" is informational only -- the new
# per-installment dollar figure Michal sets directly in Authorize.net for a remaining sibling's plan; it doesn't
# feed into any total here. Rows that couldn't be matched to a parent name on the relevant roster are shaded
# orange. See the Signups tab for the matching Status/Notes override on that family's row, where one exists.
# =========================================================================
ws = wb.create_sheet("Withdrawals")
ws["A1"] = ("One row per entry on the \"Withdrawals for Payments tracker\" helper sheet -- logged by Michal whenever a family "
            "withdraws a participant mid-season. \"Refund Confirmed\" is the actual Authorize.net credit receipt total found on "
            "the Transactions tab, not the logged \"Refund Amount\" Michal expected -- go by the receipt (don't assume a flat "
            "fee off). \"Updated Installment Amt\" is informational only (set directly in Authorize.net); it doesn't change any "
            "total here -- Expected Total on the Signups tab instead relies on the withdrawn participant being removed from the "
            "live Roster/Seminar Roster/Yom Tzofe Roster sheet. The matching Signups tab row's Status/Notes are updated too.")
ws["A1"].font = SUB_FONT
ws.merge_cells("A1:J1")
ws.row_dimensions[1].height = 42

headers = ["Date", "Parent Name", "Participant Name", "Event", "Refund Type",
           "Updated Installment Amt\n(per installment, info only)", "Refund Amount\n(logged/expected)",
           "Refund Confirmed\n(Authorize.net credits)", "Matched Family (email)", "Notes"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

withdrawals_tab_rows.sort(key=lambda w: w["date"])
for i, w in enumerate(withdrawals_tab_rows):
    rownum = 3 + i
    updated_install_val = None
    if w["updated_install_raw"]:
        try:
            updated_install_val = float(w["updated_install_raw"].replace("$", "").replace(",", ""))
        except ValueError:
            updated_install_val = w["updated_install_raw"]  # leave as text rather than erroring on something unparseable
    vals = [w["date"].strftime("%Y-%m-%d"), w["parent_name"], w["participant_name"], EVENT_LABEL[w["signup"]],
            w["refund_type_raw"].title(), updated_install_val, w["refund_amt_expected"], w["credit_amt_found"],
            w["matched_email"] or "(no match)", w["note"]]
    body_row(ws, rownum, vals, len(vals), start_col=1)
    for col in (6, 7, 8):
        ws.cell(row=rownum, column=col).number_format = CURRENCY
    ws.cell(row=rownum, column=10).alignment = Alignment(vertical="center", wrap_text=True)
    if not w["matched_email"]:
        for c in range(1, 11):
            ws.cell(row=rownum, column=c).fill = ORANGE_FILL

last_data_row = 2 + len(withdrawals_tab_rows)
# Kept under its own name, like SIGNUPS_LAST_ROW/TX_LAST_ROW -- the Dashboard's new Refunds section (added Oct 15,
# 2026, per Michal) references this directly via a live SUM formula, so it must stay a valid range even with zero
# withdrawal rows (row 3 then just holds "No withdrawals logged yet." text, which SUM() silently ignores).
WITHDRAWALS_LAST_ROW = max(last_data_row, 3)
ws.freeze_panes = "A3"
autofit(ws, [12, 20, 22, 16, 22, 20, 16, 18, 26, 50])
ws.auto_filter.ref = f"A2:J{max(last_data_row, 2)}"

if withdrawals_tab_rows:
    trow = last_data_row + 2
    n_refund_confirmed = sum(1 for w in withdrawals_tab_rows if w["credit_amt_found"])
    total_confirmed = sum(w["credit_amt_found"] or 0 for w in withdrawals_tab_rows)
    ws.cell(row=trow, column=1,
            value=f"{len(withdrawals_tab_rows)} withdrawal(s) logged -- {n_refund_confirmed} with a confirmed Authorize.net credit").font = SECTION_FONT
    ws.cell(row=trow, column=8, value=total_confirmed).number_format = CURRENCY
    ws.cell(row=trow, column=8).font = BOLD_FONT
else:
    ws.cell(row=3, column=1, value="No withdrawals logged yet.").font = SUB_FONT

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("withdrawal tab rows:", len(withdrawals_tab_rows))

# =========================================================================
# SHEET: Donations
# =========================================================================
DONATION_SOURCE_ADDON = "Signup add-on"

def _roster_identity(key, event):
    """(parent name, roster email) for whichever Roster / Seminar Roster parent this canonical family email
    belongs to -- used so the Donations tab credits the parent as recorded on the roster, not just whichever name/
    email happened to be printed on the receipt (the same email may be a work address, per the Sharon Blumenkranz
    case, or the payment may come from either parent)."""
    rows = seminar_roster_rows if event == SEMINAR else roster_rows
    pairs = [("Parent 1 Email", "Parent 1 Contact Name"), ("Parent 2 Email", "Parent 2 Contact Name")]
    for r in rows:
        for email_col, name_col in pairs:
            e = r[email_col].strip().lower().replace("\\_", "_")
            if e == key:
                return (r[name_col].strip() or key), key
    return key, key  # shouldn't happen for an auto-detected donation, but fall back safely rather than erroring

donation_rows = []
for row in tx_rows:
    txn_id = row[8]
    amt = donations_map.get(txn_id)
    if not amt:
        continue
    signup = row[2]
    lookup_key = resolved_email.get(txn_id, row[5])
    p_name, p_email = _roster_identity(lookup_key, signup)
    donation_rows.append([p_name, p_email, EVENT_LABEL.get(signup, signup), amt, row[0], row[9],
                          "", "", DONATION_SOURCE_ADDON, ""])

# -------------------------------------------------------------------------
# DonorPerfect donations + the grade competition (added Dec 16, 2026, per Michal)
# -------------------------------------------------------------------------
# Donations made through Tzofim North America's DonorPerfect page arrive as "Thank you for supporting Tzofim
# Shevet Tapuach" emails from thank-you@donorperfect-mail.com. The daily run parses each into
# data/donorperfect_*.csv (one row per email, deduped here by Gmail message ID -- never by content: the same
# parent gave $50 twice within seven minutes on day one, to two different groups). This money goes through
# Tzofim North America, NOT through the shevet's Authorize.net account, so these rows are listed on the Donations
# tab only -- never on Transactions, the Dashboard's collected totals, Reconciliation or Payouts.
#
# Grade competition (started Dec 16, 2026): the donor names a grade group in the email's "Tribute Name" field,
# in English or Hebrew. Per Michal:
#   - the amount that counts is the full charge (the gift plus its "Help Us Cover Costs" add-on);
#   - a tribute naming several groups counts as one donation for EACH of them, with the money split evenly
#     between them so nothing is counted twice;
#   - DonorPerfect donations from before the competition are listed too, with no group, and stay out of the
#     group summary.
import unicodedata
DONORPERFECT_GLOB = os.path.join(DATA_DIR, "donorperfect_*.csv")
COMPETITION_START = "2026-12-16"
DONATION_SOURCE_DP = "DonorPerfect"
DP_GROUP_UNRECOGNIZED = "Not recognized -- check"
# Added Dec 17, 2026, per Michal: when the tribute names no group, look the donor up on the rosters and SUGGEST
# the group(s) their own children are in. A suggestion is shown in the Group(s) column but is NOT counted in the
# standings -- Michal confirms it first. Once she does, record it here by the email's Gmail message ID
# (gmail_msg_id in data/donorperfect_*.csv) with the group name(s) from GRADE_GROUPS, and it counts from then on:
#     "1a2b3c4d5e6f7a8b": ["Carmel"],
# Normally left empty: confirmations are read from data/donorperfect-group-confirmations.csv (see below).
DP_GROUP_CONFIRMED = {
}
DP_GROUP_SUGGESTED_PREFIX = "Not named -- suggested: "
# (group, Hebrew name, grade label, grades, English spellings, Hebrew spellings, phrases) -- per Michal's list.
# English spellings are matched loosely (transliterations vary); Hebrew ones exactly, after dropping
# punctuation/niqqud and a leading ל/ב/ה/ו/מ/ש/כ, because a one-letter slip in a short Hebrew word is usually
# a different word or a child's name (אילת / אילן, סופה / סופי).
GRADE_GROUPS = [
    ("Tapuchonim", "תפוחונים", "2nd", (2,), ("tapuchonim", "tapuhonim", "tapuchon"), ("תפוחונים", "תפוחון"), ()),
    ("Negev", "נגב", "3rd", (3,), ("negev",), ("נגב",), ()),
    ("Hermon", "חרמון", "4th", (4,), ("hermon", "chermon"), ("חרמון",), ()),
    ("Nachal", "נחל", "5th", (5,), ("nachal", "nahal", "nakhal"), ("נחל",), ()),
    ("Eilat", "אילת", "6th", (6,), ("eilat", "elat", "eylat"), ("אילת",), ()),
    ("Sufa", "סופה", "7th", (7,), ("sufa", "soufa", "sufah", "supha"), ("סופה",), ()),
    ("Carmel", "כרמל", "8th", (8,), ("carmel", "karmel"), ("כרמל",), ()),
    ("Sela", "סלע", "9th", (9,), ("sela", "selah"), ("סלע",), ()),
    # "Ein Gedi" / עין גדי added Dec 28, 2026, per Michal: it is a Shachbag group, so a tribute that names it
    # counts for Shachbag (matched as a phrase, with or without the space or a hyphen).
    # "Pisgah" / פסגה added the same day, per Michal: also a Shachbag group.
    ("Shachbag", "שכבג", "10th-12th", (10, 11, 12), ("shachbag", "shahbag", "shakhbag", "shichvag", "pisgah", "pisga"),
     ("שכבג", "פסגה"), ("שכבה בוגרת", "shichva bogeret", "shichvah bogeret",
                 "עין גדי", "עינגדי", "עיןגדי", "ein gedi", "eingedi", "en gedi", "engedi", "ein gedy", "eyn gedi")),
]
_HEB_PREFIX_LETTERS = "לבהומשכ"

def _dp_norm(text):
    """Lowercase, drop niqqud and quote marks (so שכב\"ג reads שכבג), turn everything else that isn't a letter
    into a space."""
    t = unicodedata.normalize("NFKC", text or "").lower()
    out = []
    for ch in t:
        if unicodedata.category(ch) == "Mn" or ch in "\"'`\u05f3\u05f4\u2019\u2018\u201c\u201d":
            continue
        out.append(ch if ch.isalpha() else " ")
    return " ".join("".join(out).split())

def _lev(a, b):
    if a == b:
        return 0
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]

def _is_hebrew(tok):
    return any("\u0590" <= ch <= "\u05ff" for ch in tok)

def _tok_is(tok, alias):
    if tok == alias:
        return True
    n = len(alias)
    if _is_hebrew(alias):
        tol = 0 if n <= 5 else (1 if n <= 7 else 2)
    else:
        tol = 0 if n <= 3 else (1 if n <= 6 else 2)
    if not tol or tok[:1] != alias[:1] or abs(len(tok) - n) > tol:
        return False
    return _lev(tok, alias) <= tol

def _tok_variants(tok):
    yield tok
    if _is_hebrew(tok):
        if len(tok) > 3 and tok[0] in _HEB_PREFIX_LETTERS:
            yield tok[1:]
            if len(tok) > 4 and tok[1] in _HEB_PREFIX_LETTERS:
                yield tok[2:]

def groups_in_tribute(tribute):
    """Every grade group named in a tribute, in grade order. [] if none is recognized."""
    norm = _dp_norm(tribute)
    toks = norm.split()
    cands = list(toks) + [a + b for a, b in zip(toks, toks[1:])]  # "shach bag" -> "shachbag"
    found = []
    for (g_name, g_heb, g_grade, g_grades, g_en, g_he, g_phr) in GRADE_GROUPS:
        hit = any(ph in norm for ph in g_phr)
        if not hit:
            for tok in cands:
                if any(_tok_is(v, al) for v in _tok_variants(tok) for al in (g_en + g_he)):
                    hit = True
                    break
        if hit:
            found.append(g_name)
    return found

_GROUP_LABEL = {g[0]: f"{g[0]} ({g[2]})" for g in GRADE_GROUPS}

# Kids per group, from the Annual Roster (one row per registered child).
def _grade_num(grade_text):
    m = re.search(r"(\d+)", grade_text or "")
    return int(m.group(1)) if m else None

_kids_by_grade = defaultdict(set)
for _rr in roster_rows:
    _gn = _grade_num(_rr.get("Grade This Year", ""))
    if _gn is not None:
        _kids_by_grade[_gn].add(_norm_name(_rr.get("Contact Name", "")))
group_kid_counts = {g[0]: sum(len(_kids_by_grade.get(_n, ())) for _n in g[3]) for g in GRADE_GROUPS}

# Donor -> roster family. By email first (any email the family has on any roster), then by the donor's name
# against the parent names on the rosters -- only when that name belongs to exactly one family.
_annual_rows_by_root = _rows_by_family(roster_rows, "Contact Name")

_dp_payer_family = {}   # "e:<payer email>" / "n:<payer name>" -> roster email a real payment was matched to
for _tr in tx_rows:
    if _tr[9] and _tr[10] == "OK":
        _res = _norm_email(resolved_email.get(_tr[8], _tr[5]))
        if _res:
            if _tr[5]:
                _dp_payer_family.setdefault("e:" + _norm_email(_tr[5]), _res)
            if _tr[4]:
                _dp_payer_family.setdefault("n:" + _norm_name(_tr[4]), _res)
_dp_ec_children = defaultdict(set)  # emergency-contact name -> child nodes
for _rows, _ncol, _ecols, _pcols in _FAMILY_ROSTERS:
    for _r in _rows:
        _cn = _child_node(_r, _ncol)
        _ec = _norm_name((_r.get("Emergency Contact - First Name") or "") + " " + (_r.get("Emergency Contact - Last Name") or ""))
        if _cn and _ec:
            _dp_ec_children[_ec].add(_cn)

def _dp_family(first, last, email):
    """(root or None, how matched, parent name as the roster spells it or '')"""
    _e = _norm_email(email)
    _nm = _norm_name(f"{first} {last}")
    _root, _how = None, ""
    if _e and ("e:" + _e) in _fam_parent:
        _root, _how = _fam_find("e:" + _e), "email"
    else:
        _roots = {_fam_find(_c) for _c in _parent_name_children.get(_nm, set())}
        if len(_roots) == 1:
            _root, _how = next(iter(_roots)), "name"
    if _root is None:
        # Not listed as a parent under that email or name -- but they may have PAID for a child before (the
        # Transactions matching above already tied that payer to a family), or be a child's Emergency Contact
        # (Ela Gdalyahu, the first competition donor, is on the rosters only that way).
        _via = _dp_payer_family.get("e:" + _e) or _dp_payer_family.get("n:" + _nm)
        if _via and ("e:" + _via) in _fam_parent:
            _root, _how = _fam_find("e:" + _via), "an earlier payment"
        else:
            _roots = {_fam_find(_c) for _c in _dp_ec_children.get(_nm, set())}
            if len(_roots) == 1:
                _root, _how = next(iter(_roots)), "emergency-contact name"
    _roster_name = ""
    if _root is not None:
        for _rows, _ncol, _ecols, _pcols in _FAMILY_ROSTERS:
            for _r in _rows:
                _cn = _child_node(_r, _ncol)
                if not _cn or _fam_find(_cn) != _root:
                    continue
                for _pc in _pcols:
                    _pn = (_r.get(_pc) or "").strip()
                    _pe = _norm_email(_r.get(_pc.replace("Contact Name", "Email"), "")) if "Contact Name" in _pc else ""
                    if _pn and (_norm_name(_pn) == _nm or (_e and _pe == _e)):
                        _roster_name = _roster_name or _pn
    return _root, _how, _roster_name

_GROUP_OF_GRADE = {_n: g[0] for g in GRADE_GROUPS for _n in g[3]}

def _dp_suggested_groups(root):
    """Groups the family's own children are in, in grade order -- from the Annual Roster first, and from the
    event rosters for a child who is only on those."""
    if root is None:
        return []
    _grades = set()
    for _rows, _ncol, _ecols, _pcols in _FAMILY_ROSTERS:
        for _r in _rows:
            _cn = _child_node(_r, _ncol)
            if _cn and _fam_find(_cn) == root:
                _gn = _grade_num(_r.get("Grade This Year", ""))
                if _gn is not None:
                    _grades.add(_gn)
    _names = {_GROUP_OF_GRADE[_n] for _n in _grades if _n in _GROUP_OF_GRADE}
    return [g[0] for g in GRADE_GROUPS if g[0] in _names]

def _dp_family_kids(root):
    _rws = _annual_rows_by_root.get(root, [])
    if _rws:
        return dedupe([_r["Contact Name"] + " (" + _r["Grade This Year"] + ")" for _r in _rws])
    return sorted({_n[2:].title() for _n in list(_fam_parent) if _n.startswith("c:") and _fam_find(_n) == root})

donorperfect_rows = []   # parsed emails, deduped by Gmail message ID
_dp_seen = set()
for _path in sorted(glob.glob(DONORPERFECT_GLOB)):
    with open(_path, newline="", encoding="utf-8") as _f:
        for _r in csv.DictReader(_f):
            _mid = (_r.get("gmail_msg_id") or "").strip()
            if not _mid or _mid in _dp_seen:
                continue
            _dp_seen.add(_mid)
            donorperfect_rows.append(_r)

def _dp_money(v):
    try:
        return round(float(str(v).replace("$", "").replace(",", "").strip() or 0), 2)
    except ValueError:
        return 0.0

# Michal's confirmations (added Dec 17, 2026): she says in her working conversation which group a no-group
# donation belongs to, and it is recorded as one row in data/donorperfect-group-confirmations.csv -- header
# gmail_msg_id,groups,donor,date,amount,confirmed_on; "groups" holds the group name(s), English or Hebrew,
# separated by ";". The file lives in the Drive backup folder and the daily run restores it with the other
# donorperfect*.csv files (note the HYPHEN: the donations loader above only reads donorperfect_*.csv, with an
# underscore, so this file is never mistaken for donations). No script change or git push is needed per
# confirmation. Unlike the dated history files, this one file IS edited in place as confirmations are added.
#
# Changed Dec 22, 2026, per Michal: the Dec 22 daily run showed six donations she had already confirmed as
# "suggested" again -- the confirmations file was sitting in Drive untouched, the run simply had not brought it
# along. The confirmations now ALSO live in a Google Sheet, "Grade competition - group confirmations" (same six
# columns), which is listed in extra_pulls.json and so is downloaded by its own id every run as
# data/group_confirmations.csv. Both files are read and merged (the Sheet wins when both name the same donation).
# A row may leave gmail_msg_id empty: it then applies to the donation with the same donor name and amount, so
# Michal can type a confirmation into the Sheet herself. If NEITHER file is there, a WARNING line is printed,
# so a run can no longer quietly fall back to suggestions.
DP_CONFIRMATIONS_PATH = os.path.join(DATA_DIR, "donorperfect-group-confirmations.csv")
DP_CONFIRMATIONS_SHEET_PATH = os.path.join(DATA_DIR, "group_confirmations.csv")
DP_GROUP_CONFIRMED_BY_DONOR = {}  # (donor name lowercased, amount) -> groups, for rows with no gmail_msg_id

def _dp_confirm_amount(v):
    try:
        return round(float(str(v or "").replace("$", "").replace(",", "").strip() or 0), 2)
    except ValueError:
        return 0.0

_dp_confirm_rows, _dp_confirm_files = 0, []
for _p in (DP_CONFIRMATIONS_PATH, DP_CONFIRMATIONS_SHEET_PATH):
    if not os.path.exists(_p):
        continue
    _dp_confirm_files.append(os.path.basename(_p))
    with open(_p, newline="", encoding="utf-8-sig", errors="replace") as _f:
        for _r in csv.DictReader(_f):
            _r = {(k or "").strip().lower(): (v or "") for k, v in _r.items()}
            _gs = groups_in_tribute(_r.get("groups", ""))
            if not _gs:
                continue
            _mid = _r.get("gmail_msg_id", "").strip()
            _dn = " ".join(_r.get("donor", "").lower().split())
            if _mid:
                _dp_confirm_rows += 0 if _mid in DP_GROUP_CONFIRMED else 1
                DP_GROUP_CONFIRMED[_mid] = _gs
            elif _dn:
                _k = (_dn, _dp_confirm_amount(_r.get("amount")))
                _dp_confirm_rows += 0 if _k in DP_GROUP_CONFIRMED_BY_DONOR else 1
                DP_GROUP_CONFIRMED_BY_DONOR[_k] = _gs
print("donorperfect group confirmations loaded:", _dp_confirm_rows, "| from:", ", ".join(_dp_confirm_files) or "NO FILE")
if not _dp_confirm_files:
    print("WARNING: no group-confirmations file was found (data/group_confirmations.csv or "
          "data/donorperfect-group-confirmations.csv). Donations Michal already confirmed will show as "
          "\"suggested\" again and will NOT need her confirmation a second time -- say so in the daily message "
          "instead of asking her again, and restore the file (STEP 0.4 / STEP 1f) and rebuild if possible.")

competition_groups = {g[0]: {"n": 0, "amt": 0.0} for g in GRADE_GROUPS}
competition_unrecognized = {"n": 0, "amt": 0.0}
competition_unrecognized_detail = []  # "donor $amount -> suggested ..." for the printed summary / daily message
competition_total = {"n": 0, "amt": 0.0}
_dp_not_on_roster = 0
for _r in donorperfect_rows:
    _date = (_r.get("date") or "").strip()
    _first, _last = (_r.get("first_name") or "").strip(), (_r.get("last_name") or "").strip()
    _email = _norm_email(_r.get("email"))
    _gift, _cover = _dp_money(_r.get("gift_amount")), _dp_money(_r.get("cover_costs"))
    _total = _dp_money(_r.get("total")) or round(_gift + _cover, 2)
    _tribute = (_r.get("tribute_name") or "").strip()
    _root, _how, _roster_name = _dp_family(_first, _last, _email)
    _donor = f"{_first} {_last}".strip()
    if _root is not None:
        _kids = "; ".join(_dp_family_kids(_root))
        _match_note = f"matched to the roster by {_how}"
    else:
        _kids = ""
        _match_note = "not found on any roster"
        _dp_not_on_roster += 1
    _in_competition = _date >= COMPETITION_START
    _group_note = ""
    if _in_competition:
        _groups = groups_in_tribute(_tribute)
        _confirmed_src = (DP_GROUP_CONFIRMED.get((_r.get("gmail_msg_id") or "").strip())
                          or DP_GROUP_CONFIRMED_BY_DONOR.get((" ".join(_donor.lower().split()), round(_total, 2)), []))
        _confirmed = [_g for _g in _confirmed_src if _g in competition_groups]
        if not _groups and _confirmed:
            _groups = [g[0] for g in GRADE_GROUPS if g[0] in _confirmed]
            _group_note = " Group not named in the tribute; confirmed by Michal."
        competition_total["n"] += 1
        competition_total["amt"] += _total
        if _groups:
            for _g in _groups:
                competition_groups[_g]["n"] += 1
                competition_groups[_g]["amt"] += _total / len(_groups)
            _group_text = "; ".join(_GROUP_LABEL[_g] for _g in _groups)
        else:
            competition_unrecognized["n"] += 1
            competition_unrecognized["amt"] += _total
            _suggested = _dp_suggested_groups(_root)
            if _suggested:
                _sug_text = "; ".join(_GROUP_LABEL[_g] for _g in _suggested)
                _group_text = DP_GROUP_SUGGESTED_PREFIX + _sug_text
                _group_note = (" The tribute names no group -- suggested from the family's own kids; not counted "
                               "in the standings until Michal confirms.")
            else:
                _sug_text = "no suggestion (donor not matched to any roster kids)"
                _group_text = DP_GROUP_UNRECOGNIZED
                _group_note = " The tribute names no group and the donor has no kids on the rosters to suggest one from."
            competition_unrecognized_detail.append(
                f"{_donor} ${_total:,.2f} on {_date}, tribute \"{_tribute}\" -> {'suggested ' if _suggested else ''}{_sug_text}")
        _signup_text = "Grade competition (DonorPerfect)"
    else:
        _group_text = ""
        _signup_text = "DonorPerfect donation"
    _note = f"${_gift:,.2f} gift + ${_cover:,.2f} cover costs. Donor {_donor}, {_match_note}."
    if _in_competition and len(_groups) > 1:
        _note += f" Names {len(_groups)} groups: counted once for each, money split evenly (${_total / len(_groups):,.2f} each)."
    if (_r.get("notify_name") or "").strip():
        _note += f" Notification to {_r['notify_name'].strip()}."
    _note += _group_note
    donation_rows.append([_roster_name or _donor or _email, _email, _signup_text, _total, _date, _kids,
                          _group_text, _tribute, DONATION_SOURCE_DP, _note])
print("donorperfect donations loaded:", len(donorperfect_rows), "| in the competition:", competition_total["n"],
      "| tribute with no group recognized:", competition_unrecognized["n"], "| donor not on any roster:", _dp_not_on_roster,
      ("| NEEDS MICHAL'S CONFIRMATION -- " + "; ".join(competition_unrecognized_detail)) if competition_unrecognized_detail else "")
donation_rows.sort(key=lambda r: r[4])

ws = wb.create_sheet("Donations")
ws["A1"] = ("Every Donation Add-on currently logged on the Transactions tab (column M) -- that's the auto-detected "
            "embedded-donation Seminar cases plus (added Sep 4, 2026, per Michal) any storefront order whose item "
            "is named \"$X Donation\", auto-detected by that item name; anything logged there by hand in the "
            "future will need to be added here too on the next refresh. Parent Name and Email come from the "
            "Roster / Seminar Roster, not the raw payer name/email on the receipt, so this reflects who actually "
            "gets credit for the donation regardless of which parent's card was charged -- a storefront donation "
            "that can't be matched to anyone on either roster falls back to showing the buyer's own name/email "
            "instead (see Read Me). Added Dec 16, 2026, per Michal: donations made through DonorPerfect (Source "
            "column) are listed here too -- they go through Tzofim North America, so they are NOT on Transactions "
            "or in the Dashboard's collected totals. Their amount is the full charge (gift + cover costs). The "
            "grade competition summary is to the right.")
ws["A1"].font = SUB_FONT
ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A1:F1")
ws.row_dimensions[1].height = 42

headers = ["Parent Name (Roster)", "Email (Roster)", "Signup", "Donation Amount", "Date", "Kid(s) Covered",
           "Group(s)", "Tribute Name", "Source", "Notes"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

for i, r in enumerate(donation_rows):
    rownum = 3 + i
    body_row(ws, rownum, r, len(r), start_col=1)
    ws.cell(row=rownum, column=4).number_format = CURRENCY

last_row = 2 + len(donation_rows)
if donation_rows:
    # "Total" used to be one line. With DonorPerfect rows on the tab (Dec 16, 2026) it is split by Source, because
    # only the signup add-ons are money in the shevet's own Authorize.net/Venmo collections.
    _tot_defs = [
        ("Total -- signup add-ons (on Transactions)",
         f'=SUMIF(I3:I{last_row},"{DONATION_SOURCE_ADDON}",D3:D{last_row})'),
        ("Total -- DonorPerfect (through Tzofim North America; not on Transactions)",
         f'=SUMIF(I3:I{last_row},"{DONATION_SOURCE_DP}",D3:D{last_row})'),
        ("Total -- all donations", f"=SUM(D3:D{last_row})"),
    ]
    for _k, (_lbl, _formula) in enumerate(_tot_defs):
        ws.cell(row=last_row + 2 + _k, column=1, value=_lbl).font = BOLD_FONT
        tot_cell = ws.cell(row=last_row + 2 + _k, column=4, value=_formula)
        tot_cell.font = BOLD_FONT
        tot_cell.number_format = CURRENCY
else:
    ws.cell(row=3, column=1, value="No donations logged yet.").font = SUB_FONT

# Grade competition summary (added Dec 16, 2026, per Michal) -- to the right of the list, so neither moves when the
# other grows. One row per group, in grade order.
COMP_COL = 12  # column L
if donorperfect_rows:
    ws.cell(row=1, column=COMP_COL,
            value=f"Grade competition -- DonorPerfect donations by group, since {_dt.strptime(COMPETITION_START, '%Y-%m-%d').strftime('%b %d, %Y')}").font = BOLD_FONT
    _comp_headers = ["Group", "Grade", "Kids in group (Annual Roster)", "Donations", "Money collected"]
    for i, h in enumerate(_comp_headers):
        ws.cell(row=2, column=COMP_COL + i, value=h)
    style_header(ws, 2, len(_comp_headers), start_col=COMP_COL)
    _crow = 3
    for (g_name, g_heb, g_grade, g_grades, g_en, g_he, g_phr) in GRADE_GROUPS:
        body_row(ws, _crow, [f"{g_name} / {g_heb}", g_grade, group_kid_counts[g_name],
                             competition_groups[g_name]["n"], round(competition_groups[g_name]["amt"], 2)],
                 5, start_col=COMP_COL)
        ws.cell(row=_crow, column=COMP_COL + 4).number_format = CURRENCY
        _crow += 1
    if competition_unrecognized["n"]:
        body_row(ws, _crow, ["No group named -- see the suggestion in Group(s); not counted for any group yet", "", "",
                             competition_unrecognized["n"], round(competition_unrecognized["amt"], 2)],
                 5, start_col=COMP_COL)
        ws.cell(row=_crow, column=COMP_COL + 4).number_format = CURRENCY
        _crow += 1
    body_row(ws, _crow, ["Total (each donation counted once)", "", sum(group_kid_counts.values()),
                         competition_total["n"], round(competition_total["amt"], 2)], 5, start_col=COMP_COL)
    for _c in range(COMP_COL, COMP_COL + 5):
        ws.cell(row=_crow, column=_c).font = BOLD_FONT
    ws.cell(row=_crow, column=COMP_COL + 4).number_format = CURRENCY
    ws.cell(row=_crow + 2, column=COMP_COL,
            value=("Money is the full charge (gift + cover costs). A donation that names several groups counts once "
                   "for each of them and its money is split evenly between them, so the Donations column can add up "
                   "to more than the Total row; the money never does.")).font = SUB_FONT

ws.freeze_panes = "A3"
autofit(ws, [22, 26, 28, 16, 12, 34, 20, 22, 14, 60, 3, 26, 11, 16, 11, 16])
ws.auto_filter.ref = f"A2:J{max(last_row, 2)}"

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("donation rows written:", len(donation_rows))

# =========================================================================
# SHEET: Store Purchases
# =========================================================================
# Tapuach Store merchandise charges -- logged on Transactions for a complete ledger, but excluded from Signups and
# from the Dashboard's by-signup-type totals since they aren't Annual/Seminar signup fees. Pulled out onto their
# own tab (Michal, Aug 28, 2026) so they're easy to see together instead of scattered among signup payments.
store_rows = [row for row in tx_rows if row[2] == STORE]

ws = wb.create_sheet("Store Purchases")
ws["A1"] = ("Every Tapuach Store (merchandise) charge found in the receipt emails -- these are excluded from Signups and from the "
            "Dashboard's Annual/Seminar totals since they aren't signup fees, but are totaled separately on the Dashboard. Item, "
            "Participant, and Grade (Participant/Grade added Sep 4, 2026, per Michal) come from the new \"Shevet Tapuach\" "
            "storefront's own order-confirmation emails -- Authorize.net's older Tapuach Store receipts don't carry that level of "
            "detail, so those rows show all three blank. Grade is the \"Grade: <N> Grade\" value from the order email itself "
            "(2nd-12th grade), taken as-is rather than looked up on a roster, so it's only blank when the order wasn't placed "
            "\"for\" a specific participant. A row whose Item is a \"$X Donation\" (also added Sep 4, 2026) is a donation add-on "
            "sold through the same storefront checkout, not merchandise -- it's still shown here since that's where the payment "
            "came through, but is also broken out on the Donations tab (see its Notes column and the Read Me).")
ws["A1"].font = SUB_FONT
ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A1:J1")
ws.row_dimensions[1].height = 28

headers = ["Date", "Payer Name", "Payer Email", "Amount", "Card", "Invoice #", "Item", "Participant", "Grade", "Notes"]
for i, h in enumerate(headers):
    ws.cell(row=2, column=1+i, value=h)
style_header(ws, 2, len(headers), start_col=1)

for i, row in enumerate(store_rows):
    rownum = 3 + i
    _item_disp, _participant_disp, _grade_disp = store_item_info.get(row[8], ("", "", ""))
    vals = [row[0], row[4], row[5], row[3], row[6], row[7], _item_disp, _participant_disp, _grade_disp, row[11]]
    body_row(ws, rownum, vals, len(vals), start_col=1)
    ws.cell(row=rownum, column=4).number_format = CURRENCY

last_row = 2 + len(store_rows)
if store_rows:
    ws.cell(row=last_row + 2, column=1, value="Total").font = BOLD_FONT
    tot_cell = ws.cell(row=last_row + 2, column=4, value=f"=SUM(D3:D{last_row})")
    tot_cell.font = BOLD_FONT
    tot_cell.number_format = CURRENCY
else:
    ws.cell(row=3, column=1, value="No Tapuach Store purchases logged yet.").font = SUB_FONT

ws.freeze_panes = "A3"
autofit(ws, [11, 20, 26, 12, 12, 15, 22, 20, 14, 40])
ws.auto_filter.ref = f"A2:J{max(last_row, 2)}"

wb.save("/home/claude/tapuach_report/scaffold.xlsx")
print("store purchase rows written:", len(store_rows))

# =========================================================================
# SHEET 6: Dashboard
# =========================================================================
ws = wb.create_sheet("Dashboard")
ws["B2"] = "Payments Dashboard"
ws["B2"].font = TITLE_FONT
ws["B3"] = "Live totals pulled from the Transactions and Signups tabs."
ws["B3"].font = SUB_FONT

def stat_box(ws, row, label, formula, fmt=None, fill=None):
    ws.cell(row=row, column=2, value=label).font = BOLD_FONT
    c = ws.cell(row=row, column=5, value=formula)
    c.font = Font(name=FONT, bold=True, size=12, color="1F4E78")
    c.alignment = Alignment(horizontal="right")
    if fmt:
        c.number_format = fmt
    for col in (2, 3, 4, 5):
        ws.cell(row=row, column=col).border = BORDER
    if fill:
        for col in (2, 3, 4, 5):
            ws.cell(row=row, column=col).fill = fill
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)

ws["B5"] = "Overall"
ws["B5"].font = SECTION_FONT
stat_box(ws, 6, "Total collected to date (all signups, all transactions) -- original payment amount",
         f"=SUM(Transactions!$D$3:$D${TX_LAST_ROW})", CURRENCY)
stat_box(ws, 7, "Of which, Donation Add-ons (logged in Transactions column M)",
         f"=SUM(Transactions!$M$3:$M${TX_LAST_ROW})", CURRENCY)
stat_box(ws, 8, "Authorize.net fees (~2% of charges, none on refunds -- added Aug 30, 2026)",
         f"=SUM(Transactions!$O$3:$O${TX_LAST_ROW})", CURRENCY, ORANGE_FILL)
stat_box(ws, 9, "Total collected after fees (what actually lands in the account)",
         f"=SUM(Transactions!$P$3:$P${TX_LAST_ROW})", CURRENCY, GREEN_FILL)
stat_box(ws, 10, "Total expected (sum of Expected Total entered on Signups)",
         f"=SUM(Signups!$I$3:$I${SIGNUPS_LAST_ROW})", CURRENCY)
# Dec 11, 2026, per Michal's review: was a plain SUM of every Remaining Balance, so rows that had paid more than
# expected (negative balances) were netted against what other families still owe. Now counts positive balances only.
stat_box(ws, 11, "Total still owed (families with a balance; overpaid rows not netted off)",
         f'=SUMIF(Signups!$J$3:$J${SIGNUPS_LAST_ROW},">0")', CURRENCY)
stat_box(ws, 12, "Transactions logged", f"=COUNTIF(Transactions!$A$3:$A${TX_LAST_ROW},\"<>\")", "0")
stat_box(ws, 13, "Rows flagged for review on Transactions (no roster match, or unrecognized description)",
         f"=COUNTIFS(Transactions!$A$3:$A${TX_LAST_ROW},\"<>\",Transactions!$K$3:$K${TX_LAST_ROW},\"<>OK\")", "0", ORANGE_FILL)

stat_box(ws, 14, "Signups paid more than expected -- check (Status \"Overpaid -- check\" on Signups)",
         f'=COUNTIF(Signups!$K$3:$K${SIGNUPS_LAST_ROW},"Overpaid -- check")', "0", ORANGE_FILL)
ws["B15"] = "By signup status"
ws["B15"].font = SECTION_FONT
stat_box(ws, 16, "Signups paid in full", f'=COUNTIF(Signups!$K$3:$K${SIGNUPS_LAST_ROW},"Paid in full")', "0", GREEN_FILL)
stat_box(ws, 17, "Signups mid installment-plan", f'=COUNTIF(Signups!$K$3:$K${SIGNUPS_LAST_ROW},"In progress (installment plan)")', "0", YELLOW_FILL)
stat_box(ws, 18, "Signups registered but not yet paid", f'=COUNTIF(Signups!$K$3:$K${SIGNUPS_LAST_ROW},"Not yet paid")', "0", RED_FILL)
stat_box(ws, 19, "Signups still needing an Expected Total entered", f'=COUNTIF(Signups!$K$3:$K${SIGNUPS_LAST_ROW},"Enter expected total")', "0", ORANGE_FILL)
stat_box(ws, 20, "Signups with a withdrawal (refund/adjust -- see Withdrawals tab)",
         f'=COUNTIF(Signups!$K$3:$K${SIGNUPS_LAST_ROW},"Refund (withdrawal)")'
         f'+COUNTIF(Signups!$K$3:$K${SIGNUPS_LAST_ROW},"Adjusted (withdrawal)")'
         f'+COUNTIF(Signups!$K$3:$K${SIGNUPS_LAST_ROW},"Refund + Adjusted (withdrawal)")', "0", PURPLE_FILL)

ws["B21"] = "By signup type -- original payment / after Authorize.net fee"
ws["B21"].font = SECTION_FONT

def _sumif_c(label, col):
    return f'SUMIF(Transactions!$C$3:$C${TX_LAST_ROW},"{label}",Transactions!${col}$3:${col}${TX_LAST_ROW})'

def _collected_formula(event, col):
    """An event's collected total: its signup payments plus chaperone costs / background checks paid for it
    (added Dec 11, 2026, per Michal -- see CHAPERONE_PAYMENTS)."""
    return "=" + _sumif_c(event, col) + "+" + _sumif_c(CHAPERONE_LABEL[event], col)

stat_box(ws, 22, "Annual Membership -- collected so far (original)",
         _collected_formula(ANNUAL, "D"), CURRENCY)
stat_box(ws, 23, "Annual Membership -- after fee",
         _collected_formula(ANNUAL, "P"), CURRENCY)
stat_box(ws, 24, "Opening Seminar -- collected so far (original)",
         _collected_formula(SEMINAR, "D"), CURRENCY)
stat_box(ws, 25, "Opening Seminar -- after fee",
         _collected_formula(SEMINAR, "P"), CURRENCY)
stat_box(ws, 26, "Yom Tzofe -- collected so far (original)",
         _collected_formula(YOM_TZOFE, "D"), CURRENCY)
stat_box(ws, 27, "Yom Tzofe -- after fee",
         _collected_formula(YOM_TZOFE, "P"), CURRENCY)
stat_box(ws, 28, "Tet Camp -- collected so far (original)",
         _collected_formula(TET_CAMP, "D"), CURRENCY)
stat_box(ws, 29, "Tet Camp -- after fee",
         _collected_formula(TET_CAMP, "P"), CURRENCY)
stat_box(ws, 30, "Winter Camp -- collected so far (original)",
         _collected_formula(WINTER_CAMP, "D"), CURRENCY)
stat_box(ws, 31, "Winter Camp -- after fee",
         _collected_formula(WINTER_CAMP, "P"), CURRENCY)
stat_box(ws, 32, "Shachbag Camp -- collected so far (original)",
         _collected_formula(SHACHBAG_CAMP, "D"), CURRENCY)
stat_box(ws, 33, "Shachbag Camp -- after fee",
         _collected_formula(SHACHBAG_CAMP, "P"), CURRENCY)
stat_box(ws, 34, "Mid-Year Seminar -- collected so far (original)",
         _collected_formula(MIDYEAR_SEMINAR, "D"), CURRENCY)
stat_box(ws, 35, "Mid-Year Seminar -- after fee",
         _collected_formula(MIDYEAR_SEMINAR, "P"), CURRENCY)
stat_box(ws, 36, "Tapuach Store -- collected so far (see Store Purchases tab, original)",
         f'=SUMIF(Transactions!$C$3:$C${TX_LAST_ROW},"{STORE}",Transactions!$D$3:$D${TX_LAST_ROW})', CURRENCY)
stat_box(ws, 37, "Tapuach Store -- after fee",
         f'=SUMIF(Transactions!$C$3:$C${TX_LAST_ROW},"{STORE}",Transactions!$P$3:$P${TX_LAST_ROW})', CURRENCY)
# Added Dec 11, 2026, per Michal: parents' chaperone costs / background checks, shown "like donations" -- a
# subset already counted inside the camp lines above (and in Total collected), not extra money. Rows below this
# one shifted +1 to make room.
stat_box(ws, 38, "Of which, chaperone costs / background checks (already counted in the camp lines above)",
         "=" + "+".join(_sumif_c(_lbl, "D") for _lbl in CHAPERONE_LABEL.values()), CURRENCY)

# Added Oct 15, 2026, per Michal ("can you add the refunds to the dashboard"). Row 38 is the authoritative total --
# every Authorize.net Credit (refund) transaction is logged on the Transactions tab as a negative Amount (see
# Transactions-sheet build above), so summing the negative side of column D and flipping the sign gives the true
# total refunded to date regardless of whether it's been matched to a specific logged withdrawal yet. Row 39 is a
# narrower cross-check: it sums the Withdrawals tab's own "Refund Amount" column (H) over WITHDRAWALS_LAST_ROW, i.e.
# only withdrawals Michal has actually logged with a confirmed Authorize.net credit -- it can be smaller than row 38
# if a refund was issued but hasn't been logged as a withdrawal yet (or larger would indicate a data problem). Row 40
# is just a count, for a quick sense of volume. (Rows shifted +2 on Nov 3, 2026 to make room for the new Tet Camp
# stat boxes above, +2 again on Nov 11, 2026 for Winter Camp, and +2 again on Nov 18, 2026 for Shachbag Camp.
# Shifted +1 more on Dec 11, 2026 for the chaperone line -- the row numbers in this comment are the old ones;
# the refunds section now sits on rows 38-41 and the note on row 43. Shifted +2 more on Dec 17, 2026 for the
# Mid-Year Seminar lines: Store 36-37, chaperone line 38, refunds 40-43, note 45.)
ws["B40"] = "Refunds (Authorize.net credits)"
ws["B40"].font = SECTION_FONT
stat_box(ws, 41, "Total refunded to date (all Authorize.net credits on Transactions)",
         f'=-SUMIF(Transactions!$D$3:$D${TX_LAST_ROW},"<0")', CURRENCY)
stat_box(ws, 42, "Of which, confirmed via a logged withdrawal (see Withdrawals tab)",
         f'=SUM(Withdrawals!$H$3:$H${WITHDRAWALS_LAST_ROW})', CURRENCY)
stat_box(ws, 43, "Refund (credit) transactions logged",
         f'=COUNTIF(Transactions!$D$3:$D${TX_LAST_ROW},"<0")', "0")

ws["B45"] = ("Note: the $1.00 verification charge from Aug 10 is included in \"Total collected\" (it's negligible) but excluded from "
             "the by-signup-type totals' underlying pricing assumptions. \"Total collected\" and the by-signup-type totals include "
             "Donation Add-ons; Signups' Total Paid and this Dashboard's Total expected/outstanding do not. Tapuach Store purchases are "
             "included in \"Total collected\" but not in Total expected/outstanding, since they're not a signup fee. The same goes for "
             "parents' chaperone costs / background checks: counted in Total collected and in the camp they were for, never "
             "toward a family's own signup balance. \"Not yet paid\" "
             "rows come from cross-checking the Seminar Roster / Yom Tzofe Roster tabs against Transactions -- the same check hasn't "
             "been run for Annual Membership yet. Authorize.net fees (added Aug 30, 2026, per Michal) are computed as 2% of each "
             "transaction's gross Amount on the Transactions tab (column O), with 0 fee on refunds/credits; \"Total expected\"/\"Total "
             "outstanding\" and Signups' Total Paid are unaffected by fees -- they still track the gross signup price, since that's "
             "what a family owes regardless of what the processor keeps. Refunds section (added Oct 15, 2026, per Michal) is also the "
             "reason the Payouts and Payout by Event tabs now subtract that day's refunds from Payments Hub's gross \"Total Batch "
             "Volume\" before comparing it to Authorize.net's settled totals, which are already net of refunds -- see those tabs' own "
             "notes. See Read Me for details.")
ws["B45"].font = SUB_FONT
ws["B45"].alignment = Alignment(wrap_text=True)
ws.merge_cells("B45:F48")
ws.row_dimensions[45].height = 110

autofit(ws, [3, 55, 3, 3, 16])
ws.sheet_view.showGridLines = False

# Reorder sheets: Read Me, Dashboard, Signups, Transactions, Roster, Price Reference
order = ["Read Me", "Dashboard", "Signups", "Scholarships", "Withdrawals", "Donations", "Store Purchases", "Transactions", "Reconciliation", "Payouts", "Payout by Event", "Venmo", "Roster", "Seminar Roster", "Yom Tzofe Roster", "Tet Camp Roster", "Winter Camp Roster", "Shachbag Camp Roster", "Mid-Year Seminar Roster", "Price Reference"]
wb._sheets = [wb[name] for name in order]
wb.active = 0

# Fixed rosters (see FIXED ROSTERS near the top): say so at the start of each such tab's first line.
_FIXED_ROSTER_TABS = {"yomtzofe_refresh.csv": "Yom Tzofe Roster", "tetcamp_refresh.csv": "Tet Camp Roster",
                      "midyear_refresh.csv": "Mid-Year Seminar Roster", "winter_camp_refresh.csv": "Winter Camp Roster",
                      "shachbag_refresh.csv": "Shachbag Camp Roster"}
for _live_name in FIXED_ROSTERS_IN_USE:
    _tab = wb[_FIXED_ROSTER_TABS[_live_name]]
    _tab["A1"] = ("FIXED ROSTER -- this event has already taken place, so its list is kept as it was and no longer "
                  "follows the live registration sheet; a later withdrawal does not change it. " + str(_tab["A1"].value or ""))
print("fixed rosters in use (events that have passed):",
      ", ".join(_FIXED_ROSTER_TABS[n] for n in FIXED_ROSTERS_IN_USE) or "none")

wb.save("/home/claude/tapuach_report/Tapuach_Payments_Tracker.xlsx")
print("DONE")

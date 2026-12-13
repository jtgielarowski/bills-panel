# bills-panel

Excel side panel (`taskpane.html` + `pane.js`) and full dashboard (`dashboard.html` + `full.js`) for the
household bills & paychecks model. Shared logic is in `core.js`.

**Dashboard v4.4 · workbook:** `Gielarowski Financial Model (v9).xlsx` (v8 works the same; v4–v7 still load: v4/v5 have
no saved payday plans, a workbook without tblRegister[Left PNC on] simply doesn't show "Money left PNC on", and without
tblPaychecks[Schedule] / [Actual date] paycheck amounts are matched by Person + Deposit date). The add-in has no file
path: it reads whichever workbook is open in Excel, so open v9 and use Home ▸ Bills & Paychecks. Files load with cache
key `?v=20261213-1`
(bump it in `dashboard.html` and `taskpane.html` on every release so browsers fetch the new files).

- **Reads:** tblExportMeta, tblExportPlan, tblExportCardPlan, tblExportHistory, tblExportCategory, tblExportChecks,
  tblExportStory, tblRegister, tblDebts, tblCardLog, tblCashLog, tblOther, tblPaychecks, tblMonths, tblDadHistory,
  tblDadSchedule, tblPlanLock, tblPaydayPlan (optional). Blank rows are skipped.
- **Writes (input columns only, never calculated columns):** tblRegister payment inputs (Record payment: Paid date,
  Paid amount, Extra paid date / amount, Reason if different, Notes, **Left PNC on** — the last one only when the
  workbook has the column) — only where
  `tblRegister[Record allowed]` = TRUE, or to correct a saved payment, and **never** an auto pay row
  (`tblRegister[Autopay bill]` = TRUE); tblRegister[Statement amount] alone (Set amount — unpaid Variable bills, never
  marks paid, never locks); tblCardLog / tblCashLog (Date, PNC balance, Note — Date = the actual entry date, any day,
  never after today; saving the same date again replaces that date's row); tblPaychecks[Actual amount, Actual date]
  matched by **Person + Schedule + #** (never by Deposit date — an unconfirmed semi-monthly check's Deposit date rolls
  forward each business day); tblDebts BT
  plan; tblOther; tblMonths[Month closed?]; **tblPlanLock** and **tblPaydayPlan — append only**.
- **Payday plan snapshot (tblPaydayPlan, append only):** when the weekly PNC balance is saved dated on/after the current
  plan checkpoint (tblExportMeta[currentPayday] — a payday, or the anchor = the latest entry's date), the Excel panel adds
  that checkpoint's plan in one call — `START` (tblCashLog[Expected balance] − [Paychecks since]), `PAYCHECK` ([Paychecks since]) and
  one row per tblRegister row with Payday amount > 0 (Key = RowID). Never edited or deleted; skipped if a non-auto-pay
  payment is already dated on/after the payday. The card's Plan column reads it; the note lists the deviations.
- **Payment gate (v4.4):** Record payment / Mark paid are refused until a PNC balance is saved dated **on or after the
  latest payday on or before today**, whatever day of the week (`payGate` → `pncOnOrAfter(paydayOn(META.asOf))`); the
  payment's own date doesn't matter. Paydays = tblPaychecks[Deposit date] where [Amount used] > 0. The v9 workbook has
  the same rule as data validation on This Month[Paid date] / [Extra paid date] (names GatePayday / WeeklyGateOK).
- **Weekly update (v4.4, was the Friday update):** one per Saturday–Friday week, usually Friday or the day a paycheck
  lands. Week picker for the month; "Balances as of" defaults to today, earlier days allowed (with a note), future days
  refused; heading "Week of Sat m/d – Fri m/d". Lists every paycheck with Deposit date after the previous PNC entry and
  up to the entry date (Amount that landed + Date it landed, "Same as expected"). Paychecks with Status "LATE — not
  confirmed" get a Confirm box (Weekly update, This month, panel Today). The three weekly WARN checks are found in
  tblExportChecks by the words in [Check], never by row number. Old `#friday` links open the Weekly update.
- **Paycheck plan (v4.4):** one card per Valid tblExportPlan row in the month (24 rows in v8) plus the month's other
  paydays; labels `ddd m/d`; who = both / "John only" / "Stephanie only", or "Weekly update" for an anchor that isn't a
  payday.
- **Pay bills early (v4.3):** a payment dated after today is recorded as scheduled; the form adds **Money left PNC on**
  (tblRegister[Left PNC on], optional, ≤ today and ≤ the date paid, default today, blank = the bank hasn't taken it yet).
  The workbook uses Eff paid date = the earlier of Left PNC on and Paid date for all cash math. Re-dating a payment to
  today or earlier keeps a saved Left PNC on only if it is on/before the new date. Clear payment / Undo clear it too.
  These rows have Status "Scheduled …", Badge tone blue → a blue pill with a dashed border (`p-sched`), unlike Auto pay.
  Once the money has left PNC (tblRegister[Remaining] = 0) a Scheduled row counts as paid (`isPaid`: Paid filter, paid
  counts, amount shown as paid) and keeps its Scheduled badge; not yet taken (Remaining > 0) → To do.
- **Bill list order:** `tblRegister[Sort]` (the workbook's due-date order key, earliest first), Due date as a tie-break.
  No category headings; the category (`groupOf`: Last month's bills or tblRegister[Category]) is a small tag after the name.
- **Weekly update groups:** tblDebts rows with Show = Yes, in **table row order**, grouped by heading:
  Active · Expected $0 Balance — type 0 to confirm · Balance Transfer (category = tblDebts[Category now], falling back
  to [Expected category]), then a read-only **Loans** group (Loan + Student Loan: latest balance and due day, no inputs —
  their balance comes from recorded payments; never saved by the weekly update, never counted in "All card balances
  entered"). Category now is also used on the Debts tab and Model details. Due days read 1st, 2nd, 3rd … and
  "last day" for 31. No card names are hard-coded.
- **Paycheck plan Actual column:** tblExportPlan[Actual start] / [Actual paid] / [Actual cash after], read by name; blank
  (future paydays) shows "—"; once a payday drops out of tblExportPlan, the next weekly tblCashLog row supplies it when the PNC entry was dated on the payday itself. A
  tblCashLog PNC entry dated that payday already includes the paycheck → Paycheck shows "incl.".
- **Colours:** one shared palette in `app.css` (`--pal-*`), copied from the workbook's This Month sheet; used by every view
  and the panel.
- **Status badges:** text = `tblRegister[Status]`, colour = `tblRegister[Badge tone]` (red / orange / yellow / blue /
  green / purple / none); the Status text splits red (OVERDUE → late) and yellow (Needs Paid → needs paid, else 6–10 days).
  The code never works out urgency from due dates.
- **Auto pay:** AUTO PAY tag, no Record payment / Set amount / Mark paid / Unlock; the model counts it paid on the draft date.
- **ESTIMATE tag:** Amount type = Variable, Amount known? = FALSE and Autopay bill = FALSE.
- **Monthly Story tab:** tblExportStory + tblExportCategory [Locked plan, Expected, Story variance] + tblRegister story
  columns. The waterfall ties to `[Bridge check]` = 0.
- **Auto-lock:** on load, the Excel panel checks the tblExportStory row with Status = "Current". If Plan locked? = FALSE
  (and no INCOME row exists for that month), it appends in one call one tblPlanLock row per tblRegister row of that month
  with Applies = TRUE (Key = RowID, Month, Type = Source, Locked amount = Plan now, Locked on = now,
  Note "Auto-locked by dashboard") and then `INCOME|yyyy-mm` (Locked amount = Income plan now). Existing rows are never
  edited or deleted.
- **Refresh:** changing month or saving anything re-reads every table.
- **Variance rule:** % only — `|paid − budget| > variancePct × budget` (variancePct from tblExportMeta).

Code only; no data lives in this repo.

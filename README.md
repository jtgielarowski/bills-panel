# bills-panel

Excel side panel (`taskpane.html` + `pane.js`) and full dashboard (`dashboard.html` + `full.js`) for the
household bills & paychecks model. Shared logic is in `core.js`.

**Dashboard v4.3 · workbook:** `Gielarowski Financial Model (v7).xlsx` (v4–v6 still load: v4/v5 have no saved payday
plans, and a workbook without tblRegister[Left PNC on] simply doesn't show "Money left PNC on"). The add-in has no file
path: it reads whichever workbook is open in Excel, so open v7 and use Home ▸ Bills & Paychecks. Files load with cache
key `?v=20261127-1`
(bump it in `dashboard.html` and `taskpane.html` on every release so browsers fetch the new files).

- **Reads:** tblExportMeta, tblExportPlan, tblExportCardPlan, tblExportHistory, tblExportCategory, tblExportChecks,
  tblExportStory, tblRegister, tblDebts, tblCardLog, tblCashLog, tblOther, tblPaychecks, tblMonths, tblDadHistory,
  tblDadSchedule, tblPlanLock, tblPaydayPlan (optional). Blank rows are skipped.
- **Writes (input columns only, never calculated columns):** tblRegister payment inputs (Record payment: Paid date,
  Paid amount, Extra paid date / amount, Reason if different, Notes, **Left PNC on** — the last one only when the
  workbook has the column) — only where
  `tblRegister[Record allowed]` = TRUE, or to correct a saved payment, and **never** an auto pay row
  (`tblRegister[Autopay bill]` = TRUE); tblRegister[Statement amount] alone (Set amount — unpaid Variable bills, never
  marks paid, never locks); tblCardLog / tblCashLog (Date, PNC balance, Note); tblPaychecks[Actual amount]; tblDebts BT
  plan; tblOther; tblMonths[Month closed?]; **tblPlanLock** and **tblPaydayPlan — append only**.
- **Payday plan snapshot (tblPaydayPlan, append only):** when a payday's PNC balance is saved, the Excel panel adds that
  payday's plan in one call — `START` (tblCashLog[Expected balance] − [Paychecks since]), `PAYCHECK` ([Paychecks since]) and
  one row per tblRegister row with Payday amount > 0 (Key = RowID). Never edited or deleted; skipped if a non-auto-pay
  payment is already dated on/after the payday. The card's Plan column reads it; the note lists the deviations.
- **Payment gate:** Record payment / Mark paid are refused until the PNC balance is saved for the latest payday on or before
  the payment date — for a payment dated after today, the latest payday on or before **today** (`payGate` uses
  `paydayOn(min(date, META.asOf))`). The workbook has the same rule as data validation on This Month[Paid date] /
  [Extra paid date].
- **Pay bills early (v4.3):** a payment dated after today is recorded as scheduled; the form adds **Money left PNC on**
  (tblRegister[Left PNC on], optional, ≤ today and ≤ the date paid, default today, blank = the bank hasn't taken it yet).
  The workbook uses Eff paid date = the earlier of Left PNC on and Paid date for all cash math. Re-dating a payment to
  today or earlier keeps a saved Left PNC on only if it is on/before the new date. Clear payment / Undo clear it too.
  These rows have Status "Scheduled …", Badge tone blue → a blue pill with a dashed border (`p-sched`), unlike Auto pay.
  Once the money has left PNC (tblRegister[Remaining] = 0) a Scheduled row counts as paid (`isPaid`: Paid filter, paid
  counts, amount shown as paid) and keeps its Scheduled badge; not yet taken (Remaining > 0) → To do.
- **Bill list order:** `tblRegister[Sort]` (the workbook's due-date order key, earliest first), Due date as a tie-break.
  No category headings; the category (`groupOf`: Last month's bills or tblRegister[Category]) is a small tag after the name.
- **Friday update groups:** tblDebts rows with Show = Yes, in **table row order**, grouped by heading:
  Active · Expected $0 Balance — type 0 to confirm · Balance Transfer (category = tblDebts[Category now], falling back
  to [Expected category]), then a read-only **Loans** group (Loan + Student Loan: latest balance and due day, no inputs —
  their balance comes from recorded payments; never saved by the Friday update, never counted in "All card balances
  entered"). Category now is also used on the Debts tab and Model details. Due days read 1st, 2nd, 3rd … and
  "last day" for 31. No card names are hard-coded.
- **Paycheck plan Actual column:** tblExportPlan[Actual start] / [Actual paid] / [Actual cash after], read by name; blank
  (future paydays) shows "—"; once a payday drops out of tblExportPlan, the next Friday's tblCashLog row supplies it. A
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

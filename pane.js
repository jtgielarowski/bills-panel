/* =============================================================================
   Bills & Paychecks — Excel side panel
   Narrow, guided view of the weekly job: what to pay today, the Weekly update,
   and recording payments. "Open full dashboard" opens the complete dashboard in
   a large Excel window. Shared logic lives in core.js.
   ============================================================================= */
"use strict";
state.pane = "today";      // today | weekly | bills
state.billFilter = "todo"; // todo | paid | all
let fullDialog = null;

/* ------------------------------------------------------------------ render */
function render() {
  document.querySelectorAll(".p-tab").forEach(t => t.setAttribute("aria-selected", String(t.dataset.pane === state.pane)));
  const v = { today: paneToday, weekly: paneWeekly, bills: paneBills }[state.pane];
  $("#app").innerHTML = keyLine() + v();
  const fails = +META.checksFailing || 0, warns = +META.checksWarning || 0;
  $("#pStatus").innerHTML = `<span>${fmtD(META.asOf, { weekday: "short", month: "short", day: "numeric" })}</span>
    <button class="p-health ${fails ? "bad" : warns ? "warn" : ""}" data-act="open-details" title="Open the model checks"><span class="dot"></span>${fails ? `${fails} check${fails === 1 ? "" : "s"} failing` : warns ? `Checks OK · ${warns} warning${warns === 1 ? "" : "s"}` : "Checks OK"}</button>`;
}

const pKpi = (label, value, sub, cls = "") => `<div class="p-kpi"><div class="kpi-label">${label}</div><div class="p-kpi-v ${cls}">${value}</div><div class="p-kpi-s">${sub}</div></div>`;

const isPaydayP = d => paydays.some(p => p.date === d);
function paneToday() {
  const vm = monthKey(META.asOf), k = kpis(vm), cur = META.currentPayday, curPlan = planFor(cur);
  const payRows = reg().filter(r => (+r["Payday amount"] || 0) > 0 || (effDate(r) === META.asOf && isPaid(r)));
  const toPay = payRows.filter(r => r.Remaining > 0), toMark = toPay.filter(r => !isAutoBill(r));
  const routine = weeklyRoutine();
  const nextP = META.nextPayday, nextRows = reg().filter(r => r["Planned date"] === nextP && r.Remaining > 0);
  const planAmt = r => (+r["Remaining must"] || 0) + (+r["Extra planned"] || 0), nextPlan = planFor(nextP);
  const eom = endOfMonth(vm);
  return `
  ${lateBlock(true)}
  <section class="p-card payday">
    <div class="payday-head"><h2>Pay today · ${isPaydayP(cur) ? "payday" : "from"} ${dmd(cur)}</h2><span>${toMark.length ? `${toMark.length} to pay` : "All done"}${toPay.length > toMark.length ? ` · ${toPay.length - toMark.length} auto pay` : ""}</span></div>
    ${payRows.length ? `<ul class="p-list">${payRows.map(r => {
      const done = r.Remaining <= 0, st = status(r);
      return `<li class="${done ? "done" : ""}">
        <div class="p-li-main"><div class="pl-name">${esc(r.Bill)}</div>
          <div class="pl-note"><span class="pill st ${st.c}">${esc(st.t)}</span>${autoTag(r)}${amountBadge(r)}<span>due ${shortD(r["Due date"])}</span></div></div>
        <div class="p-li-side"><div class="pl-amt">${money(done ? r["Paid total"] : r["Payday amount"])}</div>
          ${rowAction(r)}</div>
      </li>`; }).join("")}</ul>` : `<p class="empty">Nothing to pay from this payday.</p>`}
    <div class="p-foot-note">${toPay.length ? `Total <b class="money">${money(sum(toPay, r => r["Payday amount"]))}</b> · ` : ""}After paying, PNC should have about <b class="money">${money(curPlan ? curPlan["Cash after"] : null)}</b> until ${fmtD(nextP, { weekday: "short", month: "short", day: "numeric" })}.</div>
  </section>

  <section class="p-card p-pad">
    <h3 class="p-h">This week's steps <small class="hint">${esc(weekLabel(META.asOf))}</small></h3>
    <ul class="checklist">${routine.map((x, i) => `<li>${statusMark(x)}<div><div class="ck-label">${x.label}</div><div class="ck-note">${i < 2 && !x.on ? `<button class="linkish" data-act="go-pane" data-pane="weekly">Do it now →</button>` : x.note.replace(" tab", "")}</div></div></li>`).join("")}</ul>
  </section>

  <section class="p-kpis" aria-label="Key numbers">
    ${pKpi("Left at month end", money(k.left, 0), "if everything goes to plan", "v-good")}
    ${pKpi("Lowest balance ahead", money(k.low ? k.low["Cash after"] : null, 0), k.low ? `${shortD(k.low.Payday)} · cushion ${money(META.cushion, 0)} ${k.low["Cash after"] >= META.cushion ? "✓" : "— short"}` : "", k.low && k.low["Cash after"] < META.cushion ? "v-bad" : "v-good")}
    ${pKpi("Bills paid", `${k.paidN} of ${k.total}`, `${monthName(vm, { month: "long" })}, incl. last month's`)}
    ${pKpi("Needs attention", `${k.late} urgent`, `${k.soon} more due soon (orange)`, k.late ? "v-bad" : "")}
  </section>

  <details class="p-card p-pad p-more">
    <summary><span>Next payday · ${dmd(nextP)}</span><span class="money">${nextRows.length} bills · ${money(nextPlan ? planOut(nextPlan) : sum(nextRows, planAmt), 0)}</span></summary>
    <ul class="p-mini">${nextRows.map(r => `<li><span>${esc(r.Bill)}${autoTag(r)} <span class="pill st ${status(r).c}">${esc(status(r).t)}</span></span><span class="money">${money(planAmt(r))}</span></li>`).join("") || "<li>Nothing planned yet.</li>"}</ul>
  </details>

  <details class="p-card p-pad p-more">
    <summary><span>End of ${monthName(vm, { month: "long" })}</span><span>${eom.filter(x => x.on).length} of 3 done</span></summary>
    <ul class="checklist" style="margin-top:10px">${eom.map(x => `<li>${statusMark(x)}<div><div class="ck-label">${x.label}</div><div class="ck-note">${x.note}</div></div></li>`).join("")}</ul>
    ${!eom[2].on ? `<button class="btn small" style="margin-top:10px" data-act="close-month" data-month="${vm}">Mark ${monthName(vm, { month: "long" })} closed</button>` : ""}
  </details>`;
}

function paneWeekly() {
  const vm = state.vm, picker = weekPicker(vm), i = weeklyInfo(state.wk.date);
  const row = d => { const sv = i.saved[d.Name], prev = DB.tblCardLog.filter(l => l["Card or loan"] === d.Name && isVal(l.Balance) && l.Date < i.date).at(-1); return `<div class="p-card-row">
      <div class="p-cr-name"><b>${esc(d.Name)}</b><span class="hint">${prev ? `${money(prev.Balance)} on ${dmd(prev.Date)}` : "no earlier balance"}</span></div>
      <label class="p-in">Balance${weeklyField(i, `bal-${d.DebtID}`, `${d.Name} balance`, sv ? sv.Balance : null, "0 if $0")}</label>
      <label class="p-in">Minimum${weeklyField(i, `min-${d.DebtID}`, `${d.Name} minimum`, sv ? sv.Minimum : null, isVal(d["Latest minimum"]) ? `keep ${d["Latest minimum"]}` : "")}</label>
      ${catOf(d) === "Balance Transfer" ? `<div class="bt-ro">${esc(btPlanText(d))}<small>Only John changes this (full dashboard ▸ Detailed).</small></div>` : ""}
    </div>`; };
  let cardsHtml = "";
  for (const grp of weeklyGroups(i.cards)) {   // tblDebts row order; headings from WEEKLY_HEAD (Category now)
    cardsHtml += `<div class="p-subhead">${esc(grp.head)}</div>`;
    cardsHtml += grp.items.map(row).join("");
  }
  // Loans: read-only (balance comes from recorded payments) — no inputs, never saved by the weekly update.
  const loanGroups = weeklyGroups(weeklyLoans());   // one "Loans" group (Loan + Student Loan); the card title is its heading
  const loansHtml = loanGroups.map(grp => `${loanGroups.length > 1 ? `<div class="p-subhead">${esc(grp.head)}</div>` : ""}${grp.items.map(d => `<div class="p-card-row p-loan-ro">
      <div class="p-cr-name"><b>${esc(d.Name)}</b>${isVal(d["Due day"]) ? `<span class="hint">due ${dueText(d["Due day"])}</span>` : ""}</div>
      <div class="p-ro-val"><span class="hint">Latest balance</span><b class="money">${isVal(d["Latest balance"]) ? money(d["Latest balance"]) : "—"}</b></div>
    </div>`).join("")}`).join("");
  const pcs = i.date ? paycheckCard(i, true) : "";
  return `<div class="p-monthnav"><button class="icon-btn" data-act="prev-month" aria-label="Previous month">‹</button><b>${monthName(vm)}</b><button class="icon-btn" data-act="next-month" aria-label="Next month">›</button></div>
  ${lateBlock(true)}
  <h3 class="p-h p-wk-head">${esc(weeklyHeading(i))}</h3>
  ${checksBlock()}
  ${picker}
  ${i.state === "future" ? `<div class="p-stack">${i.date ? weeklyBanner(i) : ""}${pcs ? `<section class="p-card p-pad">${pcs}</section>` : ""}</div>` : `<form data-form="weekly" class="p-stack">
    ${i.date ? weeklyBanner(i) : ""}
    <section class="p-card p-pad">${weeklyDateField(i)}</section>
    <section class="p-card p-pad">
      <label class="p-in big">${esc(PNC_LABEL)}${weeklyField(i, "bank", "PNC available balance", i.bank ? i.bank["PNC balance"] : null)}</label>
      <p class="hint" style="margin:6px 0 0">The plan expected ${money(META.expectedBankToday)} today.</p>
      ${midweekCard(i.bank)}
    </section>
    ${pcs ? `<section class="p-card p-pad">${pcs}</section>` : ""}
    <section class="p-card">
      <h3 class="p-h p-pad-x">Every card, every week</h3>
      <p class="hint p-pad-x" style="margin:-2px 0 6px">Current balance and minimum, before paying. Type 0 for a card at $0.</p>
      ${cardsHtml}
    </section>
    ${loansHtml ? `<section class="p-card">
      <h3 class="p-h p-pad-x">${esc(loanGroups.length === 1 ? loanGroups[0].head : "Loans")}</h3>
      <p class="hint p-pad-x" style="margin:-2px 0 6px">Nothing to type — the balance comes from the payments you record.</p>
      ${loansHtml}
    </section>` : ""}
    ${i.editable ? `<div class="p-sticky"><button class="btn primary wide" type="submit">Save weekly update</button></div>` : ""}
  </form>`}`;
}

function paneBills() {
  const vm = state.vm;
  let rows = viewRows(vm).sort(byDue);   // v4.3: due-date order (tblRegister[Sort]); paid rows stay in place
  const counts = { todo: rows.filter(r => r.Remaining > 0 || needsBalance(r)).length, paid: rows.filter(isPaid).length, all: rows.length };
  if (state.billFilter === "todo") rows = rows.filter(r => r.Remaining > 0 || needsBalance(r));
  if (state.billFilter === "paid") rows = rows.filter(isPaid);
  let html = "";
  for (const r of rows) {
    const st = status(r), amtOpen = state.amtRow === r.RowID, open = state.openRow === r.RowID || amtOpen, nb = needsBalance(r);
    // Auto pay rows are shown but can't be opened (never written to). Other rows open the payment form when the
    // workbook allows recording (Record allowed) or to unlock a saved payment.
    const act = nb ? `data-act="go-pane" data-pane="weekly"` : (recordOk(r) || canUnlock(r)) ? `data-act="open-row" data-id="${esc(r.RowID)}"` : `data-id="${esc(r.RowID)}" aria-disabled="true"`;
    html += `<li class="p-bill ${open ? "open" : ""} ${isAutoBill(r) ? "auto" : ""}">
      <button class="p-bill-btn" ${act} aria-expanded="${open}">
        <span class="pill st ${st.c}">${esc(st.t)}</span>
        <span class="p-bill-name">${esc(r.Bill)} ${groupTag(r, vm)}${typeTag(r)}${autoTag(r)}<small>${isAutoBill(r) ? `${esc(r["Pay from"] || "")} · nothing to record` : r["Paid date"] ? `🔒 Paid ${shortD(r["Paid date"])} · ${open ? "unlocked" : "tap to unlock"}` : `due ${shortD(r["Due date"])} · ${esc(r["Pay from"] || "")}`}</small></span>
        ${isPaid(r) ? `<span class="amts"><span class="sug">${money(r["Paid total"])}</span><span class="sub">${varText(r) ? esc(varText(r)) : r["Paid date"] ? "paid" : "auto-paid"}</span></span>`
          : nb ? `<span class="amts"><span class="sub">enter balance</span></span>`
          : `<span class="amts"><span class="sug">${money(sugOf(r))}</span><span class="sub">${typeOf(r) === "Card" ? `min <b>${money(minOf(r))}</b>` : isVarBill(r) ? amountBadge(r) : esc(basisOf(r))}</span>${knownDiff(r)}</span>`}
      </button>
      ${open && (recordOk(r) || canUnlock(r)) ? `<div class="p-form">${amtOpen ? amountForm(r) : payForm(r)}${source.kind === "excel" ? `<button class="linkish" type="button" data-act="show-row" data-id="${esc(r.RowID)}">Show this row in the workbook</button>` : ""}</div>` : ""}
    </li>`;
  }
  return `<div class="p-monthnav"><button class="icon-btn" data-act="prev-month" aria-label="Previous month">‹</button><b>${monthName(vm)}</b><button class="icon-btn" data-act="next-month" aria-label="Next month">›</button></div>
    <p class="hint" style="margin:0"><b>Suggested</b> = what the plan says to pay · <b>min</b> = the least you can pay. ${'<span class="typ fixed">FIXED</span>'} same every time · <span class="typ var">VARIABLE</span> set the amount when the bill arrives · <span class="typ card">CARD</span> credit card · <span class="tag autopay" style="margin:0">Auto pay</span> the bank drafts it — nothing to record</p>
    <div class="seg p-seg" role="group" aria-label="Show">${[["todo", "To pay"], ["paid", "Paid"], ["all", "All"]].map(([k, l]) => `<button data-act="filter" data-f="${k}" aria-pressed="${state.billFilter === k}">${l} <span class="hint">${counts[k]}</span></button>`).join("")}</div>
    ${statusKey()}
    <ul class="p-bills">${html || `<li class="empty">${state.billFilter === "todo" ? "Everything this month is paid. 🎉" : "Nothing here."}</li>`}</ul>`;
}

/* ------------------------------------------------------------------ full dashboard window */
function openFull(view = "month") {
  if (!Office.context.requirements.isSetSupported("DialogApi", "1.2")) { toast("This version of Excel can't open the full dashboard window. Update Excel (Help ▸ Check for Updates)."); return; }
  if (fullDialog) { try { fullDialog.close(); } catch (e) {} fullDialog = null; }
  const url = new URL(`dashboard.html?host=dialog#${view}`, location.href).href;
  Office.context.ui.displayDialogAsync(url, { height: 92, width: 92, promptBeforeOpen: false }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) { toast(`Couldn't open the full dashboard (${esc(res.error.message)}).`); return; }
    fullDialog = res.value;
    fullDialog.addEventHandler(Office.EventType.DialogMessageReceived, onDialogMessage);
    fullDialog.addEventHandler(Office.EventType.DialogEventReceived, () => { fullDialog = null; });
  });
}
const DIALOG_CHUNK = 24000;
sendData.seq = 0;
function sendData() {
  if (!fullDialog) return;
  const s = JSON.stringify(DB), n = Math.ceil(s.length / DIALOG_CHUNK), id = ++sendData.seq;
  for (let i = 0; i < n; i++) fullDialog.messageChild(JSON.stringify({ t: "chunk", id, i, n, s: s.slice(i * DIALOG_CHUNK, (i + 1) * DIALOG_CHUNK) }));
}
async function onDialogMessage(arg) {
  let m; try { m = JSON.parse(arg.message); } catch (e) { return; }
  if (m.t === "get") {                         // the full dashboard asks for data (start, month change, after a save): re-read first
    if (Date.now() >= busyUntil) { try { await reload(); render(); } catch (e) { console.warn(e); } }
    sendData();
  }
  if (m.t === "close") { fullDialog.close(); fullDialog = null; }
  if (m.t === "write") {
    let ok = true, err = "";
    busyUntil = Date.now() + 60000;
    try { await source.write(m.change); await reload(); } catch (e) { ok = false; err = e.message || String(e); }
    finally { busyUntil = Date.now() + 1500; }
    if (ok && m.change.table === "tblCashLog") { try { await autoSnapPlan(); } catch (e) { console.warn("Plan snapshot failed", e); } }
    render();
    fullDialog && fullDialog.messageChild(JSON.stringify({ t: "ack", id: m.id, ok, err }));
  }
}

/* ------------------------------------------------------------------ live refresh when someone types in the workbook */
let refreshTimer = null;
function scheduleRefresh() {
  if (Date.now() < busyUntil) return;          // our own write
  clearTimeout(refreshTimer);
  refreshTimer = setTimeout(async () => { await reload(); try { await autoSnapPlan(); } catch (e) { console.warn("Plan snapshot failed", e); } render(); sendData(); }, 700);
}
async function watchWorkbook() {
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.7")) return;
  await Excel.run(async ctx => {
    ["tblRegister", "tblCardLog", "tblCashLog", "tblOther", "tblMonths", "tblDebts", "tblPaychecks", "tblPlanLock"].forEach(n => ctx.workbook.tables.getItem(n).onChanged.add(scheduleRefresh));
    const pp = ctx.workbook.tables.getItemOrNullObject("tblPaydayPlan"); await ctx.sync();
    if (!pp.isNullObject) pp.onChanged.add(scheduleRefresh);
    await ctx.sync();
  });
}

/* ------------------------------------------------------------------ events */
document.addEventListener("click", async e => {
  const t = e.target.closest("[data-act], .p-tab"); if (!t) return;
  if (t.classList.contains("p-tab")) { state.pane = t.dataset.pane; state.openRow = null; render(); window.scrollTo({ top: 0 }); return; }
  const act = t.dataset.act, row = t.dataset.id ? reg().find(r => r.RowID === t.dataset.id) : null;
  if (act === "go-pane") { state.pane = t.dataset.pane; state.openRow = null; render(); window.scrollTo({ top: 0 }); }
  if (act === "refresh") { await guarded(async () => { await reload(); }); render(); sendData(); toast("Refreshed from the workbook."); if (await autoLockPlan()) { render(); sendData(); } if (await autoSnapPlan()) { render(); sendData(); } }
  if (act === "go-weekly" || act === "go-friday") { state.pane = "weekly"; state.openRow = null; render(); window.scrollTo({ top: 0 }); }
  if (act === "open-full") openFull("month");
  if (act === "open-details") openFull("details");
  if (act === "prev-month" || act === "next-month") { state.vm = addMonths(state.vm, act === "prev-month" ? -1 : 1); state.openRow = null; await refreshData(); render(); }
  if (act === "filter") { state.billFilter = t.dataset.f; state.openRow = null; render(); }
  if (act === "open-row" && row && !recordOk(row) && !canUnlock(row)) return;
  if (act === "open-row") { const was = state.openRow === row.RowID || state.amtRow === row.RowID; state.amtRow = null; state.openRow = was ? null : row.RowID; render(); const f = document.querySelector(`[data-form="pay"] input`); if (f) f.focus(); }
  if (act === "close-row") { state.openRow = null; render(); }
  if (["open-amount", "open-pay", "quick-pay", "unlock-row"].includes(act) && row && isAutoBill(row)) return;   // auto pay: never written
  if (act === "open-amount") { state.pane = "bills"; state.billFilter = "todo"; state.vm = row.Month < monthKey(META.asOf) ? monthKey(META.asOf) : state.vm; state.openRow = null; state.amtRow = row.RowID; render(); const x = document.querySelector('[data-form="amount"] input'); if (x) { x.scrollIntoView({ block: "center" }); x.focus(); } }
  if (act === "close-amount") { state.amtRow = null; render(); }
  if (act === "clear-amount") { await clearAmount(t.dataset.id); sendData(); }
  if (act === "show-row") await ExcelSource.select("tblRegister", row.RowID);
  if (act === "quick-pay") { row._paidToday = true; await writeRow(row, { "Paid date": META.asOf, "Paid amount": +row["Payday amount"] }, `Marked ${esc(row.Bill)} paid · ${money(row["Payday amount"])}`); }
  if (act === "undo-row") await writeRow(row, { "Paid date": null, "Paid amount": null, ...leftPncClear() }, `Cleared the payment for ${esc(row.Bill)}`);
  if (act === "unlock-row") { state.pane = "bills"; state.vm = row.Month < monthKey(META.asOf) ? monthKey(META.asOf) : state.vm; state.billFilter = "paid"; state.openRow = row.RowID; render(); const f = document.querySelector(`[data-form="pay"]`); if (f) f.scrollIntoView({ block: "center" }); }
  if (act === "open-pay") { state.pane = "bills"; state.vm = row.Month < monthKey(META.asOf) ? monthKey(META.asOf) : state.vm; state.billFilter = "todo"; state.openRow = row.RowID; render(); const f = document.querySelector(`[data-form="pay"]`); if (f) f.scrollIntoView({ block: "center" }); }
  if (act === "pay-clear") { await clearPaycheck(JSON.parse(t.dataset.key)); sendData(); }
  if (act === "pick-week") { pickWeek(t.dataset.week); render(); }
  if (act === "unlock-weekly") { state.wk.unlocked = true; render(); const x = document.querySelector('[data-form="weekly"] input[type="number"]'); if (x) x.focus(); }
  if (act === "lock-weekly") { state.wk.unlocked = false; render(); }
  if (act === "clear-row") { state.openRow = null; await writeRow(row, { "Paid date": null, "Paid amount": null, "Extra paid date": null, "Extra paid amount": null, "Reason if different": null, ...leftPncClear() }, `Cleared the payment for ${esc(row.Bill)}`); }
  if (act === "close-month") await closeMonth(t.dataset.month);
  if (["quick-pay", "undo-row", "clear-row", "close-month"].includes(act)) sendData();
});
document.addEventListener("submit", async e => {
  e.preventDefault();
  const f = e.target;
  if (f.dataset.form === "pay") await submitPay(f);
  if (f.dataset.form === "amount") await submitAmount(f);
  if (f.dataset.form === "weekly") await saveWeekly(new FormData(f), weeklyInfo(state.wk.date));
  if (f.dataset.form === "latepay") await saveLatePay(f);
  sendData();
});

/* ------------------------------------------------------------------ start */
(async () => {
  const show = html => { $("#app").innerHTML = `<section class="p-card p-pad">${html}</section>`; };
  if (window.Office) await Office.onReady();
  if (ExcelSource.available()) source = ExcelSource;
  else if (!window.__SAMPLE__) { show(`<h3 class="p-h">Open this inside Excel</h3><p class="note">This panel works inside the budget workbook. Open the workbook in Excel and click <b>Bills &amp; Paychecks</b> on the Home tab.</p>`); return; }
  try { DB = await source.load(); }
  catch (e) {
    show(`<h3 class="p-h">This workbook isn't the budget model</h3><p class="note">The panel couldn't find the tables it needs (${esc(e.message)}). Open the budget workbook and click <b>Refresh</b>.</p><button class="btn" data-act="refresh">Refresh</button>`);
    return;
  }
  index(); render();
  if (source.kind === "excel") {
    try { if (await autoLockPlan()) render(); } catch (e) { console.warn("Auto-lock failed", e); }
    try { if (await autoSnapPlan()) render(); } catch (e) { console.warn("Plan snapshot failed", e); }
    try { Office.context.document.settings.set("Office.AutoShowTaskpaneWithDocument", true); Office.context.document.settings.saveAsync(); } catch (e) {}
    try { await watchWorkbook(); } catch (e) { console.warn("Change tracking unavailable", e); }
  }
})();

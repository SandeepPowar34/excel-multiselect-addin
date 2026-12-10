/*
 * Hemsworth Submit buttons (ribbon: Home → Submit plan / Submit approvals / Submit timesheet).
 * Same rules as the cloud scripts (cloud_tracker.ts, cloud_timesheet.ts), run in the browser with the
 * user's own login: read everything once, work out the save, write once. Takes a few seconds.
 * All sheets are unprotected, so no protection handling here.
 */
const HW_GO = 'Submit now';
let hwBusy = false;

function hwNowIST() { return (Date.now() + 330 * 60000) / 86400000 + 25569; }
function hwFmt(n) {
  const t = new Date(Math.round((n - 25569) * 86400000));
  const m = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return `${t.getUTCDate()}-${m[t.getUTCMonth()]}-${t.getUTCFullYear()}`;
}
function hwDone(v) {
  if (v === true) return true;
  const s = String(v).trim().toLowerCase();
  return s === 'true' || s === 'done' || s === 'yes' || s === '✓' || s === 'completed';
}
function hwLoad(rg) { rg.load('values'); return rg; }
// the cloud dropdown cell: if someone also picked "Submit now", put it back so the cloud does not save twice
function hwResetGate(cell, idle) {
  if (String(cell.values[0][0]).trim().indexOf(HW_GO) === 0) cell.values = [[idle]];
}

/* ---------------- Capacity Planner → Plan Data (newest on top) ---------------- */
async function hwPlan(ctx) {
  const wb = ctx.workbook;
  const ws = wb.worksheets.getItem('Capacity Planner');
  const pd = wb.worksheets.getItem('Plan Data');
  const msg = ws.getRange('B23');
  const say = (t, good) => {
    msg.values = [[t]];
    msg.format.font.color = good ? '#2E7D32' : '#C00000';
    msg.format.font.bold = true;
  };
  const gate = hwLoad(ws.getRange('Q1'));
  const b6 = hwLoad(ws.getRange('B6'));
  const f6 = hwLoad(ws.getRange('F6'));
  const form = hwLoad(ws.getRange('B15:O22'));
  const pdC = hwLoad(pd.getRange('C4:C5003'));
  const head = pd.getRange('B4:T4'); head.load('formulas');
  say('Saving…', true);
  await ctx.sync();
  hwResetGate(gate, 'Submit plan ▾');

  const proj = String(b6.values[0][0]).trim();
  const client = String(f6.values[0][0]).trim();
  if (proj === '' || client === '') { say('⚠ Pick a project first. Nothing was saved.', false); return; }
  const data = []; const rem = []; let bad = 0;
  form.values.forEach(r => {
    const filled = String(r[1]) !== '' || String(r[2]) !== '' || String(r[3]) !== '';
    if (!filled) return;
    if (String(r[13]).indexOf('✓') !== 0) { bad++; return; }
    data.push([proj, String(r[0]), String(r[6]), Number(r[1]), Number(r[2]), Number(r[5])]);
    rem.push(String(r[8]));
  });
  if (bad > 0) { say(`⚠ ${bad} row(s) show a warning in Check. Fix them, then press Submit plan again. Nothing was saved.`, false); return; }
  if (data.length === 0) { say('⚠ Nothing to save. Fill Planned Start Date, Planned End Date and Hours / Day for at least one person.', false); return; }
  let last = 0;
  pdC.values.forEach((r, i) => { if (String(r[0]) !== '') last = i + 1; });
  if (last + data.length > 5000) { say('⚠ Plan Data is full (5000 rows). Ask for more rows. Nothing was saved.', false); return; }

  const NC = 19; // B..T
  const isF = head.formulas[0].map(f => String(f).charAt(0) === '=');
  let old = [];
  if (last > 0) {
    const oldRg = hwLoad(pd.getRange(`B4:T${3 + last}`));
    await ctx.sync();
    old = oldRg.values;
  }
  const stamp = hwNowIST();
  const fresh = data.map((d, i) => {
    const r = new Array(NC).fill('');
    for (let k = 0; k < 6; k++) r[1 + k] = d[k]; // C..H
    r[13] = rem[i]; // O
    r[15] = stamp;  // Q
    return r;
  });
  const all = fresh.concat(old);
  if (!isF[0]) all.forEach((r, i) => { r[0] = i + 1; }); // S. No
  for (let c = 0; c < NC; c++) {
    if (isF[c]) continue;
    const letter = String.fromCharCode(66 + c);
    pd.getRange(`${letter}4:${letter}${3 + all.length}`).values = all.map(r => [r[c]]);
  }
  ['C15:E22', 'H15:I22', 'J15:N22'].forEach(a => ws.getRange(a).clear(Excel.ClearApplyTo.contents));
  ws.getRange('B6').values = [['']];
  msg.values = [['']];
}

/* ---------------- Approvals → Approval Data ---------------- */
async function hwApprovals(ctx) {
  const wb = ctx.workbook;
  const ws = wb.worksheets.getItem('Approvals');
  const ad = wb.worksheets.getItem('Approval Data');
  const msg = ws.getRange('T3');
  const say = t => { msg.values = [[t]]; };
  const gate = hwLoad(ws.getRange('I1'));
  const h1 = hwLoad(ws.getRange('H1'));
  const t5 = hwLoad(ws.getRange('T5'));
  const list = hwLoad(ws.getRange('B29:Q1028'));
  const adC = hwLoad(ad.getRange('C4:C20003'));
  say('Saving…');
  await ctx.sync();
  hwResetGate(gate, 'Submit approvals ▾');

  const date = h1.values[0][0];
  const shown = t5.values[0][0];
  if (typeof shown !== 'number' || (shown !== 1 && shown < 40000)) { say('⚠ Press Show not approved first. Nothing was saved.'); return; }
  const now4 = String(date) === '' ? 1 : (typeof date === 'number' ? Math.floor(date) : -1);
  if (now4 !== shown) { say('⚠ The date was changed after the list was loaded. Put it back or press Show not approved. Nothing was saved.'); return; }
  const data = []; let noRemark = 0; let stray = 0;
  list.values.forEach(r => {
    const decision = String(r[7]).trim();
    const remark = String(r[8]).trim();
    if (decision === '' && remark === '') return;
    if (String(r[9]) === '' || decision === '') { stray++; return; }
    if (decision !== 'Approved' && remark === '') { noRemark++; return; }
    data.push([Number(r[14]), String(r[0]), String(r[10]), String(r[12]), String(r[13]), String(r[11]), String(r[15]), Number(r[4]), decision, remark, 0, String(r[9])]);
  });
  if (noRemark > 0) { say(`⚠ ${noRemark} row(s) marked Need clarification have no Remarks. Add them, then press Submit approvals again. Nothing was saved.`); return; }
  if (stray > 0) { say(`⚠ ${stray} row(s) have Remarks without a Decision, or a Decision on an empty row (red). Fix them, then press Submit approvals again. Nothing was saved.`); return; }
  if (data.length === 0) { say('⚠ Nothing to save. Pick a Decision for at least one entry.'); return; }
  let last = 0;
  adC.values.forEach((r, i) => { if (String(r[0]) !== '') last = i + 1; });
  const first = 4 + last; const end = first + data.length - 1;
  if (end > 20003) { say('⚠ Approval Data is full (20000 rows). Ask for more rows. Nothing was saved.'); return; }
  const stamp = hwNowIST();
  data.forEach(r => { r[10] = stamp; });
  ad.getRange(`B${first}:M${end}`).values = data;
  ws.getRange('I29:J1028').clear(Excel.ClearApplyTo.contents);
  const okN = data.filter(r => r[8] === 'Approved').length;
  say(`✓ Saved: ${okN} approved, ${data.length - okN} need clarification.`);
}

/* ---------------- member Timesheet → Billable / Non-Billable / Submit log ---------------- */
function hwLayout(bcol) { // bcol = values of B10:B200
  for (let i = 0; i < bcol.length; i++) {
    if (String(bcol[i][0]).indexOf('Other work') === 0) { const t = 10 + i; return { last: t - 2, o1: t + 2, o2: t + 9 }; }
  }
  return { last: 0, o1: 0, o2: 0 };
}
function hwClearEntry(ts, L) {
  [`G10:G${L.last}`, `I10:I${L.last}`, `B${L.o1}:B${L.o2}`, `D${L.o1}:D${L.o2}`, `G${L.o1}:G${L.o2}`, `I${L.o1}:I${L.o2}`, `K10:M${L.last}`]
    .forEach(a => ts.getRange(a).clear(Excel.ClearApplyTo.contents));
  // untick Done (FALSE keeps the checkboxes)
  ts.getRange(`H10:H${L.last}`).values = Array.from({ length: L.last - 9 }, () => [false]);
  ts.getRange(`H${L.o1}:H${L.o2}`).values = Array.from({ length: L.o2 - L.o1 + 1 }, () => [false]);
}
async function hwTimesheet(ctx) {
  const wb = ctx.workbook;
  const ts = wb.worksheets.getItem('Timesheet');
  const sub = wb.worksheets.getItem('Submit');
  const bws = wb.worksheets.getItem('Billable');
  const nws = wb.worksheets.getItem('Non-Billable');
  const gate = hwLoad(ts.getRange('M4'));
  const c4 = hwLoad(ts.getRange('C4'));
  const bcol = hwLoad(ts.getRange('B10:B200'));
  const bvR = hwLoad(bws.getRange('C4:N3003'));
  const nvR = hwLoad(nws.getRange('C4:I2003'));
  const logR = hwLoad(sub.getRange('B15:G1014'));
  // E6 shows P10 while C4 still holds the date in P9
  const say = msg => { ts.getRange('P9:P10').values = [[c4.values[0][0]], [msg]]; };
  await ctx.sync();
  hwResetGate(gate, 'Submit timesheet ▾');
  say('Saving…');

  const dv = c4.values[0][0];
  if (typeof dv !== 'number' || dv < 46357) { say('Pick a date first.'); return; }
  const d = Math.floor(dv);
  const today = Math.floor(hwNowIST());
  if (d > today) { say('You cannot submit a future date. Nothing was saved.'); return; }
  const bv = bvR.values; const nv = nvR.values;
  // a date goes to the Team Lead once; it opens again only if a line on it is marked Need clarification
  let have = 0; let clar = 0;
  bv.forEach(r => { if (r[0] === d) { have++; if (String(r[8]) === 'Need clarification') clar++; } });
  nv.forEach(r => { if (r[0] === d) { have++; if (String(r[4]) === 'Need clarification') clar++; } });
  const L = hwLayout(bcol.values);
  if (have > 0 && clar === 0) {
    if (L.last > 0) hwClearEntry(ts, L);
    say(`✓ ${hwFmt(d).slice(0, -5).replace('-', ' ')} is already submitted to your Team Lead. Nothing was changed.`);
    return;
  }
  if (L.last === 0) { say('The Timesheet layout has changed (Other work title not found). Nothing was saved.'); return; }
  const b1 = hwLoad(ts.getRange(`B10:I${L.last}`));
  const b2 = hwLoad(ts.getRange(`B${L.o1}:I${L.o2}`));
  const nr = hwLoad(ts.getRange(`K10:M${L.last}`));
  await ctx.sync();

  const blocks = [{ first: 10, rows: b1.values }, { first: L.o1, rows: b2.values }];
  const bill = {}; const nb = {}; let problem = '';
  blocks.forEach(b => {
    b.rows.forEach((r, i) => {
      const row = b.first + i;
      const proj = String(r[0]).trim(); const act = String(r[2]).trim();
      const h = r[5]; const done = hwDone(r[6]); const rem = String(r[7]).trim();
      if (String(h) === '') {
        if (done) problem = problem || `Row ${row}: put the hours you worked on it to mark it Done.`;
        else if (rem !== '') problem = problem || `Row ${row}: remarks but no hours.`;
        else if (b.first === L.o1 && (proj !== '' || act !== '')) problem = problem || `Row ${row}: put the hours, or clear the line.`;
        return;
      }
      if (proj === '' || act === '') { problem = problem || `Row ${row}: pick the project and the activity.`; return; }
      if (typeof h !== 'number' || h < 0 || h > 24) { problem = problem || `Row ${row}: hours must be a number from 0 to 24.`; return; }
      const k = `${proj}|${act}`; const o = bill[k];
      if (o) { o.h += h; o.done = o.done || done; o.rem = [o.rem, rem].filter(x => x !== '').join('; '); }
      else bill[k] = { proj, act, h, done, rem };
    });
  });
  nr.values.forEach((r, i) => {
    const code = String(r[0]).trim(); const h = r[1]; const rem = String(r[2]).trim();
    if (code === '' && String(h) === '' && rem === '') return;
    if (code === '' || typeof h !== 'number' || h < 0 || h > 24) { problem = problem || `Non-billable row ${i + 10}: pick a code and put hours (0 removes a saved line).`; return; }
    const o = nb[code];
    if (o) { o.h += h; o.rem = [o.rem, rem].filter(x => x !== '').join('; '); }
    else nb[code] = { code, h, rem };
  });
  if (problem !== '') { say(`${problem} Nothing was saved.`); return; }
  const bKeys = Object.keys(bill); const nKeys = Object.keys(nb);
  if (bKeys.length === 0 && nKeys.length === 0) { say('Put your hours against the work you did first. Nothing was saved.'); return; }

  const bOld = {}; const nOld = {}; const bFree = []; const nFree = [];
  bv.forEach((r, i) => {
    if (r[0] === d) bOld[`${r[1]}|${r[5]}`] = { row: i + 4, h: Number(r[6]) || 0, st: String(r[8]), rem: String(r[7]), done: hwDone(r[10]) };
    else if (String(r[0]) === '') bFree.push(i + 4);
  });
  nv.forEach((r, i) => {
    if (r[0] === d) nOld[String(r[1])] = { row: i + 4, h: Number(r[2]) || 0, st: String(r[4]), rem: String(r[3]) };
    else if (String(r[0]) === '') nFree.push(i + 4);
  });
  bKeys.forEach(k => { const o = bOld[k]; if (o && o.st === 'Approved' && o.h !== bill[k].h) problem = problem || `${k.replace('|', ' ')} is already approved for ${hwFmt(d)}, so its hours cannot change.`; });
  nKeys.forEach(k => { const o = nOld[k]; if (o && o.st === 'Approved' && o.h !== nb[k].h) problem = problem || `${k} is already approved for ${hwFmt(d)}, so its hours cannot change.`; });
  if (problem !== '') { say(`${problem} Nothing was saved.`); return; }
  let bs = 0; let ns = 0;
  Object.keys(bOld).forEach(k => { bs += bill[k] ? 0 : bOld[k].h; });
  bKeys.forEach(k => { bs += bill[k].h; });
  Object.keys(nOld).forEach(k => { ns += nb[k] ? 0 : nOld[k].h; });
  nKeys.forEach(k => { ns += nb[k].h; });
  const billH = Math.round(bs * 100) / 100; const nbH = Math.round(ns * 100) / 100;
  const total = Math.round((billH + nbH) * 100) / 100;
  if (total < 8) { say(`${hwFmt(d)} would have ${total} hours. A day needs at least 8. Nothing was saved.`); return; }
  if (total > 8) { say(`${hwFmt(d)} would have ${total} hours. A day cannot be more than 8. Nothing was saved.`); return; }
  const bNew = bKeys.filter(k => !bOld[k] && bill[k].h > 0).length;
  const nNew = nKeys.filter(k => !nOld[k] && nb[k].h > 0).length;
  if (bFree.length < bNew || nFree.length < nNew) { say('The Billable or Non-Billable tab is full. Ask the admin. Nothing was saved.'); return; }
  let free = -1; const prev = [];
  logR.values.forEach((r, i) => {
    if (r[0] === d && r[5] === 'Submitted') prev.push(i + 15);
    if (free < 0 && String(r[0]) === '') free = i + 15;
  });
  if (free < 0) { say('The submission log is full. Ask the admin. Nothing was saved.'); return; }

  const now = hwNowIST(); let doneN = 0;
  bKeys.forEach(k => {
    const t = bill[k]; const o = bOld[k];
    if (o) {
      const r = o.row;
      if (t.h === 0) {
        bws.getRange(`C${r}:D${r}`).values = [['', '']];
        bws.getRange(`H${r}:J${r}`).values = [['', '', '']];
        bws.getRange(`M${r}:N${r}`).values = [[false, '']];
        return;
      }
      bws.getRange(`I${r}:J${r}`).values = [[t.h, t.rem !== '' ? t.rem : o.rem]];
      bws.getRange(`M${r}:N${r}`).values = [[t.done || o.done, now]];
    } else if (t.h > 0) {
      const r = bFree.shift();
      bws.getRange(`C${r}:D${r}`).values = [[d, t.proj]];
      bws.getRange(`H${r}:J${r}`).values = [[t.act, t.h, t.rem]];
      bws.getRange(`M${r}:N${r}`).values = [[t.done, now]];
    }
    if (t.done) doneN++;
  });
  nKeys.forEach(k => {
    const t = nb[k]; const o = nOld[k];
    if (o) {
      const r = o.row;
      if (t.h === 0) {
        nws.getRange(`C${r}:F${r}`).values = [['', '', '', '']];
        nws.getRange(`I${r}`).values = [['']];
        return;
      }
      nws.getRange(`E${r}:F${r}`).values = [[t.h, t.rem !== '' ? t.rem : o.rem]];
      nws.getRange(`I${r}`).values = [[now]];
    } else if (t.h > 0) {
      const r = nFree.shift();
      nws.getRange(`C${r}:F${r}`).values = [[d, t.code, t.h, t.rem]];
      nws.getRange(`I${r}`).values = [[now]];
    }
  });
  prev.forEach(r => { sub.getRange(`G${r}`).values = [['Reopened']]; });
  sub.getRange(`B${free}:G${free}`).values = [[d, billH, nbH, total, now, 'Submitted']];
  hwClearEntry(ts, L);
  say(`✓ ${total}h saved for ${hwFmt(d).slice(0, -5).replace('-', ' ')} and sent to your Team Lead${doneN > 0 ? ` · ${doneN} marked Done` : ''}`);
}

/* ---------------- ribbon wiring ---------------- */
function hwCommand(fn, sheetName) {
  return async (event) => {
    if (hwBusy) { event.completed(); return; }
    hwBusy = true;
    try {
      await Excel.run(async ctx => {
        const ws = ctx.workbook.worksheets.getItemOrNullObject(sheetName);
        await ctx.sync();
        if (ws.isNullObject) return; // button pressed in a workbook without that tab
        await fn(ctx);
        await ctx.sync();
      });
    } catch (e) {
      try {
        await Excel.run(async ctx => {
          const cell = { 'Capacity Planner': 'B23', 'Approvals': 'T3', 'Timesheet': 'P10' }[sheetName];
          ctx.workbook.worksheets.getItem(sheetName).getRange(cell).values = [['⚠ Could not save: ' + e.message]];
          await ctx.sync();
        });
      } catch (e2) { /* nothing more to do */ }
    } finally {
      hwBusy = false;
      event.completed();
    }
  };
}

if (typeof module !== 'undefined') module.exports = { hwLayout, hwFmt, hwDone };

if (typeof Office !== 'undefined') {
  Office.onReady(() => {
    if (!Office.actions) return;
    Office.actions.associate('submitPlan', hwCommand(hwPlan, 'Capacity Planner'));
    Office.actions.associate('submitApprovals', hwCommand(hwApprovals, 'Approvals'));
    Office.actions.associate('submitTimesheet', hwCommand(hwTimesheet, 'Timesheet'));
  });
}

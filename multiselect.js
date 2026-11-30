/*
 * Google-Sheets-style multi-select for Excel (web + desktop).
 * Watches chosen columns (found by header text) and, when a user picks one value from the
 * cell's dropdown, ADDS it to what was already in the cell; picking a value already present REMOVES it.
 * No data leaves the workbook. Runs in a shared runtime so it keeps listening with the pane closed.
 */
const CONFIG = [
  { sheet: 'Client Master', headerRow: 3, firstRow: 4, headers: ['States Operating In', 'List of Services'] },
];
const SEP = ', ';
const pending = new Set();   // cells we are writing ourselves (skip the echo event)
let watched = {};            // sheetName -> { firstRow, cols: Set(colIndex), names: [] }

function setStatus(text, ok) {
  const el = document.getElementById('status');
  if (el) { el.textContent = text; el.className = ok ? 'ok' : 'warn'; }
}

function colToIndex(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function parseAddress(address) {           // "K238" or "'Client Master'!K238"
  const a = address.includes('!') ? address.split('!').pop() : address;
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(a);
  return m ? { col: colToIndex(m[1]), row: parseInt(m[2], 10), cell: a } : null;
}

function splitItems(text) {
  return String(text || '').split(/[,/]/).map(s => s.trim()).filter(Boolean);
}

async function onChanged(event) {
  try {
    if (event.changeType !== 'RangeEdited' || !event.details) return;   // single-cell edits only
    const w = watched[event.worksheetName] || Object.values(watched)[0];
    const pos = parseAddress(event.address);
    if (!w || !pos || pos.row < w.firstRow || !w.cols.has(pos.col)) return;
    const key = event.worksheetId + '|' + pos.cell;
    if (pending.has(key)) { pending.delete(key); return; }

    const picked = String(event.details.valueAfter ?? '').trim();
    const before = String(event.details.valueBefore ?? '').trim();
    if (!picked || picked.includes(',') || picked.includes('/')) return; // cleared, or a list typed/pasted by hand
    if (!before) return;                                                // first value: nothing to merge

    const items = splitItems(before);
    const i = items.findIndex(x => x.toLowerCase() === picked.toLowerCase());
    if (i >= 0) items.splice(i, 1); else items.push(picked);
    const result = items.join(SEP);
    if (result === picked) return;

    pending.add(key);
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(event.worksheetId).getRange(pos.cell).values = [[result]];
      await ctx.sync();
    });
  } catch (err) {
    setStatus('Error: ' + err.message, false);
  }
}

async function register() {
  await Excel.run(async (ctx) => {
    const found = [];
    for (const cfg of CONFIG) {
      const ws = ctx.workbook.worksheets.getItemOrNullObject(cfg.sheet);
      await ctx.sync();
      if (ws.isNullObject) continue;
      const hdr = ws.getRange(`A${cfg.headerRow}:BZ${cfg.headerRow}`);
      hdr.load('values');
      await ctx.sync();
      const cols = new Set(); const names = [];
      hdr.values[0].forEach((v, idx) => {
        if (cfg.headers.includes(String(v).trim())) { cols.add(idx); names.push(String(v).trim()); }
      });
      if (!cols.size) continue;
      watched[cfg.sheet] = { firstRow: cfg.firstRow, cols, names };
      ws.onChanged.add(onChanged);
      found.push(`${cfg.sheet}: ${names.join(', ')}`);
    }
    await ctx.sync();
    const colsEl = document.getElementById('cols');
    if (found.length) {
      setStatus('Multi-select is ON.', true);
      if (colsEl) colsEl.textContent = 'Active on — ' + found.join(' | ');
    } else {
      setStatus('No matching columns found in this workbook.', false);
    }
  });
}

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Excel) return;
  try {
    if (Office.addin && Office.addin.setStartupBehavior) {
      await Office.addin.setStartupBehavior(Office.StartupBehavior.load);   // auto-load on next open
    }
    await register();
  } catch (err) {
    setStatus('Could not start: ' + err.message, false);
  }
});

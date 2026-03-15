// src/excel-macos.js — Direct Excel control via AppleScript on macOS
// Bypasses coordinate clicking entirely — works on any open workbook.

const { execSync } = require('child_process');

function _as(script) {
  try {
    const out = execSync('osascript', {
      input: script,
      timeout: 10000,
      encoding: 'utf8',
      stdio: ['pipe', 'pipe', 'pipe'],
    }).trim();
    return { ok: true, output: out };
  } catch (err) {
    const msg = (err.stderr || err.message || '').trim();
    return { ok: false, error: msg || err.message };
  }
}

function _esc(s) {
  return String(s).replace(/\\/g, '\\\\').replace(/"/g, '\\"');
}

// ---------------------------------------------------------------------------
// get_info — workbook name, active sheet, all sheet names, used range size
// ---------------------------------------------------------------------------
function getInfo() {
  const r = _as(`
tell application "Microsoft Excel"
  set wbName to name of active workbook
  set shName to name of active sheet
  set shList to name of every sheet of active workbook
  set selAddr to get address of selection
  try
    set ur to used range of active sheet
    set rCount to count of rows of ur
    set cCount to count of columns of ur
    set dims to (rCount as text) & " rows × " & (cCount as text) & " cols"
  on error
    set dims to "unknown"
  end try
  return wbName & "|||" & shName & "|||" & (shList as text) & "|||" & selAddr & "|||" & dims
end tell`);

  if (!r.ok) return { ok: false, error: r.error };
  const [wb, sh, sheets, sel, dims] = r.output.split('|||');
  return {
    ok: true,
    text: `Workbook: ${wb}\nActive sheet: ${sh}\nAll sheets: ${sheets}\nSelected: ${sel}\nUsed range: ${dims}`,
  };
}

// ---------------------------------------------------------------------------
// read_range — get values from a range, returned as tab-delimited text
// ---------------------------------------------------------------------------
function readRange(addr) {
  if (!addr) return { ok: false, error: 'range address required' };
  const r = _as(`
tell application "Microsoft Excel"
  set r to range "${_esc(addr)}" of active sheet
  set rCount to count of rows of r
  set cCount to count of columns of r
  set output to ""
  repeat with rIdx from 1 to rCount
    set rowTxt to ""
    repeat with cIdx from 1 to cCount
      set cellVal to value of cell rIdx of column cIdx of r
      try
        set rowTxt to rowTxt & (cellVal as text) & "\\t"
      on error
        set rowTxt to rowTxt & "" & "\\t"
      end try
    end repeat
    set output to output & rowTxt & "\\n"
  end repeat
  if output is "" then return "(empty)"
  return output
end tell`);
  if (!r.ok) return r;
  return { ok: true, text: r.output || '(empty)' };
}

// ---------------------------------------------------------------------------
// write_value — write a plain value or formula to a range
// ---------------------------------------------------------------------------
function writeValue(addr, value) {
  if (!addr) return { ok: false, error: 'range address required' };
  if (value === undefined || value === null) return { ok: false, error: 'value required' };
  const v = String(value);
  const isFormula = v.startsWith('=');
  const prop = isFormula ? 'formula' : 'value';

  const r = _as(`
tell application "Microsoft Excel"
  activate
  set ${prop} of range "${_esc(addr)}" of active sheet to "${_esc(v)}"
  return "Wrote ${isFormula ? 'formula' : 'value'} to ${_esc(addr)}"
end tell`);
  return r.ok ? { ok: true, text: r.output } : r;
}

// ---------------------------------------------------------------------------
// select_range — select a range in the active sheet
// ---------------------------------------------------------------------------
function selectRange(addr) {
  if (!addr) return { ok: false, error: 'range address required' };
  const r = _as(`
tell application "Microsoft Excel"
  activate
  select range "${_esc(addr)}" of active sheet
  return "Selected ${_esc(addr)}"
end tell`);
  return r.ok ? { ok: true, text: r.output } : r;
}

// ---------------------------------------------------------------------------
// get_sheet_data — read up to N rows of the used range as a preview table
// ---------------------------------------------------------------------------
function getSheetData(maxRows = 30) {
  const r = _as(`
tell application "Microsoft Excel"
  set ur to used range of active sheet
  set rCount to count of rows of ur
  set cCount to count of columns of ur
  set lim to ${maxRows}
  if rCount < lim then set lim to rCount
  set output to "Sheet: " & name of active sheet & " (" & rCount & " rows x " & cCount & " cols)" & "\\n"
  set rowNum to 0
  repeat with rIdx from 1 to lim
    set rowNum to rowNum + 1
    set rowTxt to ""
    repeat with cIdx from 1 to cCount
      set cellVal to value of cell (rIdx) of column (cIdx) of ur
      try
        set rowTxt to rowTxt & (cellVal as text) & "\\t"
      on error
        set rowTxt to rowTxt & "" & "\\t"
      end try
    end repeat
    set output to output & rowTxt & "\\n"
  end repeat
  if rCount > lim then
    set output to output & "... (" & (rCount - lim) & " more rows)"
  end if
  return output
end tell`);
  return r.ok ? { ok: true, text: r.output } : r;
}

// ---------------------------------------------------------------------------
// activate_sheet — switch to a named sheet
// ---------------------------------------------------------------------------
function activateSheet(sheetName) {
  if (!sheetName) return { ok: false, error: 'sheet name required' };
  const r = _as(`
tell application "Microsoft Excel"
  activate
  activate sheet named "${_esc(sheetName)}" of active workbook
  return "Activated sheet: ${_esc(sheetName)}"
end tell`);
  return r.ok ? { ok: true, text: r.output } : r;
}

// ---------------------------------------------------------------------------
// get_selection — address + values of what's currently selected
// ---------------------------------------------------------------------------
function getSelection() {
  const r = _as(`
tell application "Microsoft Excel"
  set sel to selection
  set addr to get address of sel
  set vals to value of sel
  if class of vals is list then
    return addr & "\\n(multi-cell range selected)"
  else
    if vals is missing value then
      return addr & "\\n(empty cell)"
    else
      return addr & "\\n" & (vals as text)
    end if
  end if
end tell`);
  return r.ok ? { ok: true, text: r.output } : r;
}

// ---------------------------------------------------------------------------
// run_shortcut — send a keyboard shortcut to Excel (cmd+s, cmd+z, etc.)
// ---------------------------------------------------------------------------
function runShortcut(shortcut) {
  if (!shortcut) return { ok: false, error: 'shortcut required' };
  // Parse "cmd+shift+s" into AppleScript modifiers + key
  const parts = shortcut.toLowerCase().split('+').map(s => s.trim());
  const modMap = { cmd: 'command down', command: 'command down', ctrl: 'control down', control: 'control down', shift: 'shift down', opt: 'option down', option: 'option down', alt: 'option down' };
  const mods = [], keys = [];
  for (const p of parts) {
    if (modMap[p]) mods.push(modMap[p]);
    else keys.push(p);
  }
  if (keys.length === 0) return { ok: false, error: 'No key in shortcut' };
  const key = keys[0];
  const modStr = mods.length > 0 ? ` using {${mods.join(', ')}}` : '';

  const r = _as(`
tell application "Microsoft Excel"
  activate
end tell
tell application "System Events"
  keystroke "${_esc(key)}"${modStr}
end tell
return "Sent shortcut: ${_esc(shortcut)}"`);
  return r.ok ? { ok: true, text: r.output } : r;
}

// ---------------------------------------------------------------------------
// insert_chart — create a chart from a selected range
// ---------------------------------------------------------------------------
function insertChart(chartType) {
  // Simplest AppleScript approach: use the Insert menu via shortcut
  // then set chart type. More complex chart configuration needs macros.
  const type = (chartType || 'column').toLowerCase();
  const r = _as(`
tell application "Microsoft Excel"
  activate
  -- Add a chart from the current selection
  set newChart to make new chart object at end of chart objects of active sheet
  tell chart of newChart
    set chart type to ${type === 'bar' ? 'bar clustered' : type === 'line' ? 'line' : type === 'pie' ? 'pie' : 'column clustered'}
  end tell
  return "Inserted ${type} chart"
end tell`);
  return r.ok ? { ok: true, text: r.output } : r;
}

// ---------------------------------------------------------------------------
// Dispatch function — called by agent tool handler
// ---------------------------------------------------------------------------
function excelAction(input) {
  const { action, range, value, sheet, shortcut, chart_type, max_rows } = input;
  switch (action) {
    case 'get_info':       return getInfo();
    case 'read_range':     return readRange(range);
    case 'write_value':    return writeValue(range, value);
    case 'select_range':   return selectRange(range);
    case 'get_sheet_data': return getSheetData(max_rows || 30);
    case 'activate_sheet': return activateSheet(sheet);
    case 'get_selection':  return getSelection();
    case 'run_shortcut':   return runShortcut(shortcut);
    case 'insert_chart':   return insertChart(chart_type);
    default:               return { ok: false, error: `Unknown excel action: ${action}` };
  }
}

module.exports = { excelAction };

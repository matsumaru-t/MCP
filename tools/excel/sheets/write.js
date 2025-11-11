/*
Tool: excel/sheets/write
Description: Write/update Excel cells by address with optional formula/style; saves by default.
Params: {path, sheet?, updates:[{address, value?, formula?, style?}], save?} or [path, sheet?, updates, save?]
Returns: {sheet, updated, cells:[{address}] }
Example: {"path":"C:\\file.xlsx","sheet":"Sheet1","updates":[{"address":"B2","value":123}],"save":true}
Example: ["C:\\file.xlsx",1,[{"address":"A1","formula":"=SUM(B1:C1)"}],true]
*/
function writeExcel(path, sheet, updates, save) {
  function getRunningExcel() {
    try { return GetObject("", "Excel.Application"); } catch (e) { return null; }
  }
  function findOpenWorkbook(xlApp, fullPath) {
    var target = String(fullPath).toLowerCase();
    try {
      var cnt = xlApp.Workbooks.Count;
      for (var i = 1; i <= cnt; i++) {
        try {
          var wb2 = xlApp.Workbooks.Item(i);
          if (String(wb2.FullName).toLowerCase() === target) return wb2;
        } catch (_e) {}
      }
    } catch (_eOuter) {}
    return null;
  }
  function applyStyle(cell, style) {
    if (!style) return;

    if (typeof style.numberFormat !== "undefined") cell.NumberFormat = String(style.numberFormat);
    if (typeof style.hAlign       !== "undefined") cell.HorizontalAlignment = style.hAlign;
    if (typeof style.vAlign       !== "undefined") cell.VerticalAlignment   = style.vAlign;

    if (style.font) {
      var f = cell.Font;
      if (typeof style.font.name       !== "undefined") f.Name      = String(style.font.name);
      if (typeof style.font.size       !== "undefined") f.Size      = style.font.size;
      if (typeof style.font.bold       !== "undefined") f.Bold      = !!style.font.bold;
      if (typeof style.font.italic     !== "undefined") f.Italic    = !!style.font.italic;
      if (typeof style.font.underline  !== "undefined") f.Underline = !!style.font.underline;
      if (typeof style.font.color      !== "undefined") f.Color     = style.font.color;
    }

    if (style.interior) {
      var it = cell.Interior;
      if (typeof style.interior.color   !== "undefined") it.Color   = style.interior.color;
      if (typeof style.interior.pattern !== "undefined") it.Pattern = style.interior.pattern;
    }
  }

  if (typeof save === "undefined") save = true;
  path = (typeof path !== "undefined" && path !== null) ? String(path) : null;
  if (!path) throw { code: -32602, message: "Invalid params: 'path' is required" };
  if (!updates || !(updates instanceof Array) || updates.length === 0) {
    throw { code: -32602, message: "Invalid params: 'updates' must be a non-empty array" };
  }

  var fso = new ActiveXObject("Scripting.FileSystemObject");
  if (!fso.FileExists(path)) throw { code: -32602, message: "Invalid params: file not found: " + path };

  var xl = null, wb = null, ws = null, applied = [];
  var createdExcel = false, openedWorkbookHere = false;
  try {
    xl = getRunningExcel();
    if (!xl) { xl = new ActiveXObject("Excel.Application"); createdExcel = true; }
    xl.Visible = false;
    xl.DisplayAlerts = false;

    wb = findOpenWorkbook(xl, path);
    if (!wb) { wb = xl.Workbooks.Open(path); openedWorkbookHere = true; }

    if (typeof sheet === "number") ws = wb.Worksheets.Item(sheet);
    else if (typeof sheet === "string" && sheet !== "") ws = wb.Worksheets(sheet);
    else ws = wb.ActiveSheet;

    for (var i = 0; i < updates.length; i++) {
      var u = updates[i] || {};
      var addr = String(u.address || u.addr || "");
      if (!addr) throw { code: -32602, message: "Invalid params: update.address is required" };

      var cell = ws.Range(addr);

      if (typeof u.formula !== "undefined" && u.formula !== null) {
        cell.Formula = String(u.formula);
      } else if (typeof u.value !== "undefined") {
        cell.Value2 = u.value;
      }
      if (u.style) applyStyle(cell, u.style);

      applied.push({ address: addr });
    }

  if (save) wb.Save();

    return { sheet: ws.Name, updated: applied.length, cells: applied };
  } catch (ex) {
    var msg = ex && ex.message ? ex.message : String(ex);
    if (!xl) throw { code: -32603, message: "Excel COM is not available: " + msg };
    throw { code: -32603, message: "Excel write error: " + msg };
  } finally {
    try { if (openedWorkbookHere && wb) wb.Close(true); } catch (_e1) {}
    try { if (createdExcel && xl) xl.Quit(); } catch (_e2) {}
    xl = null; wb = null; ws = null;
  }
}

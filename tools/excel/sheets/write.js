/*
Tool: excel/sheets/write
Description: Write/update Excel cells by address with optional formula/style; saves by default.
Params: {path, sheet?, updates:[{address, value?, formula?, style?}], save?} or [path, sheet?, updates, save?]
Returns: {sheet, updated, cells:[{address}] }
Example: {"path":"C:\\file.xlsx","sheet":"Sheet1","updates":[{"address":"B2","value":123}],"save":true}
Example: ["C:\\file.xlsx",1,[{"address":"A1","formula":"=SUM(B1:C1)"}],true]
*/
function writeExcel(path, sheet, updates, save) {
  function applyStyle(cell, style) {
    if (!style) return;
    try {
      if (typeof style.numberFormat !== "undefined")
        cell.NumberFormat = String(style.numberFormat);
    } catch (e1) {}
    try {
      if (typeof style.hAlign !== "undefined")
        cell.HorizontalAlignment = style.hAlign;
    } catch (e2) {}
    try {
      if (typeof style.vAlign !== "undefined")
        cell.VerticalAlignment = style.vAlign;
    } catch (e3) {}
    try {
      if (style.font) {
        var f = cell.Font;
        if (typeof style.font.name !== "undefined")
          f.Name = String(style.font.name);
        if (typeof style.font.size !== "undefined") f.Size = style.font.size;
        if (typeof style.font.bold !== "undefined") f.Bold = !!style.font.bold;
        if (typeof style.font.italic !== "undefined")
          f.Italic = !!style.font.italic;
        if (typeof style.font.underline !== "undefined")
          f.Underline = !!style.font.underline;
        if (typeof style.font.color !== "undefined") f.Color = style.font.color;
      }
    } catch (e4) {}
    try {
      if (style.interior) {
        var interior = cell.Interior;
        if (typeof style.interior.color !== "undefined")
          interior.Color = style.interior.color;
        if (typeof style.interior.pattern !== "undefined")
          interior.Pattern = style.interior.pattern;
      }
    } catch (e5) {}
  }

  if (typeof save === "undefined") save = true;

  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  if (!updates || !(updates instanceof Array) || updates.length === 0) {
    throw {
      code: -32602,
      message: "Invalid params: 'updates' must be a non-empty array",
    };
  }

  var fsoLocal = new ActiveXObject("Scripting.FileSystemObject");
  if (!fsoLocal.FileExists(path))
    throw { code: -32602, message: "Invalid params: file not found: " + path };

  var xl = null,
    wb = null,
    ws = null;
  var applied = [];
  try {
    try {
      xl = new ActiveXObject("Excel.Application");
    } catch (e) {
      throw {
        code: -32603,
        message: "Excel COM is not available: " + e.message,
      };
    }

    xl.Visible = false;
    xl.DisplayAlerts = false;
    wb = xl.Workbooks.Open(path);

    if (typeof sheet === "number") ws = wb.Worksheets.Item(sheet);
    else if (typeof sheet === "string" && sheet !== "")
      ws = wb.Worksheets(sheet);
    else ws = wb.ActiveSheet;

    for (var i = 0; i < updates.length; i++) {
      var u = updates[i] || {};
      var addr = String(u.address || u.addr || "");
      if (!addr)
        throw {
          code: -32602,
          message: "Invalid params: update.address is required",
        };
      var cell = ws.Range(addr);
      // formula 優先（式がある場合は value は上書きされる）
      if (typeof u.formula !== "undefined" && u.formula !== null) {
        try {
          cell.Formula = String(u.formula);
        } catch (eF) {}
      }
      if (typeof u.value !== "undefined") {
        try {
          cell.Value2 = u.value;
        } catch (eV) {}
      }
      if (u.style) applyStyle(cell, u.style);
      applied.push({ address: addr });
    }

    if (save) {
      try {
        wb.Save();
      } catch (eS) {}
    }

    return { sheet: ws.Name, updated: applied.length, cells: applied };
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message:
        "Excel write error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  } finally {
    try {
      if (wb) wb.Close(true);
    } catch (eA) {}
    try {
      if (xl) xl.Quit();
    } catch (eB) {}
    xl = null;
    wb = null;
    ws = null;
  }
}

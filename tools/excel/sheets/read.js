/*
Tool: excel/sheets/read
Description: Read Excel cells with absolute positions; optional formula/style.
Params: {path, sheet?, range?, formulas?, styles?} or [path, sheet?, range?, formulas?, styles?]
Returns: {sheet, range, anchor, size, cells[]}
Example: {"path":"C:\\file.xlsx","sheet":"Sheet1","range":"A1:C3"}
Example: ["C:\\file.xlsx","Sheet1","A1:C3",true,true]
*/
function readExcel(path, sheet, range, formulas, styles) {
  function stripDollar(addr) {
    return String(addr).replace(/\$/g, "");
  }
  function colLetter(n) {
    var s = "";
    while (n > 0) {
      var m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }
  var rangeAddr =
    typeof range !== "undefined" && range !== null ? String(range) : null;
  var includeFormulas = !!formulas;
  var includeStyles = !!styles;

  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };

  var fsoLocal = new ActiveXObject("Scripting.FileSystemObject");
  if (!fsoLocal.FileExists(path))
    throw { code: -32602, message: "Invalid params: file not found: " + path };

  var xl = null,
    wb = null,
    ws = null,
    rng = null;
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

    rng = rangeAddr ? ws.Range(rangeAddr) : ws.UsedRange;
    var rowsCount = rng.Rows.Count,
      colsCount = rng.Columns.Count;
    var anchorRow = rng.Row,
      anchorCol = rng.Column;

    var cellsOut = [];
    for (var r2 = 1; r2 <= rowsCount; r2++) {
      var absRow = anchorRow + r2 - 1;
      for (var c2 = 1; c2 <= colsCount; c2++) {
        var absCol2 = anchorCol + c2 - 1;
        var addr = colLetter(absCol2) + String(absRow);
        var cell = rng.Cells(r2, c2);
        var val = null,
          formula = null,
          style = null;
        try {
          val = cell.Value2;
        } catch (e0) {
          val = null;
        }
        if (includeFormulas) {
          try {
            if (cell.HasFormula) formula = String(cell.Formula);
          } catch (e1) {}
        }
        if (includeStyles) {
          style = {};
          try {
            style.numberFormat = String(cell.NumberFormat);
          } catch (e2) {}
          try {
            style.hAlign = cell.HorizontalAlignment;
          } catch (e3) {}
          try {
            style.vAlign = cell.VerticalAlignment;
          } catch (e4) {}
          try {
            var f = cell.Font;
            style.font = {
              name: String(f.Name),
              size: f.Size,
              bold: !!f.Bold,
              italic: !!f.Italic,
              underline: !!f.Underline,
              color: f.Color,
            };
          } catch (e5) {}
          try {
            var interior = cell.Interior;
            style.interior = {
              color: interior.Color,
              pattern: interior.Pattern,
            };
          } catch (e6) {}
        }
        var item = {
          address: addr,
          absRow: absRow,
          absCol: absCol2,
          value: val,
        };
        if (includeFormulas && formula !== null) item.formula = formula;
        if (includeStyles && style) item.style = style;
        cellsOut.push(item);
      }
    }

    return {
      sheet: ws.Name,
      range: stripDollar(rng.Address(false, false)),
      anchor: {
        row: anchorRow,
        col: anchorCol,
        address: stripDollar(rng.Cells(1, 1).Address(false, false)),
      },
      size: { rows: rowsCount, cols: colsCount },
      cells: cellsOut,
    };
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message:
        "Excel read error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  } finally {
    try {
      if (wb) wb.Close(false);
    } catch (eA) {}
    try {
      if (xl) xl.Quit();
    } catch (eB) {}
    xl = null;
    wb = null;
    ws = null;
    rng = null;
  }
}

/*
Tool: excel/sheets/read
Description: Read Excel cells with absolute positions; optional formula/style and compact output.
Params: {path, sheet?, range?, formulas?, styles?, omitNulls?} or [path, sheet?, range?, formulas?, styles?, omitNulls?]
Returns: {sheet, range, anchor, size, cells[]}
Example: {"path":"C:\\file.xlsx","sheet":"Sheet1","range":"A1:C3"}
Example: ["C:\\file.xlsx","Sheet1","A1:C3",true,true,true]
*/
function readExcel(path, sheet, range, formulas, styles, omitNulls) {
  function getRunningExcel() { try { return GetObject("", "Excel.Application"); } catch(e){ return null; } }
  function findOpenWorkbook(xlApp, fullPath) {
    var target = String(fullPath).toLowerCase();
    try { var cnt = xlApp.Workbooks.Count; for (var i=1;i<=cnt;i++){ try { var wb2 = xlApp.Workbooks.Item(i); if (String(wb2.FullName).toLowerCase()===target) return wb2; } catch(_e){} } } catch(_eOuter){}
    return null;
  }
  function stripDollar(addr) { return String(addr).replace(/\$/g, ""); }
  function colLetter(n) {
    var s = "";
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  var rangeAddr = (typeof range !== "undefined" && range !== null) ? String(range) : null;
  var includeFormulas = !!formulas;
  var includeStyles = !!styles;
  var dropNulls = !!omitNulls;

  path = (typeof path !== "undefined" && path !== null) ? String(path) : null;
  if (!path) throw { code: -32602, message: "Invalid params: 'path' is required" };

  var fso = new ActiveXObject("Scripting.FileSystemObject");
  if (!fso.FileExists(path)) throw { code: -32602, message: "Invalid params: file not found: " + path };

  var xl = null, wb = null, ws = null, rng = null;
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

    rng = rangeAddr ? ws.Range(rangeAddr) : ws.UsedRange;

    var rowsCount = rng.Rows.Count;
    var colsCount = rng.Columns.Count;
    var anchorRow = rng.Row;
    var anchorCol = rng.Column;

    var cellsOut = [];
    for (var r2 = 1; r2 <= rowsCount; r2++) {
      var absRow = anchorRow + r2 - 1;
      for (var c2 = 1; c2 <= colsCount; c2++) {
        var absCol2 = anchorCol + c2 - 1;
        var addr = colLetter(absCol2) + String(absRow);
        var cell = rng.Cells(r2, c2);

        var val = cell.Value2;
        var item = { address: addr, absRow: absRow, absCol: absCol2 };

        if (!(dropNulls && (val === null || typeof val === "undefined"))) {
          item.value = val;
        }

        if (includeFormulas && cell.HasFormula) {
          item.formula = String(cell.Formula);
        }

        if (includeStyles) {
          var f = cell.Font;
          var interior = cell.Interior;
          var style = {
            numberFormat: String(cell.NumberFormat),
            hAlign: cell.HorizontalAlignment,
            vAlign: cell.VerticalAlignment,
            font: {
              name: String(f.Name),
              size: f.Size,
              bold: !!f.Bold,
              italic: !!f.Italic,
              underline: !!f.Underline,
              color: f.Color
            },
            interior: {
              color: interior.Color,
              pattern: interior.Pattern
            }
          };
          item.style = style;
        }

        cellsOut.push(item);
      }
    }

    return {
      sheet: ws.Name,
      range: stripDollar(rng.Address(false, false)),
      anchor: {
        row: anchorRow,
        col: anchorCol,
        address: stripDollar(rng.Cells(1, 1).Address(false, false))
      },
      size: { rows: rowsCount, cols: colsCount },
      cells: cellsOut
    };
  } catch (ex) {
    if (!xl) throw { code: -32603, message: "Excel COM is not available: " + (ex && ex.message ? ex.message : String(ex)) };
    throw { code: -32603, message: "Excel read error: " + (ex && ex.message ? ex.message : String(ex)) };
  } finally {
    try { if (openedWorkbookHere && wb) wb.Close(false); } catch (_e1) {}
    try { if (createdExcel && xl) xl.Quit(); } catch (_e2) {}
    xl = null; wb = null; ws = null; rng = null;
  }
}

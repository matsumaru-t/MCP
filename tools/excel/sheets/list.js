/*
Tool: excel/sheets/list
Description: Enumerate all worksheet names in an Excel workbook.
Params: {path} or [path]
Returns: [string]
Example: {"path":"C:\\file.xlsx"}
Example: ["C:\\file.xlsx"]
*/
function listSheets(path) {
  function getRunningExcel() { try { return GetObject("", "Excel.Application"); } catch(e){ return null; } }
  function findOpenWorkbook(xlApp, fullPath) {
    var target = String(fullPath).toLowerCase();
    try { var cnt = xlApp.Workbooks.Count; for (var i=1;i<=cnt;i++){ try { var wb2 = xlApp.Workbooks.Item(i); if (String(wb2.FullName).toLowerCase()===target) return wb2; } catch(_e){} } } catch(_eOuter){}
    return null;
  }
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };

  var fsoLocal = new ActiveXObject("Scripting.FileSystemObject");
  if (!fsoLocal.FileExists(path))
    throw { code: -32602, message: "Invalid params: file not found: " + path };

  var xl = null,
    wb = null,
    createdExcel = false,
    openedWorkbookHere = false;
  try {
    xl = getRunningExcel();
    if (!xl) {
      try { xl = new ActiveXObject("Excel.Application"); createdExcel = true; } catch(e){
      throw {
        code: -32603,
        message: "Excel COM is not available: " + e.message,
      };
    }}

    xl.Visible = false;
    xl.DisplayAlerts = false;
    wb = findOpenWorkbook(xl, path);
    if (!wb) { wb = xl.Workbooks.Open(path); openedWorkbookHere = true; }

    var count = 0;
    try {
      count = wb.Worksheets.Count;
    } catch (eC) {
      count = 0;
    }
    var names = [];
    for (var i = 1; i <= count; i++) {
      try {
        names.push(String(wb.Worksheets.Item(i).Name));
      } catch (eN) {}
    }
    return names;
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message:
        "Excel sheets list error: " +
        (ex && ex.message ? ex.message : String(ex)),
    };
  } finally {
    try { if (openedWorkbookHere && wb) wb.Close(false); } catch (eA) {}
    try { if (createdExcel && xl) xl.Quit(); } catch (eB) {}
    xl = null;
    wb = null;
  }
}

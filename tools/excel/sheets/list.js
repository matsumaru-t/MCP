/*
Tool: excel/sheets/list
Description: Enumerate all worksheet names in an Excel workbook.
Params: {path} or [path]
Returns: [string]
Example: {"path":"C:\\file.xlsx"}
Example: ["C:\\file.xlsx"]
*/
function listSheets(path) {
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };

  var fsoLocal = new ActiveXObject("Scripting.FileSystemObject");
  if (!fsoLocal.FileExists(path))
    throw { code: -32602, message: "Invalid params: file not found: " + path };

  var xl = null,
    wb = null;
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
    try {
      if (wb) wb.Close(false);
    } catch (eA) {}
    try {
      if (xl) xl.Quit();
    } catch (eB) {}
    xl = null;
    wb = null;
  }
}

/*
Tool: excel/sheets/add
Description: Add a new worksheet to the workbook, optionally naming and positioning it.
Params: {path, name?, before?, after?, index?, save?} or [path, name?, before?, after?, index?, save?]
Returns: {sheet, index, count}
Example: {"path":"C:\\file.xlsx","name":"NewSheet"}
Example: ["C:\\file.xlsx","Report",null,null,null,true]
*/
function addSheet(path, name, before, after, index, save) {
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  if (typeof save === "undefined") save = true;

  var fsoLocal = new ActiveXObject("Scripting.FileSystemObject");
  if (!fsoLocal.FileExists(path))
    throw { code: -32602, message: "Invalid params: file not found: " + path };

  var xl = null,
    wb = null,
    newWs = null;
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

    var beforeRef = undefined,
      afterRef = undefined;
    var wsCount = 0;
    try {
      wsCount = wb.Worksheets.Count;
    } catch (eC) {
      wsCount = 0;
    }

    function getWsRef(id) {
      if (typeof id === "number") return wb.Worksheets.Item(id);
      if (typeof id === "string" && id !== "") return wb.Worksheets(id);
      return undefined;
    }

    if (typeof index === "number" && index >= 1 && index <= wsCount + 1) {
      // Insert before current sheet at given index (or append if index == count+1)
      if (index <= wsCount) beforeRef = wb.Worksheets.Item(index);
      else afterRef = wb.Worksheets.Item(wsCount);
    } else if (typeof before !== "undefined" && before !== null) {
      beforeRef = getWsRef(before);
    } else if (typeof after !== "undefined" && after !== null) {
      afterRef = getWsRef(after);
    } else if (wsCount >= 1) {
      afterRef = wb.Worksheets.Item(wsCount); // append at end by default
    }

    // Call Add with only the necessary arguments to avoid COM optional arg issues
    if (beforeRef) {
      newWs = wb.Worksheets.Add(beforeRef);
    } else if (afterRef) {
      // Use null for Before to better represent a missing optional ARG in JScript
      newWs = wb.Worksheets.Add(null, afterRef);
    } else {
      // No positioning specified
      newWs = wb.Worksheets.Add();
    }
    if (typeof name !== "undefined" && name !== null && String(name) !== "") {
      try {
        newWs.Name = String(name);
      } catch (eN) {
        throw {
          code: -32602,
          message:
            "Invalid params: sheet name is invalid or already exists: " +
            String(name),
        };
      }
    }

    var out = {
      sheet: String(newWs.Name),
      index: newWs.Index,
      count: wb.Worksheets.Count,
    };
    if (save) {
      try {
        wb.Save();
      } catch (eS) {}
    }
    return out;
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message:
        "Excel add sheet error: " +
        (ex && ex.message ? ex.message : String(ex)),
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
    newWs = null;
  }
}

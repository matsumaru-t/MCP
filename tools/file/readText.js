/*
Tool: file/read
Description: Read a text file using FileSystemObject (system default encoding).
Params: {path} or [path]
Returns: {path, text}
Example: {"path":"C:\\notes.txt"}
Example: ["C:\\notes.txt"]
*/
function readTextFile(path) {
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  if (!fso.FileExists(path))
    throw {
      code: -32602,
      message: "Invalid params: file not found: " + path,
    };
  try {
    var ForReading = 1, TristateUseDefault = -2;
    var ts = fso.OpenTextFile(path, ForReading, false, TristateUseDefault);
    var txt = ts.ReadAll();
    ts.Close();
    return { path: path, text: txt };
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message: "file/read error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  }
}

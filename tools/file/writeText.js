/*
Tool: file/write
Description: Write a text file using FileSystemObject (system default encoding). Overwrites by default.
Params: {path, text} or [path, text]
Returns: {path, saved:true}
Example: {"path":"C:\\notes.txt","text":"hello"}
Example: ["C:\\notes.txt","hello"]
*/
function writeTextFile(path, text) {
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  if (text === null || typeof text === "undefined")
    throw { code: -32602, message: "Invalid params: 'text' is required" };
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  try {
    var overwrite = true, unicodeFlag = false;
    var ts = fso.CreateTextFile(path, overwrite, unicodeFlag);
    ts.Write(String(text));
    ts.Close();
    return { path: path, saved: true };
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message: "file/write error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  }
}

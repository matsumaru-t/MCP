/*
Tool: fs/read
Description: Read a text file with specified encoding (default utf-8).
Params: {path, encoding?} or [path, encoding?]
Returns: {path, text}
Example: {"path":"C:\\notes.txt"}
Example: ["C:\\notes.txt","utf-8"]
*/
function readTextFile(path, encoding) {
  encoding =
    typeof encoding === "undefined" || encoding === null
      ? "utf-8"
      : String(encoding);
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  if (!fso.FileExists(path))
    throw { code: -32602, message: "Invalid params: file not found: " + path };
  var stm = null;
  try {
    stm = new ActiveXObject("ADODB.Stream");
    stm.Type = 2; // text
    stm.Charset = encoding || "utf-8";
    stm.Open();
    stm.LoadFromFile(path);
    var txt = stm.ReadText(-1);
    return { path: path, text: txt };
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message: "fs/read error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  } finally {
    try {
      if (stm) stm.Close();
    } catch (e) {}
    stm = null;
  }
}

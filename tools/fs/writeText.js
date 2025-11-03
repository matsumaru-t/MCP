/*
Tool: fs/write
Description: Write a text file with specified encoding (default utf-8). Overwrites by default.
Params: {path, text, encoding?} or [path, text, encoding?]
Returns: {path, saved:true}
Example: {"path":"C:\\notes.txt","text":"hello","encoding":"utf-8"}
Example: ["C:\\notes.txt","hello"]
*/
function writeTextFile(path, text, encoding) {
  encoding =
    typeof encoding === "undefined" || encoding === null
      ? "utf-8"
      : String(encoding);
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  if (text === null || typeof text === "undefined")
    throw { code: -32602, message: "Invalid params: 'text' is required" };
  var stm = null;
  try {
    stm = new ActiveXObject("ADODB.Stream");
    stm.Type = 2; // text
    stm.Charset = encoding || "utf-8";
    stm.Open();
    stm.WriteText(String(text));
    stm.SaveToFile(path, 2); // adSaveCreateOverWrite
    return { path: path, saved: true };
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message:
        "fs/write error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  } finally {
    try {
      if (stm) stm.Close();
    } catch (e) {}
    stm = null;
  }
}

/*
Tool: file/list
Description: List directory entries with optional wildcard filter.
Params: {path, pattern?, includeFiles?, includeFolders?} or [path, pattern?, includeFiles?, includeFolders?]
Returns: {path, items:[{name, type, size?, dateModified?}]}
Example: {"path":"C:\\","pattern":"*.xlsx"}
Example: ["C:\\share","*",true,false]
*/
function listDir(path, pattern, includeFiles, includeFolders) {
  function wildcardToRegex(pat) {
    // シンプルな逐次変換で JScript の互換性問題を回避
    var raw = String(pat || "*");
    var esc = "";
    var specials = "\\.[]{}()+-^$|";
    for (var i = 0; i < raw.length; i++) {
      var ch = raw.charAt(i);
      if (ch === "*") { esc += ".*"; continue; }
      if (ch === "?") { esc += "."; continue; }
      if (specials.indexOf(ch) >= 0) { esc += "\\" + ch; continue; }
      esc += ch;
    }
    return new RegExp("^" + esc + "$", "i");
  }
  var incFiles = typeof includeFiles === "undefined" ? true : !!includeFiles;
  var incFolders =
    typeof includeFolders === "undefined" ? true : !!includeFolders;
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  pattern =
    typeof pattern !== "undefined" && pattern !== null ? String(pattern) : "*";
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  if (!fso.FolderExists(path))
    throw {
      code: -32602,
      message: "Invalid params: folder not found: " + path,
    };
  var folder = null;
  try {
    folder = fso.GetFolder(path);
    var re = wildcardToRegex(pattern);
    var items = [];
    if (incFolders) {
      var subs = new Enumerator(folder.SubFolders);
      for (; !subs.atEnd(); subs.moveNext()) {
        var sf = subs.item();
        var nm = String(sf.Name || "");
        if (!re.test(nm)) continue;
        items.push({
          name: nm,
          type: "folder",
          dateModified: String(sf.DateLastModified),
        });
      }
    }
    if (incFiles) {
      var files = new Enumerator(folder.Files);
      for (; !files.atEnd(); files.moveNext()) {
        var f = files.item();
        var nm2 = String(f.Name || "");
        if (!re.test(nm2)) continue;
        var size = 0;
        try {
          size = f.Size;
        } catch (e1) {}
        items.push({
          name: nm2,
          type: "file",
          size: size,
          dateModified: String(f.DateLastModified),
        });
      }
    }
    return { path: folder.Path, items: items };
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message: "file/list error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  } finally {
    folder = null;
  }
}

/*
Tool: file/mkdir
Description: Create a folder (recursive, like mkdir -p).
Params: {path} or [path]
Returns: {path, created:true}
Example: {"path":"C:\\tmp\\newdir"}
Example: ["C:\\tmp\\newdir"]
*/
function makeDir(path) {
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  function mkdirp(p) {
    var parent = fso.GetParentFolderName(p);
    if (parent && !fso.FolderExists(parent)) mkdirp(parent);
    if (!fso.FolderExists(p)) fso.CreateFolder(p);
  }
  try {
    mkdirp(path);
    return { path: path, created: true };
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message:
        "file/mkdir error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  }
}

/*
Tool: file/delete
Description: Delete a file or folder (folder requires recursive=true).
Params: {path, recursive?, force?} or [path, recursive?, force?]
Returns: {path, deleted:true, type}
Example: {"path":"C:\\tmp\\old.txt"}
Example: ["C:\\tmp\\oldFolder",true,true]
*/
function deletePath(path, recursive, force) {
  recursive = !!recursive;
  force = !!force;
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  try {
    if (fso.FileExists(path)) {
      fso.DeleteFile(path, force);
      return { path: path, deleted: true, type: "file" };
    } else if (fso.FolderExists(path)) {
      if (!recursive)
        throw {
          code: -32602,
          message: "Invalid params: deleting a folder requires recursive=true",
        };
      fso.DeleteFolder(path, force);
      return { path: path, deleted: true, type: "folder" };
    } else {
      throw {
        code: -32602,
        message: "Invalid params: path not found: " + path,
      };
    }
  } catch (ex) {
    if (ex && typeof ex.code === "number") throw ex;
    throw {
      code: -32603,
      message:
        "file/delete error: " + (ex && ex.message ? ex.message : String(ex)),
    };
  }
}

/*
Tool: file/stat
Description: Get file or folder information.
Params: {path} or [path]
Returns: {type:"file", size, dateCreated, dateModified} | {type:"folder", dateCreated, dateModified, files, folders}
Example: {"path":"C:\\Windows"}
Example: ["C:\\Windows\\notepad.exe"]
*/
function statPath(path) {
  path = typeof path !== "undefined" && path !== null ? String(path) : null;
  if (!path)
    throw { code: -32602, message: "Invalid params: 'path' is required" };
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  if (fso.FileExists(path)) {
    var f = fso.GetFile(path);
    var size = 0;
    try {
      size = f.Size;
    } catch (e1) {}
    return {
      type: "file",
      size: size,
      dateCreated: String(f.DateCreated),
      dateModified: String(f.DateLastModified),
    };
  } else if (fso.FolderExists(path)) {
    var d = fso.GetFolder(path);
    var files = 0,
      folders = 0;
    try {
      files = d.Files.Count;
    } catch (e2) {}
    try {
      folders = d.SubFolders.Count;
    } catch (e3) {}
    return {
      type: "folder",
      dateCreated: String(d.DateCreated),
      dateModified: String(d.DateLastModified),
      files: files,
      folders: folders,
    };
  } else {
    throw { code: -32602, message: "Invalid params: path not found: " + path };
  }
}

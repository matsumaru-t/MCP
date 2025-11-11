// tools/loader.js - Auto-discover pure tool scripts and auto-register from header comments (no document.write)
(function () {
  function safeLog(msg) {
    try {
      if (!window.__toolLoadLogs) window.__toolLoadLogs = [];
      window.__toolLoadLogs.push(String(msg));
      if (typeof window.log === "function") {
        // If server's log is already defined, also write immediately
        try { window.log(String(msg)); } catch (e) {}
      }
    } catch (e) {}
  }
  try {
    var fso = new ActiveXObject("Scripting.FileSystemObject");
    var htaDir = fso.GetAbsolutePathName(".");
    var toolsDir = fso.BuildPath(htaDir, "tools");
    if (!fso.FolderExists(toolsDir)) {
      safeLog("tools folder not found: " + toolsDir);
      return;
    }
    safeLog("Loading tools from: " + toolsDir);

    function collectJsFiles(dirPath, out) {
      var folder = fso.GetFolder(dirPath);
      // Files
      var files = new Enumerator(folder.Files);
      for (; !files.atEnd(); files.moveNext()) {
        var file = files.item();
        var name = String(file.Name).toLowerCase();
        if (
          name.slice(-3) === ".js" &&
          name !== "register.js" &&
          name !== "loader.js"
        ) {
          out.push(file.Path);
        }
      }
      // Subfolders
      var sub = new Enumerator(folder.SubFolders);
      for (; !sub.atEnd(); sub.moveNext()) {
        var sf = sub.item();
        collectJsFiles(sf.Path, out);
      }
    }
    function readAllText(path) {
      // Read tool file using FSO (system default encoding)
      var ForReading = 1, TristateUseDefault = -2;
      var ts = fso.OpenTextFile(path, ForReading, false, TristateUseDefault);
      var s = ts.ReadAll();
      ts.Close();
      return s;
    }
    function evalGlobal(jsCode) {
      // Evaluate code in (best-effort) global scope
      if (window.execScript) {
        window.execScript(jsCode, "JScript");
      } else {
        new Function(jsCode)();
      }
    }
    function parseHeaderMeta(text) {
      var meta = {
        name: null,
        description: null,
        params: null,
        returns: null,
        examples: null,
      };
      var m = text.match(/\/\*([\s\S]*?)\*\//);
      if (m) {
        var lines = m[1].split(/\r?\n/);
        for (var i = 0; i < lines.length; i++) {
          var line = String(lines[i])
            .replace(/^\s*\*\s?/, "")
            .trim();
          var kv = line.match(/^([A-Za-z]+)\s*:\s*(.+)$/);
          if (kv) {
            var key = kv[1].toLowerCase();
            var val = kv[2];
            if (key === "tool") meta.name = val;
            else if (key === "description") meta.description = val;
            else if (key === "params") meta.params = val;
            else if (key === "returns") meta.returns = val;
            else if (key === "example" || key === "examples") {
              if (!meta.examples) meta.examples = [];
              meta.examples.push(val);
            }
          }
        }
      }
      return meta;
    }

    function detectFunctionName(text) {
      var m = text.match(/function\s+([A-Za-z_][A-Za-z0-9_]*)\s*\(/);
      return m ? m[1] : null;
    }

    function detectFunctionParamNames(text, fnName) {
      try {
        var re = new RegExp("function\\s+" + fnName + "\\s*\\(([^)]*)\\)");
        var m = text.match(re);
        if (!m) return null;
        var inside = String(m[1] || "");
        if (!inside) return [];
        // remove inline comments (best-effort)
        inside = inside.replace(/\/\/.*$/gm, "");
        inside = inside.replace(/\/\*[\s\S]*?\*\//g, "");
        var parts = inside.split(",");
        var names = [];
        for (var i = 0; i < parts.length; i++) {
          var p = String(parts[i]).trim();
          if (!p) continue;
          // drop default assignments and rest markers
          p = p
            .replace(/=.*/, "")
            .replace(/^\.\.\./, "")
            .trim();
          // JScript: parameter names are simple identifiers
          var id = p.match(/^[A-Za-z_][A-Za-z0-9_]*$/) ? p : null;
          if (id) names.push(id);
        }
        return names;
      } catch (e) {
        return null;
      }
    }

    // 1) Ensure registry is present (load file content and eval globally if needed)
    if (!window.registerMethod) {
      var regPath = fso.BuildPath(toolsDir, "register.js");
      if (fso.FileExists(regPath)) {
        evalGlobal(readAllText(regPath));
      }
    }

    // 2) Discover pure functions and auto-register from header
    var all = [];
    collectJsFiles(toolsDir, all);
    all.sort();
    safeLog("Discovered .js files: " + all.length);

    var registered = 0;
    for (var i = 0; i < all.length; i++) {
      try {
        var abs = all[i];
        var text = readAllText(abs);
        var meta = parseHeaderMeta(text);
        var fnName = detectFunctionName(text);
        var methodName = meta.name || fnName;

        if (window.registerMethod && methodName && fnName) {
          var paramNames = detectFunctionParamNames(text, fnName) || [];
          // build a wrapper that maps JSON-RPC params (array/object) to function arguments by name/order
          var wrapperBody = [
            text,
            "\nvar __args = [];",
            "if (typeof params === 'undefined') { __args = []; }",
            "else if (params instanceof Array) { __args = params; }",
            "else if (params && typeof params==='object') { __args = [" +
              (paramNames.length
                ? paramNames
                    .map(function (n) {
                      return "params['" + n + "']";
                    })
                    .join(",")
                : "") +
              "]; }",
            "else { __args = [params]; }",
            "\nreturn " + fnName + ".apply(null, __args);",
          ].join("");
          var impl = new Function("params", wrapperBody);
          window.registerMethod(methodName, impl, {
            description: meta.description,
            params: meta.params,
            returns: meta.returns,
            examples: meta.examples || null,
          });
          registered++;
          safeLog("Registered: " + methodName + " (" + abs + ")");
        } else {
          safeLog("Skipped (no function or name): " + abs);
        }
      } catch (ePer) {
        safeLog("Failed to load: " + all[i] + " — " + (ePer && ePer.message ? ePer.message : String(ePer)));
        // continue with next file
      }
    }
    safeLog("Tools registered: " + registered);
  } catch (e) {
    // Fallback: do nothing; record the error
    try {
      var msg = e && e.message ? e.message : String(e);
      if (!window.__toolLoadLogs) window.__toolLoadLogs = [];
      window.__toolLoadLogs.push("Loader error: " + msg);
    } catch (_) {}
  }
})();

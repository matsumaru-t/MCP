// tools/register.js - global method registry with metadata (JScript for HTA)
(function () {
  if (typeof window === "undefined") return;
  if (!window.methods) window.methods = {};
  if (!window.methodRegistry) window.methodRegistry = {};
  if (!window.__toolLoadLogs) window.__toolLoadLogs = [];

  // registerMethod(name, fn, meta?)
  // meta: { description?: string, params?: string|object, returns?: string, examples?: string[] }
  if (!window.registerMethod) {
    window.registerMethod = function (name, fn, meta) {
      window.methods[name] = fn;
      window.methodRegistry[name] = meta || {};
      try {
        window.__toolLoadLogs.push("registerMethod: " + String(name));
      } catch (e) {}
    };
  }

  // internal helper to list tools
  window.registerMethod(
    "listTools",
    function () {
      var out = [];
      for (var k in window.methodRegistry) {
        if (!window.methodRegistry.hasOwnProperty(k)) continue;
        var m = window.methodRegistry[k] || {};
        out.push({
          name: k,
          description: m.description || null,
          params: m.params || null,
          returns: m.returns || null,
          examples: m.examples || null,
        });
      }
      return out;
    },
    {
      description: "List available tools and usage.",
      params: "none",
      returns: "Array of {name, description, params, returns, examples}",
    }
  );
})();

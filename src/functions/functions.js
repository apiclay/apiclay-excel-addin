/* global CustomFunctions, OfficeRuntime */
/**
 * ApiClay Excel Custom Functions & SharedRuntime REST + MCP client.
 *
 * Formulas:
 *   =APICLAY.CALL(route, [paramsJson], [fieldPath])
 *   =APICLAY.EXTRACT(url, [format], [renderMode])
 *   =APICLAY.SEARCH([query], [limit])               -> GET /v1/catalog/search (free)
 *   =APICLAY.DESCRIBE(vendor)                       -> GET /v1/catalog/<vendor> (free)
 *   =APICLAY.BALANCE()                              -> GET /v1/account/status (free)
 *   =APICLAY.CLIENTAPPS([appId])                    -> POST /v1/mcp (free)
 *
 * SharedRuntime ApiClay REST & MCP methods:
 *   - Catalog:  searchCatalog, describeApi
 *   - Account:  getAccountStatus, getPricingCatalog
 *   - Websets:  createWebset, listWebsets, getWebsetStatus, getWebsetRows,
 *               exportWebsetCsv, controlWebset, enrichValuesWithWebset
 *   - Monitors: listMonitors, createMonitor, updateMonitor, deleteMonitor,
 *               runMonitor, getMonitorDeliveries
 *   - MCP:      callApiViaMcp, listClientApps, createClientApp,
 *               addClientAppRoutes, updateClientApp, callAsClientApp
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    var exported = factory();
    root.ApiClayExcel = exported;
    if (typeof CustomFunctions !== "undefined" && typeof CustomFunctions.associate === "function") {
      CustomFunctions.associate("CALL", exported.call);
      CustomFunctions.associate("EXTRACT", exported.extract);
      CustomFunctions.associate("SEARCH", exported.search);
      CustomFunctions.associate("DESCRIBE", exported.describe);
      CustomFunctions.associate("BALANCE", exported.balance);
      CustomFunctions.associate("CLIENTAPPS", exported.clientApps);
    }
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  var BASE_URL = "https://api.apiclay.com";
  var STORAGE_KEY_API_KEY = "apiclay_excel_api_key_v1";
  var STORAGE_KEY_PROXY = "apiclay_excel_proxy_config_v1";
  var DEFAULT_PROXY_CONFIG = '{"apiclay":"residential","country":"US","cap_bytes":2000000}';
  var DEFAULT_CACHE_TTL_MS = 5 * 60 * 1000;
  var MAX_CACHE_ENTRIES = 500;
  var MAX_EXCEL_CELL_CHARS = 32000;
  var WEBSET_ROWS_PAGE = 500;

  var FORBIDDEN_PATH_KEYS = {
    __proto__: true,
    constructor: true,
    prototype: true,
  };

  var HTTP_METHOD_RE = /^[A-Za-z-]+$/;
  var TEXT_CONTENT_TYPE_RE = /^(?:text\/|application\/(?:json|xml|javascript|ecmascript|x-ndjson|xhtml\+xml|csv|x-www-form-urlencoded)|image\/svg\+xml)/i;
  var STRUCTURED_SUFFIX_RE = /^application\/[a-z0-9.+-]+\+(?:json|xml)$/i;

  function normalizeRoute(raw) {
    if (typeof raw !== "string") {
      throw new Error("Route must be a non-empty string in 'vendor/path' format.");
    }
    var trimmed = raw.trim().replace(/^\/+/, "").replace(/\/+$/, "");
    if (!trimmed) {
      throw new Error("Route must be a non-empty string in 'vendor/path' format.");
    }
    if (/[\x00-\x20\x7f]/.test(trimmed)) {
      throw new Error("Route must not contain whitespace or control characters.");
    }
    if (trimmed.indexOf("?") !== -1 || trimmed.indexOf("#") !== -1 || trimmed.indexOf("\\") !== -1) {
      throw new Error("Route must not contain '?', '#', or '\\'; pass query params via paramsJson.");
    }
    if (trimmed.indexOf("//") !== -1 || /%(?:2e|2f|5c|25|00|3f|23|3b)/i.test(trimmed)) {
      throw new Error("Route contains disallowed traversal sequences.");
    }
    var segs = trimmed.split("/");
    if (segs.length < 2) {
      throw new Error("Route must include both vendor and path (e.g. 'vendor/search').");
    }
    for (var i = 0; i < segs.length; i++) {
      if (!segs[i] || segs[i] === "." || segs[i] === "..") {
        throw new Error("Route must not contain '.' or '..' segments.");
      }
      if (segs[i].indexOf("__") === 0) {
        throw new Error("Route must not contain reserved '__' segments.");
      }
    }
    return trimmed;
  }

  function validateSafeSegment(raw, label) {
    var val = String(raw === undefined || raw === null ? "" : raw).trim();
    var name = label || "segment";
    if (!val) {
      throw new Error(name + " must be a non-empty string.");
    }
    if (/[\x00-\x20\x7f]/.test(val)) {
      throw new Error(name + " must not contain whitespace or control characters.");
    }
    if (val === "." || val === ".." || val.indexOf("/") !== -1 || val.indexOf("\\") !== -1 || val.indexOf("?") !== -1 || val.indexOf("#") !== -1) {
      throw new Error(name + " contains disallowed URL path characters.");
    }
    if (/%(?:2e|2f|5c|25|00|3f|23|3b)/i.test(val)) {
      throw new Error(name + " contains disallowed percent-encoded traversal sequences.");
    }
    return val;
  }

  function validateHeaderValue(raw, label) {
    var val = String(raw === undefined || raw === null ? "" : raw).trim();
    if (!val) {
      throw new Error((label || "header value") + " must be a non-empty string.");
    }
    if (/[\r\n\x00-\x1f\x7f]/.test(val)) {
      throw new Error((label || "header value") + " must not contain control characters.");
    }
    return val;
  }

  function validateHttpMethod(raw, fallback) {
    var m = String(raw || fallback || "GET").trim().toUpperCase();
    if (!HTTP_METHOD_RE.test(m)) {
      throw new Error("HTTP method must contain ASCII letters or hyphens only.");
    }
    return m;
  }

  function validateVendor(raw) {
    return validateSafeSegment(raw, "vendor");
  }

  function validateClientAppVendor(raw) {
    return validateSafeSegment(raw, "vendor");
  }

  function validateBridgeId(raw, label) {
    return validateSafeSegment(raw, label || "id");
  }

  function validateAppId(raw) {
    var id = validateSafeSegment(raw, "appId");
    if (/^apiclay_/i.test(id)) {
      throw new Error("Refusing to use a secret apiclay_* API key where a public Client App ID (app_...) is required.");
    }
    return id;
  }

  function validateClientAppRoutes(rawRoutes) {
    if (!Array.isArray(rawRoutes) || rawRoutes.length === 0) {
      throw new Error("routes must be a non-empty array of {vendor, method, path} objects.");
    }
    var out = [];
    for (var i = 0; i < rawRoutes.length; i++) {
      var r = rawRoutes[i];
      if (!r || typeof r !== "object" || Array.isArray(r)) {
        throw new Error("Each route must be an object with vendor, method, and path.");
      }
      var vendor = validateClientAppVendor(r.vendor);
      var method = validateHttpMethod(r.method, "GET");
      var routePath = String(r.path || "").trim();
      if (!routePath) {
        throw new Error("Route path must be a non-empty string.");
      }
      normalizeRoute(vendor + "/" + routePath.replace(/^\/+/, ""));
      out.push({ vendor: vendor, method: method, path: routePath });
    }
    return out;
  }

  function validateWebOrigins(rawOrigins) {
    if (!Array.isArray(rawOrigins)) {
      throw new Error("webOrigins must be an array of origin strings.");
    }
    var out = [];
    for (var i = 0; i < rawOrigins.length; i++) {
      var origin = String(rawOrigins[i] || "").trim();
      if (!origin || /[\s\x00-\x1f\x7f]/.test(origin)) {
        throw new Error("Each web origin must be a non-empty string without whitespace or control characters.");
      }
      out.push(origin);
    }
    return out;
  }

  function validateExtractUrl(raw) {
    if (typeof raw !== "string") {
      throw new Error("URL must be a non-empty string.");
    }
    var trimmed = raw.trim();
    if (!/^https?:\/\/[^\s/$.?#].[^\s]*$/i.test(trimmed) || /[\r\n\x00-\x1f\x7f]/.test(trimmed)) {
      throw new Error("URL must start with http:// or https:// and contain no whitespace or control characters.");
    }
    return trimmed;
  }

  function validateOwnProxyHost(rawHost) {
    var host = String(rawHost === undefined || rawHost === null ? "" : rawHost).trim();
    if (!host) {
      throw new Error("Proxy host and port is required (for example, proxy.example.com:8080).");
    }
    if (/[\s\x00-\x1f\x7f]/.test(host)) {
      throw new Error("Proxy host and port must not contain spaces or control characters.");
    }
    if (/^[a-z][a-z0-9+.-]*:\/\//i.test(host) || host.indexOf("@") !== -1 || host.indexOf("/") !== -1) {
      throw new Error("Enter only host:port for Proxy host and port (omit http://, username, and password).");
    }
    var lastColon = host.lastIndexOf(":");
    if (lastColon <= 0 || lastColon === host.length - 1) {
      throw new Error("Proxy host and port must be in host:port format (for example, proxy.example.com:8080).");
    }
    var hostPart = host.slice(0, lastColon);
    var portPart = host.slice(lastColon + 1);
    if (!/^\d{1,5}$/.test(portPart)) {
      throw new Error("Proxy port must be a number between 1 and 65535.");
    }
    var portNum = parseInt(portPart, 10);
    if (isNaN(portNum) || portNum < 1 || portNum > 65535) {
      throw new Error("Proxy port must be between 1 and 65535.");
    }
    if (hostPart.indexOf(":") !== -1 && !(hostPart.charAt(0) === "[" && hostPart.charAt(hostPart.length - 1) === "]")) {
      throw new Error("Wrap IPv6 proxy hosts in brackets (for example, [::1]:8080).");
    }
    return host;
  }

  function getProxySummary(raw) {
    var parsed;
    try {
      parsed = JSON.parse(raw || DEFAULT_PROXY_CONFIG);
    } catch (_) {
      parsed = JSON.parse(DEFAULT_PROXY_CONFIG);
    }
    if (parsed && typeof parsed === "object" && !Array.isArray(parsed) && parsed.hostname) {
      return {
        mode: "own",
        poolType: "residential",
        country: "US",
        capBytes: 2000000,
        hostname: String(parsed.hostname || ""),
        username: String(parsed.username || ""),
        passwordSet: Boolean(parsed.password),
      };
    }
    return {
      mode: "apiclay",
      poolType: String((parsed && parsed.apiclay) || "residential"),
      country: String((parsed && parsed.country) || "US"),
      capBytes: parsed && parsed.cap_bytes !== undefined && parsed.cap_bytes !== null ? Number(parsed.cap_bytes) : 2000000,
      hostname: "",
      username: "",
      passwordSet: false,
    };
  }

  function validateProxyConfig(raw) {
    if (!raw || typeof raw !== "string" || !raw.trim()) {
      return DEFAULT_PROXY_CONFIG;
    }
    var parsed;
    try {
      parsed = JSON.parse(raw);
    } catch (_) {
      throw new Error("Proxy config must be valid JSON.");
    }
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      throw new Error("Proxy config must be a JSON object.");
    }
    if (parsed.hostname !== undefined) {
      parsed.hostname = validateOwnProxyHost(parsed.hostname);
    }
    var serialized = JSON.stringify(parsed);
    if (/[\r\n\x00]/.test(serialized)) {
      throw new Error("Proxy config contains invalid header control characters.");
    }
    return serialized;
  }

  function toWebsetProxyConfig(raw) {
    var parsed = raw;
    if (typeof raw === "string") {
      parsed = JSON.parse(validateProxyConfig(raw));
    } else if (!raw) {
      parsed = JSON.parse(DEFAULT_PROXY_CONFIG);
    }
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      throw new Error("Webset proxy must be a JSON object.");
    }
    if (parsed.apiclay && !parsed.visibility) {
      var apiOut = { visibility: "apiclay", type: String(parsed.apiclay) };
      var keys = Object.keys(parsed);
      for (var i = 0; i < keys.length; i++) {
        var k = keys[i];
        if (k === "apiclay") continue;
        if (k === "cap_bytes" && parsed[k] !== undefined && parsed[k] !== null && parsed[k] !== "") {
          apiOut.cap_bytes = Number(parsed[k]);
        } else if (parsed[k] !== undefined && parsed[k] !== null) {
          apiOut[k] = parsed[k];
        }
      }
      return apiOut;
    }
    if (parsed.hostname) {
      var ownUser = String(parsed.username || "").trim();
      var ownPass = String(parsed.password || "");
      if (!ownUser || !ownPass) {
        throw new Error("Own-proxy bulk Webset Extract requires both a non-empty proxy username and password.");
      }
    }
    return parsed;
  }

  function proxyCacheFingerprint(proxyJson) {
    var s = getProxySummary(proxyJson);
    if (s.mode === "own") {
      return "own|" + String(s.hostname || "").toLowerCase() + "|" + String(s.username || "") + "|" + (s.passwordSet ? "1" : "0");
    }
    return "apiclay|" + String(s.poolType || "") + "|" + String(s.country || "") + "|" + String(s.capBytes || "");
  }

  function maskKey(key) {
    if (!key || typeof key !== "string") return "";
    if (key.length <= 8) return "****";
    return key.slice(0, 8) + "..." + key.slice(-4);
  }

  function serializeQuery(paramsJson) {
    if (paramsJson === undefined || paramsJson === null || paramsJson === "") {
      return "";
    }
    var obj = paramsJson;
    if (typeof paramsJson === "string") {
      var trimmed = paramsJson.trim();
      if (!trimmed) return "";
      try {
        obj = JSON.parse(trimmed);
      } catch (_) {
        throw new Error("paramsJson must be a valid JSON object string.");
      }
    }
    if (!obj || typeof obj !== "object" || Array.isArray(obj)) {
      throw new Error("paramsJson must be a JSON object.");
    }
    var keys = Object.keys(obj).sort();
    var parts = [];
    for (var i = 0; i < keys.length; i++) {
      var k = keys[i];
      var v = obj[k];
      if (v === undefined || v === null) continue;
      if (Array.isArray(v)) {
        for (var j = 0; j < v.length; j++) {
          if (v[j] === undefined || v[j] === null) continue;
          var itemStr = typeof v[j] === "object" ? JSON.stringify(v[j]) : String(v[j]);
          parts.push(encodeURIComponent(k) + "=" + encodeURIComponent(itemStr));
        }
      } else {
        var valStr = typeof v === "object" ? JSON.stringify(v) : String(v);
        parts.push(encodeURIComponent(k) + "=" + encodeURIComponent(valStr));
      }
    }
    return parts.join("&");
  }

  function extractFieldPath(data, fieldPath) {
    if (fieldPath === undefined || fieldPath === null || String(fieldPath).trim() === "") {
      return data;
    }
    var cleanPath = String(fieldPath).trim().replace(/^\$\.?/, "");
    if (!cleanPath) return data;

    var tokens = [];
    var re = /[^.[\]]+|\[(\d+|"[^"]*"|'[^']*')\]/g;
    var match;
    while ((match = re.exec(cleanPath)) !== null) {
      var tok = match[1] !== undefined ? match[1].replace(/^['"]|['"]$/g, "") : match[0];
      if (FORBIDDEN_PATH_KEYS[tok]) {
        throw new Error("Disallowed fieldPath key: " + tok);
      }
      tokens.push(tok);
    }

    var current = data;
    for (var i = 0; i < tokens.length; i++) {
      if (current === null || current === undefined) return "";
      var seg = tokens[i];
      if (Array.isArray(current)) {
        var idx = parseInt(seg, 10);
        if (isNaN(idx) || idx < 0 || idx >= current.length) return "";
        current = current[idx];
      } else if (typeof current === "object") {
        if (!Object.prototype.hasOwnProperty.call(current, seg)) return "";
        current = current[seg];
      } else {
        return "";
      }
    }
    return current;
  }

  function truncateForExcel(str) {
    if (str.length <= MAX_EXCEL_CELL_CHARS) return str;
    return str.slice(0, MAX_EXCEL_CELL_CHARS - 16) + "\n...[truncated]";
  }

  function formatScalar(val) {
    if (val === null || val === undefined) return "";
    if (typeof val === "number" || typeof val === "boolean") return val;
    if (typeof val === "string") return truncateForExcel(val);
    return truncateForExcel(JSON.stringify(val));
  }

  function isTextContentType(contentType) {
    if (!contentType || typeof contentType !== "string") return true;
    var base = contentType.split(";")[0].trim().toLowerCase();
    if (!base) return true;
    return TEXT_CONTENT_TYPE_RE.test(base) || STRUCTURED_SUFFIX_RE.test(base);
  }

  function getResponseHeader(res, headerName) {
    if (!res || !res.headers || !headerName) return "";
    var target = String(headerName).toLowerCase();
    if (typeof res.headers.get === "function") {
      return String(res.headers.get(target) || "");
    }
    var keys = Object.keys(res.headers);
    for (var i = 0; i < keys.length; i++) {
      if (keys[i].toLowerCase() === target) {
        return String(res.headers[keys[i]] || "");
      }
    }
    return "";
  }

  function getContentTypeHeader(res) {
    return getResponseHeader(res, "content-type");
  }

  async function readBinaryNotice(res, contentType) {
    var base = String(contentType || "application/octet-stream").split(";")[0].trim().toLowerCase() || "application/octet-stream";
    var rawLen = getResponseHeader(res, "content-length").trim();
    var parsedLen = rawLen !== "" ? Number(rawLen) : NaN;
    var size = Number.isFinite(parsedLen) && parsedLen > 0 ? Math.floor(parsedLen) : 0;
    if (res && res.body && typeof res.body.cancel === "function") {
      try {
        await res.body.cancel();
      } catch (_) {
        // Ignore cancel errors on already-closed streams
      }
    }
    return "[Binary response (" + base + (size > 0 ? ", " + size + " bytes" : "") + ") cannot be displayed in a spreadsheet cell]";
  }

  function formatIsoTimestamp(epochSeconds) {
    if (epochSeconds === undefined || epochSeconds === null || epochSeconds === "") return "";
    var n = Number(epochSeconds);
    if (!Number.isFinite(n) || n <= 0) return "";
    var ms = n < 1e12 ? n * 1000 : n;
    if (!Number.isFinite(ms) || Math.abs(ms) > 8.64e15) return "";
    var d = new Date(ms);
    return isNaN(d.getTime()) ? "" : d.toISOString();
  }

  function formatHttpError(status, text, isCalledApi) {
    var detail = "";
    var ownCode = "";
    try {
      var parsed = JSON.parse(text);
      if (parsed && typeof parsed === "object") {
        detail = parsed.message || parsed.error || parsed.code || "";
        if (typeof parsed.code === "string" && parsed.code === parsed.error) {
          ownCode = parsed.code;
        }
      }
    } catch (_) {
      detail = String(text || "").slice(0, 200);
    }
    if (isCalledApi) {
      if (ownCode === "AUTH_FAILED") {
        return "ApiClay auth error (" + status + "): " + (detail || "check your API key in the ApiClay task pane.");
      }
      if (ownCode === "INSUFFICIENT_BALANCE") {
        return "ApiClay credits exhausted (402). Add credits at https://apiclay.com/dashboard/credits.";
      }
      if (ownCode === "RATE_LIMIT_REACHED") {
        return "ApiClay rate limit reached (429): " + (detail || "retry shortly.");
      }
      if (status === 401 || status === 402 || status === 403 || status === 429) {
        return "The called API returned HTTP " + status + (detail ? ": " + detail : "") + ". This error came from the upstream API, not your ApiClay account.";
      }
      return "The called API returned HTTP " + status + (detail ? ": " + detail : "");
    }
    if (status === 401 || (status === 403 && ownCode === "AUTH_FAILED")) {
      return "ApiClay auth error (" + status + "): " + (detail || "check your API key in the ApiClay task pane.");
    }
    if (status === 403) {
      return "ApiClay HTTP 403" + (detail ? ": " + detail : ": access denied");
    }
    if (status === 402) {
      return "ApiClay credits exhausted (402). Add credits at https://apiclay.com/dashboard/credits.";
    }
    if (status === 429) {
      return "ApiClay rate limit reached (429): " + (detail || "retry shortly.");
    }
    return "ApiClay HTTP " + status + (detail ? ": " + detail : "");
  }

  function createDefaultStorage() {
    if (typeof OfficeRuntime !== "undefined" && OfficeRuntime && OfficeRuntime.storage) {
      return OfficeRuntime.storage;
    }
    if (typeof globalThis !== "undefined" && globalThis.localStorage) {
      return {
        getItem: function (k) { return Promise.resolve(globalThis.localStorage.getItem(k)); },
        setItem: function (k, v) { globalThis.localStorage.setItem(k, v); return Promise.resolve(); },
        removeItem: function (k) { globalThis.localStorage.removeItem(k); return Promise.resolve(); },
      };
    }
    var mem = new Map();
    return {
      getItem: function (k) { return Promise.resolve(mem.has(k) ? mem.get(k) : null); },
      setItem: function (k, v) { mem.set(k, String(v)); return Promise.resolve(); },
      removeItem: function (k) { mem.delete(k); return Promise.resolve(); },
    };
  }

  function createApiClayExcelRuntime(opts) {
    opts = opts || {};
    var fetchImpl = opts.fetchImpl || function () {
      if (typeof globalThis.fetch !== "function") {
        return Promise.reject(new Error("fetch is not available in this runtime."));
      }
      return globalThis.fetch.apply(globalThis, arguments);
    };
    var storage = opts.storage || createDefaultStorage();
    var clockMs = opts.clockMs || function () { return Date.now(); };
    var sleepMs = opts.sleepMs || function (ms) {
      return new Promise(function (resolve) { setTimeout(resolve, ms); });
    };
    var cacheTtlMs = typeof opts.cacheTtlMs === "number" ? opts.cacheTtlMs : DEFAULT_CACHE_TTL_MS;
    var cache = new Map();

    function cacheGet(key) {
      var entry = cache.get(key);
      if (!entry) return null;
      if (clockMs() >= entry.expiresAt) {
        cache.delete(key);
        return null;
      }
      cache.delete(key);
      cache.set(key, entry);
      return entry.value;
    }

    function cacheSet(key, value) {
      if (cache.size >= MAX_CACHE_ENTRIES) {
        var oldestKey = cache.keys().next().value;
        if (oldestKey !== undefined) cache.delete(oldestKey);
      }
      cache.set(key, { value: value, expiresAt: clockMs() + cacheTtlMs });
    }

    function clearCache() {
      cache.clear();
    }

    function getCacheStats() {
      var now = clockMs();
      var active = 0;
      cache.forEach(function (entry, k) {
        if (now >= entry.expiresAt) {
          cache.delete(k);
        } else {
          active++;
        }
      });
      return { entries: active, maxEntries: MAX_CACHE_ENTRIES, ttlSeconds: Math.round(cacheTtlMs / 1000) };
    }

    async function setApiKey(apiKey) {
      if (typeof apiKey !== "string") throw new Error("API key must be a string.");
      var trimmed = apiKey.trim();
      if (!trimmed || trimmed.length < 8 || /[\s\x00-\x1f\x7f]/.test(trimmed)) {
        throw new Error("Enter a valid ApiClay API key without whitespace.");
      }
      await storage.setItem(STORAGE_KEY_API_KEY, trimmed);
      clearCache();
      return { configured: true, maskedKey: maskKey(trimmed) };
    }

    async function clearApiKey() {
      await storage.removeItem(STORAGE_KEY_API_KEY);
      clearCache();
      return { configured: false, maskedKey: "" };
    }

    async function getApiKeyStatus() {
      var key = await storage.getItem(STORAGE_KEY_API_KEY);
      var proxy = (await storage.getItem(STORAGE_KEY_PROXY)) || DEFAULT_PROXY_CONFIG;
      var summary = getProxySummary(proxy);
      return {
        configured: Boolean(key),
        maskedKey: maskKey(key || ""),
        proxyConfig: summary.mode === "own" ? "" : proxy,
        proxySummary: summary,
      };
    }

    async function setProxyConfig(proxyJson) {
      var normalized = validateProxyConfig(proxyJson);
      await storage.setItem(STORAGE_KEY_PROXY, normalized);
      clearCache();
      var summary = getProxySummary(normalized);
      return {
        proxyConfig: summary.mode === "own" ? "" : normalized,
        proxySummary: summary,
      };
    }

    async function saveProxySettings(options) {
      options = options || {};
      var mode = String(options.mode || "apiclay").trim().toLowerCase();
      var payload;
      if (mode === "own") {
        var host = validateOwnProxyHost(options.hostname);
        var username = String(options.username === undefined || options.username === null ? "" : options.username).trim();
        if (/[\r\n\x00-\x1f\x7f]/.test(username)) {
          throw new Error("Proxy username must not contain control characters.");
        }
        var suppliedPassword = options.password === undefined || options.password === null ? "" : String(options.password);
        if (/[\r\n\x00]/.test(suppliedPassword)) {
          throw new Error("Proxy password contains invalid characters.");
        }
        var finalPassword = suppliedPassword;
        if (!finalPassword && !options.clearPassword) {
          var prevRaw = await storage.getItem(STORAGE_KEY_PROXY);
          if (prevRaw) {
            try {
              var prev = JSON.parse(prevRaw);
              if (prev && typeof prev === "object" && prev.hostname && String(prev.hostname).trim().toLowerCase() === host.toLowerCase() && prev.password) {
                finalPassword = String(prev.password);
              }
            } catch (_) {
              // Ignore malformed prior config
            }
          }
        }
        payload = { hostname: host, username: username, password: finalPassword };
      } else {
        var poolType = validateHeaderValue(String(options.poolType || "residential").trim().toLowerCase(), "proxy pool");
        var country = String(options.country === undefined || options.country === null ? "US" : options.country).trim().toUpperCase();
        if (country && /[\s\r\n\x00-\x1f\x7f]/.test(country)) {
          throw new Error("Proxy country must not contain spaces or control characters.");
        }
        payload = { apiclay: poolType };
        if (country) payload.country = country;
        if (options.capBytes !== undefined && options.capBytes !== null && String(options.capBytes).trim() !== "") {
          var capNum = Number(options.capBytes);
          if (!Number.isFinite(capNum) || capNum <= 0) {
            throw new Error("Max proxy bytes must be a positive number.");
          }
          payload.cap_bytes = Math.floor(capNum);
        }
      }
      var normalized = validateProxyConfig(JSON.stringify(payload));
      await storage.setItem(STORAGE_KEY_PROXY, normalized);
      clearCache();
      return { proxySummary: getProxySummary(normalized) };
    }

    async function requireApiKey() {
      var key = await storage.getItem(STORAGE_KEY_API_KEY);
      if (!key || !String(key).trim()) {
        throw new Error("ApiClay API key not configured. Open the ApiClay task pane to enter your key.");
      }
      return String(key).trim();
    }

    async function fetchV1Json(method, pathAndQuery, bodyObj, cacheKey) {
      var m = String(method || "GET").trim().toUpperCase();
      if (cacheKey && m === "GET") {
        var cached = cacheGet(cacheKey);
        if (cached !== null) return cached;
      }
      var apiKey = await requireApiKey();
      var headers = {
        Authorization: "Bearer " + apiKey,
        Accept: "application/json",
      };
      var init = { method: m, headers: headers };
      if (bodyObj !== undefined && bodyObj !== null && (m === "POST" || m === "PUT" || m === "PATCH")) {
        headers["Content-Type"] = "application/json";
        init.body = JSON.stringify(bodyObj);
      }
      var res = await fetchImpl(BASE_URL + pathAndQuery, init);
      var text = await res.text();
      if (!res.ok) {
        throw new Error(formatHttpError(res.status, text));
      }
      if (res.status === 204 || !text || !text.trim()) {
        return { status: res.status };
      }
      var parsed = JSON.parse(text);
      if (cacheKey && m === "GET") {
        cacheSet(cacheKey, parsed);
      }
      return parsed;
    }

    async function callMcpTool(toolName, argsObj, cacheKey) {
      if (cacheKey) {
        var cached = cacheGet(cacheKey);
        if (cached !== null) return cached;
      }
      var apiKey = await requireApiKey();
      var res = await fetchImpl(BASE_URL + "/v1/mcp", {
        method: "POST",
        headers: {
          Authorization: "Bearer " + apiKey,
          "Content-Type": "application/json",
          Accept: "application/json",
          "MCP-Protocol-Version": "2025-06-18",
        },
        body: JSON.stringify({
          jsonrpc: "2.0",
          id: 1,
          method: "tools/call",
          params: {
            name: toolName,
            arguments: argsObj || {},
          },
        }),
      });
      var text = await res.text();
      if (!res.ok) {
        throw new Error(formatHttpError(res.status, text));
      }
      var rpc = JSON.parse(text);
      if (rpc.error) {
        throw new Error("ApiClay MCP error: " + (rpc.error.message || "unknown error"));
      }
      var result = rpc.result || {};
      var data;
      if (result.structuredContent) {
        data = result.structuredContent;
      } else if (result.content && result.content[0] && typeof result.content[0].text === "string") {
        try {
          data = JSON.parse(result.content[0].text);
        } catch (_) {
          data = { message: result.content[0].text };
        }
      } else {
        data = {};
      }
      if (result.isError) {
        var errCode = data && data.error && data.error.code ? data.error.code : "ERROR";
        var errMsg = (data && data.error && data.error.message) ||
          (data && data.message) ||
          (result.content && result.content[0] && result.content[0].text) ||
          "MCP tool call failed";
        throw new Error("ApiClay MCP tool error (" + errCode + "): " + errMsg);
      }
      if (cacheKey) {
        cacheSet(cacheKey, data);
      }
      return data;
    }

    async function call(route, paramsJson, fieldPath, options) {
      var opts = options && typeof options === "object" ? options : {};
      var asyncMode = opts.asyncMode === true;
      var cleanRoute = normalizeRoute(route);
      var qs = serializeQuery(paramsJson);
      var url = BASE_URL + "/v1/api/" + cleanRoute + (qs ? "?" + qs : "");
      var cacheKey = "call:" + url;

      var payload = asyncMode ? null : cacheGet(cacheKey);
      if (payload === null) {
        var apiKey = await requireApiKey();
        var reqHeaders = {
          Authorization: "Bearer " + apiKey,
          Accept: "application/json, text/plain;q=0.9",
        };
        if (asyncMode) {
          reqHeaders["X-ApiClay-Async"] = "true";
        }
        var res = await fetchImpl(url, {
          method: "GET",
          headers: reqHeaders,
        });
        var contentType = getContentTypeHeader(res);
        if (!res.ok) {
          throw new Error(formatHttpError(res.status, await res.text(), true));
        }
        if (!isTextContentType(contentType)) {
          return await readBinaryNotice(res, contentType);
        }
        var text = await res.text();
        try {
          payload = JSON.parse(text);
        } catch (_) {
          payload = text;
        }
        if (!asyncMode) {
          cacheSet(cacheKey, payload);
        }
      }

      var extracted = extractFieldPath(payload, fieldPath);
      return formatScalar(extracted);
    }

    async function getAsyncRun(runId) {
      var id = validateBridgeId(runId, "runId");
      return fetchV1Json("GET", "/v1/api/apiclay/runs/" + id, null, null);
    }

    async function cancelAsyncRun(runId) {
      var id = validateBridgeId(runId, "runId");
      return fetchV1Json("DELETE", "/v1/api/apiclay/runs/" + id, null, null);
    }

    async function approveAsyncRun(runId, payload) {
      var id = validateBridgeId(runId, "runId");
      if (payload !== undefined && (typeof payload !== "object" || payload === null || Array.isArray(payload))) {
        throw new Error("Approval payload must be an object.");
      }
      return fetchV1Json("POST", "/v1/api/apiclay/runs/" + id + "/approve", payload || {}, null);
    }

    async function extract(url, format, renderMode) {
      var cleanUrl = validateExtractUrl(url);
      var cleanFormat = validateHeaderValue(format ? String(format).trim().toLowerCase() : "markdown", "format");
      var cleanRender = validateHeaderValue(renderMode ? String(renderMode).trim().toLowerCase() : "auto", "renderMode");

      var storedProxy = await storage.getItem(STORAGE_KEY_PROXY);
      var proxyHeader = validateProxyConfig(storedProxy || DEFAULT_PROXY_CONFIG);
      var endpoint = BASE_URL + "/v1/api/apiclay/extract?url=" + encodeURIComponent(cleanUrl);
      var cacheKey = "extract:" + cleanFormat + ":" + cleanRender + ":" + proxyCacheFingerprint(proxyHeader) + ":" + endpoint;
      var cached = cacheGet(cacheKey);
      if (cached !== null) {
        return truncateForExcel(cached);
      }

      var apiKey = await requireApiKey();

      var res = await fetchImpl(endpoint, {
        method: "GET",
        headers: {
          Authorization: "Bearer " + apiKey,
          "X-Proxy-Config": proxyHeader,
          "X-ApiClay-Html": cleanFormat,
          "X-ApiClay-Render": cleanRender,
        },
      });
      var contentType = getContentTypeHeader(res);
      if (!res.ok) {
        throw new Error(formatHttpError(res.status, await res.text(), false));
      }
      if (!isTextContentType(contentType)) {
        return await readBinaryNotice(res, contentType);
      }
      var text = await res.text();
      cacheSet(cacheKey, text);
      return truncateForExcel(text);
    }

    async function searchCatalog(query, limit, category, datasourceType) {
      var q = query === undefined || query === null ? "" : String(query).trim();
      var lim = 10;
      if (limit !== undefined && limit !== null && limit !== "") {
        if (typeof limit === "boolean") throw new Error("limit must be a positive integer.");
        var parsedLim = Number(limit);
        if (!Number.isInteger(parsedLim) || parsedLim < 1) throw new Error("limit must be a positive integer.");
        lim = parsedLim;
      }
      var params = { limit: lim };
      if (q) params.q = q;
      if (category && String(category).trim()) params.category = String(category).trim();
      if (datasourceType && String(datasourceType).trim()) params.datasource_type = String(datasourceType).trim();
      var qs = serializeQuery(params);
      return fetchV1Json("GET", "/v1/catalog/search" + (qs ? "?" + qs : ""), null, "catalog:search:" + qs);
    }

    async function search(query, limit) {
      var data = await searchCatalog(query, limit);
      var rows = [["Vendor", "Title", "Category", "Datasource", "Credits/Call", "Routes"]];
      var items = Array.isArray(data.results) ? data.results : [];
      for (var i = 0; i < items.length; i++) {
        var it = items[i] || {};
        var credits = it.pricing && it.pricing.credits_per_call !== undefined ? it.pricing.credits_per_call : "";
        rows.push([
          String(it.vendor || ""),
          String(it.title || ""),
          String(it.category || ""),
          String(it.datasource_type || ""),
          credits,
          it.route_count !== undefined ? it.route_count : "",
        ]);
      }
      return rows;
    }

    async function describeApi(vendor) {
      var cleanVendor = validateVendor(vendor);
      return fetchV1Json("GET", "/v1/catalog/" + encodeURIComponent(cleanVendor), null, "catalog:vendor:" + cleanVendor);
    }

    async function describe(vendor) {
      var data = await describeApi(vendor);
      var credits = data.pricing && data.pricing.credits_per_call !== undefined ? data.pricing.credits_per_call : "";
      var rows = [["Method", "Path", "Kind", "Name", "Credits/Call"]];
      var routes = Array.isArray(data.routes) ? data.routes : [];
      for (var i = 0; i < routes.length; i++) {
        var r = routes[i] || {};
        rows.push([
          String(r.method || "GET"),
          String(r.path || ""),
          String(r.kind || data.datasource_type || ""),
          String(r.name || ""),
          credits,
        ]);
      }
      return rows;
    }

    async function getAccountStatus(tz, includeAnalytics, days, startDate) {
      var params = {};
      if (tz && typeof tz === "object" && !Array.isArray(tz)) {
        var opts = tz;
        tz = opts.tz;
        includeAnalytics = opts.includeAnalytics !== undefined ? opts.includeAnalytics : opts.include_analytics;
        days = opts.days;
        startDate = opts.startDate !== undefined ? opts.startDate : opts.start_date;
      }
      if (tz && String(tz).trim()) params.tz = String(tz).trim();
      if (includeAnalytics) params.include_analytics = "1";
      if (days !== undefined && days !== null && days !== "") {
        if (typeof days === "boolean" || !Number.isInteger(Number(days)) || Number(days) < 1 || Number(days) > 7) {
          throw new Error("days must be an integer between 1 and 7.");
        }
        params.days = Number(days);
      }
      if (startDate !== undefined && startDate !== null && String(startDate).trim()) {
        var rawDate = String(startDate).trim();
        if (!/^\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}:\d{2}(?:\.\d{1,6})?(?:Z|[+-]\d{2}:?\d{2})?)?$/.test(rawDate)) {
          throw new Error("startDate must be in YYYY-MM-DD format.");
        }
        var cleanDate = rawDate.slice(0, 10);
        var parsedDate = new Date(cleanDate + "T00:00:00Z");
        if (isNaN(parsedDate.getTime()) || parsedDate.toISOString().slice(0, 10) !== cleanDate) {
          throw new Error("startDate must be a valid calendar date in YYYY-MM-DD format.");
        }
        params.start_date = cleanDate;
      }
      var qs = serializeQuery(params);
      return fetchV1Json("GET", "/v1/account/status" + (qs ? "?" + qs : ""), null, null);
    }

    async function balance() {
      var status = await getAccountStatus("UTC", false);
      return status && status.balance !== undefined ? Number(status.balance) : 0;
    }

    async function getPricingCatalog() {
      return fetchV1Json("GET", "/v1/pricing/catalog", null, "pricing:catalog");
    }

    // -- Native /v1/websets bulk enrichment ---------------------------------

    async function createWebset(payload) {
      if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
        throw new Error("Webset payload must be an object.");
      }
      if (!Array.isArray(payload.rows) || payload.rows.length === 0) {
        throw new Error("Webset rows must be a non-empty array.");
      }
      return fetchV1Json("POST", "/v1/websets", payload, null);
    }

    async function listWebsets() {
      return fetchV1Json("GET", "/v1/websets", null, null);
    }

    async function getWebsetStatus(websetId) {
      return fetchV1Json("GET", "/v1/websets/" + validateBridgeId(websetId, "websetId"), null, null);
    }

    async function getWebsetRows(websetId, offset, limit) {
      var id = validateBridgeId(websetId, "websetId");
      var off = 0;
      if (offset !== undefined && offset !== null && offset !== "") {
        if (typeof offset === "boolean" || !Number.isInteger(Number(offset)) || Number(offset) < 0) {
          throw new Error("offset must be a non-negative integer.");
        }
        off = Number(offset);
      }
      var lim = 100;
      if (limit !== undefined && limit !== null && limit !== "") {
        if (typeof limit === "boolean" || !Number.isInteger(Number(limit)) || Number(limit) < 1) {
          throw new Error("limit must be a positive integer.");
        }
        lim = Number(limit);
      }
      return fetchV1Json("GET", "/v1/websets/" + id + "/rows?" + serializeQuery({ offset: off, limit: lim }), null, null);
    }

    async function exportWebset(websetId, format) {
      var id = validateBridgeId(websetId, "websetId");
      var fmt = String(format || "csv").trim().toLowerCase();
      if (fmt !== "csv" && fmt !== "jsonl") {
        throw new Error("Export format must be 'csv' or 'jsonl'.");
      }
      return fetchV1Json("GET", "/v1/websets/" + id + "/export." + fmt, null, null);
    }

    async function exportWebsetCsv(websetId) {
      return exportWebset(websetId, "csv");
    }

    async function exportWebsetJsonl(websetId) {
      return exportWebset(websetId, "jsonl");
    }

    async function controlWebset(websetId, action, bodyObj) {
      var id = validateBridgeId(websetId, "websetId");
      var act = validateSafeSegment(String(action || "").trim().toLowerCase(), "action");
      var payload = {};
      if (bodyObj && typeof bodyObj === "object" && !Array.isArray(bodyObj)) {
        var bKeys = Object.keys(bodyObj);
        for (var bi = 0; bi < bKeys.length; bi++) {
          payload[bKeys[bi]] = bodyObj[bKeys[bi]];
        }
      }
      if (act === "resume" && payload.maxCostCredits !== undefined) {
        var capRaw = payload.maxCostCredits;
        delete payload.maxCostCredits;
        if (capRaw !== null && String(capRaw).trim() !== "") {
          if (typeof capRaw === "boolean" || !Number.isFinite(Number(capRaw)) || Number(capRaw) <= 0) {
            throw new Error("maxCostCredits must be a positive number.");
          }
          payload.max_cost_credits = Number(capRaw);
        }
      }
      return fetchV1Json("POST", "/v1/websets/" + id + "/" + act, payload, null);
    }

    async function deleteWebset(websetId) {
      var id = validateBridgeId(websetId, "websetId");
      return fetchV1Json("DELETE", "/v1/websets/" + id, null, null);
    }

    var MAX_WEBSET_ROW_PAGES = 200;

    async function fetchWebsetCompletedRows(options) {
      options = options || {};
      var websetId = validateBridgeId(options.websetId, "websetId");
      var mode = options.mode === "extract" ? "extract" : "route";
      var rowCount = parseInt(options.rowCount, 10);
      var valueIndices = Array.isArray(options.valueIndices) ? options.valueIndices : [];
      var existingOutputs = Array.isArray(options.existingOutputs) ? options.existingOutputs : null;
      if (isNaN(rowCount) || rowCount < 0) rowCount = valueIndices.length;
      var maxPages = parseInt(options.maxPages, 10);
      if (isNaN(maxPages) || maxPages < 1) maxPages = MAX_WEBSET_ROW_PAGES;

      var detail = options.detail || null;
      var status = options.status ? String(options.status) : "";
      if (!status) {
        var polled = await getWebsetStatus(websetId);
        detail = polled.webset || polled;
        status = String(detail.status || "running");
      }

      var outputs = [];
      var written = [];
      for (var i = 0; i < rowCount; i++) {
        outputs.push(existingOutputs && i < existingOutputs.length ? existingOutputs[i] : "");
        written.push(false);
      }

      var counts = detail && detail.counts && typeof detail.counts === "object" ? detail.counts : null;
      var baseSkipped = Number(options.initialSkipped) || 0;
      var countOk = counts ? Number(counts.ok !== undefined ? counts.ok : (counts.succeeded || 0)) : 0;
      var countFailed = counts ? Number(counts.failed || 0) : 0;
      var countSkipped = counts ? Number(counts.skipped || 0) : 0;
      var countDone = counts
        ? Number(counts.done !== undefined ? counts.done : (countOk + countFailed + countSkipped))
        : 0;

      var isTerminal =
        status === "done" ||
        status === "completed" ||
        status === "paused" ||
        status === "cancelled" ||
        status === "failed";
      var hasWriteTarget = valueIndices.length > 0 || rowCount > 0;

      var processed = !isTerminal || !hasWriteTarget ? countDone : 0;
      var succeeded = !isTerminal || !hasWriteTarget ? countOk : 0;
      var failed = !isTerminal || !hasWriteTarget ? countFailed : 0;
      var skipped = !isTerminal || !hasWriteTarget ? (baseSkipped + countSkipped) : baseSkipped;

      if (isTerminal && hasWriteTarget) {
        var totalExpected = valueIndices.length;
        var nextOffset = 0;
        var seenOffsets = Object.create(null);
        var seenIndices = Object.create(null);
        var seenCount = 0;
        var pageCount = 0;

        while (pageCount < maxPages && (totalExpected === 0 || seenCount < totalExpected)) {
          if (seenOffsets[String(nextOffset)]) break;
          seenOffsets[String(nextOffset)] = true;
          pageCount++;

          var limitArg = totalExpected > 0 ? Math.min(WEBSET_ROWS_PAGE, Math.max(1, totalExpected - seenCount)) : WEBSET_ROWS_PAGE;
          var page = await getWebsetRows(websetId, nextOffset, limitArg);
          var list = Array.isArray(page.rows) ? page.rows : [];
          if (list.length === 0) break;

          for (var p = 0; p < list.length; p++) {
            var item = list[p] || {};
            var idx = typeof item.index === "number" ? item.index : nextOffset + p;
            if (seenIndices[String(idx)]) continue;
            var origIdx = valueIndices.length > 0 ? valueIndices[idx] : idx;
            if (origIdx === undefined || origIdx < 0 || (rowCount > 0 && origIdx >= rowCount)) continue;
            seenIndices[String(idx)] = true;
            seenCount++;

            if (item.status === "skipped") {
              skipped++;
              continue;
            }
            if (item.status === "pending" || item.status === "queued" || item.status === "running") {
              continue;
            }
            processed++;
            if (item.error || item.status === "failed") {
              failed++;
              outputs[origIdx] = "ERROR: " + String(item.error || "Row failed");
              written[origIdx] = true;
            } else {
              var extracted = mode === "route" ? extractFieldPath(item.result, options.fieldPath) : item.result;
              succeeded++;
              outputs[origIdx] = formatScalar(extracted);
              written[origIdx] = true;
            }
          }

          if (page.next_offset !== undefined && page.next_offset !== null) {
            var cand = Number(page.next_offset);
            if (!Number.isInteger(cand) || cand <= nextOffset || seenOffsets[String(cand)]) {
              break;
            }
            nextOffset = cand;
          } else {
            if (list.length < WEBSET_ROWS_PAGE) break;
            nextOffset += list.length;
          }
        }
      }

      return {
        websetId: websetId,
        status: status,
        processed: processed,
        succeeded: succeeded,
        skipped: skipped,
        failed: failed,
        spentCredits: detail && detail.spent_credits !== undefined ? detail.spent_credits : 0,
        valueIndices: valueIndices,
        outputs: outputs,
        written: written,
      };
    }

    async function enrichValuesWithWebset(options) {
      options = options || {};
      var values = Array.isArray(options.values) ? options.values : [];
      var existingOutputs = Array.isArray(options.existingOutputs) ? options.existingOutputs : null;
      var mode = options.mode === "extract" ? "extract" : "route";
      var concurrency = 8;
      if (options.concurrency !== undefined && options.concurrency !== null && options.concurrency !== "") {
        if (typeof options.concurrency === "boolean" || !Number.isInteger(Number(options.concurrency)) || Number(options.concurrency) < 1) {
          throw new Error("concurrency must be a positive integer.");
        }
        concurrency = Number(options.concurrency);
      }
      var seedRows = [];
      var valueIndices = [];
      var skipped = 0;

      for (var i = 0; i < values.length; i++) {
        var str = values[i] === null || values[i] === undefined ? "" : String(values[i]).trim();
        if (!str) {
          skipped++;
          continue;
        }
        if (mode === "extract") {
          validateExtractUrl(str);
          seedRows.push({ url: str });
        } else {
          seedRows.push({ input: str });
        }
        valueIndices.push(i);
      }

      var outputs = values.map(function (_, idx) {
        return existingOutputs && idx < existingOutputs.length ? existingOutputs[idx] : "";
      });
      var written = values.map(function () { return false; });
      if (seedRows.length === 0) {
        return { websetId: "", status: "done", processed: 0, succeeded: 0, skipped: skipped, failed: 0, valueIndices: [], outputs: outputs, written: written };
      }

      var body = {
        name: String(options.jobName || ("Excel " + mode + " (" + seedRows.length + " rows)")),
        kind: mode,
        rows: seedRows,
        concurrency: concurrency,
      };
      if (options.maxCostCredits !== undefined && options.maxCostCredits !== null && options.maxCostCredits !== "") {
        if (typeof options.maxCostCredits === "boolean") throw new Error("maxCostCredits must be a positive number.");
        var cap = Number(options.maxCostCredits);
        if (!Number.isFinite(cap) || cap <= 0) throw new Error("maxCostCredits must be a positive number.");
        body.max_cost_credits = cap;
      }

      if (mode === "extract") {
        var storedProxy = await storage.getItem(STORAGE_KEY_PROXY);
        var fmt = validateHeaderValue(String(options.format || "markdown").trim().toLowerCase(), "format");
        body.extract = {
          output_mode: fmt,
          render_mode: validateHeaderValue(String(options.renderMode || "auto").trim().toLowerCase(), "renderMode"),
          proxy: toWebsetProxyConfig(storedProxy || DEFAULT_PROXY_CONFIG),
        };
      } else {
        var norm = normalizeRoute(options.route);
        var slash = norm.indexOf("/");
        var paramName = String(options.paramName || "q").trim();
        if (!paramName) throw new Error("paramName is required for route enrichment.");
        body.target = { vendor: norm.slice(0, slash), path: "/" + norm.slice(slash + 1), method: "GET" };
        body.mapping = [{ column: "input", target: "query", name: paramName }];
      }

      var created = await createWebset(body);
      var websetId = validateBridgeId(created.webset_id || (created.webset && created.webset.webset_id), "webset_id");
      var pollLimit = parseInt(options.maxPollAttempts, 10);
      if (isNaN(pollLimit) || pollLimit < 1) pollLimit = 24;
      var pollDelay = parseInt(options.pollDelayMs, 10);
      if (isNaN(pollDelay) || pollDelay < 0) pollDelay = 1500;

      var detail = created.webset || created;
      var status = String(detail.status || "queued");
      for (var a = 0; a < pollLimit; a++) {
        if (status === "done" || status === "completed" || status === "failed" || status === "cancelled" || status === "paused") break;
        if (pollDelay > 0) await sleepMs(pollDelay);
        var polled = await getWebsetStatus(websetId);
        detail = polled.webset || polled;
        status = String(detail.status || status);
      }

      return fetchWebsetCompletedRows({
        websetId: websetId,
        mode: mode,
        fieldPath: options.fieldPath,
        rowCount: values.length,
        valueIndices: valueIndices,
        existingOutputs: existingOutputs,
        initialSkipped: skipped,
        status: status,
        detail: detail,
        maxPages: options.maxPages,
      });
    }

    // -- Monitors (/v1/monitors) --------------------------------------------

    async function listMonitors(monitorId) {
      if (monitorId) {
        return fetchV1Json("GET", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId"), null, null);
      }
      return fetchV1Json("GET", "/v1/monitors", null, null);
    }

    async function createMonitor(payload) {
      if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
        throw new Error("Monitor payload must be an object.");
      }
      return fetchV1Json("POST", "/v1/monitors", payload, null);
    }

    async function updateMonitor(monitorId, payload) {
      if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
        throw new Error("Monitor payload must be an object.");
      }
      return fetchV1Json("PUT", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId"), payload, null);
    }

    async function setMonitorActive(monitorId, active) {
      var id = validateBridgeId(monitorId, "monitorId");
      var current = await listMonitors(id);
      var mon = (current && current.monitor) || current || {};
      var payload = {};
      var keys = Object.keys(mon);
      for (var i = 0; i < keys.length; i++) {
        var k = keys[i];
        if (k === "monitor_id" || k === "state" || k === "created_at" || k === "updated_at") {
          continue;
        }
        if (k === "webhook" && mon.webhook && typeof mon.webhook === "object") {
          var wh = {};
          if (mon.webhook.url) wh.url = mon.webhook.url;
          payload.webhook = wh;
        } else {
          payload[k] = mon[k];
        }
      }
      payload.active = Boolean(active);
      return updateMonitor(id, payload);
    }

    async function deleteMonitor(monitorId) {
      return fetchV1Json("DELETE", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId"), null, null);
    }

    async function runMonitor(monitorId) {
      return fetchV1Json("POST", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId") + "/run", {}, null);
    }

    async function getMonitorDeliveries(monitorId) {
      return fetchV1Json("GET", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId") + "/deliveries", null, null);
    }

    // -- Client Apps & MCP helpers ------------------------------------------

    async function listClientApps(options) {
      options = options || {};
      var args = {};
      if (options.appId || options.app_id) args.app_id = validateAppId(options.appId || options.app_id);
      if (options.cursor) args.cursor = String(options.cursor).trim();
      return callMcpTool("apiclay_client_apps_list", args, null);
    }

    async function clientApps(appId) {
      var cleanId = appId ? validateAppId(appId) : "";
      var data = await listClientApps(cleanId ? { appId: cleanId } : {});
      if (cleanId && data.app) {
        var a = data.app;
        var today = data.today || {};
        return [
          ["App ID", "Name", "Platform", "Paused", "Routes", "Web Origins", "Today Calls", "Today Errors", "Credits Left"],
          [
            String(a.app_id || cleanId),
            String(a.name || ""),
            String(a.platform || ""),
            Boolean(a.paused),
            Array.isArray(a.routes) ? a.routes.length : 0,
            Array.isArray(a.web_origins) ? a.web_origins.join(", ") : "",
            today.calls !== undefined ? today.calls : 0,
            today.errors !== undefined ? today.errors : 0,
            data.credits_left !== undefined ? data.credits_left : "",
          ],
        ];
      }
      var rows = [["App ID", "Name", "Platform", "Paused", "Web Origins", "Local Cap/hr", "Spend Alert/day"]];
      var apps = Array.isArray(data.apps) ? data.apps : [];
      for (var i = 0; i < apps.length; i++) {
        var item = apps[i] || {};
        rows.push([
          String(item.app_id || ""),
          String(item.name || ""),
          String(item.platform || ""),
          Boolean(item.paused),
          Array.isArray(item.web_origins) ? item.web_origins.join(", ") : "",
          item.local_calls_per_hour !== undefined ? item.local_calls_per_hour : "",
          item.spend_alert_credits_per_day !== undefined ? item.spend_alert_credits_per_day : "",
        ]);
      }
      return rows;
    }

    async function createClientApp(options) {
      options = options || {};
      var name = String(options.name || "").trim();
      if (!name) throw new Error("Client App name is required.");
      var platform = String(options.platform || "web").trim().toLowerCase();
      if (!platform) throw new Error("platform is required.");
      var routes = validateClientAppRoutes(options.routes);
      var reqId = validateHeaderValue(
        options.requestId || options.request_id || ("xl_" + String(clockMs()) + "_" + Math.floor(Math.random() * 100000)),
        "request_id"
      );
      var args = { request_id: reqId, name: name, platform: platform, routes: routes };
      var origins = options.webOrigins || options.web_origins;
      if (origins && origins.length > 0) {
        args.web_origins = validateWebOrigins(origins);
      }
      return callMcpTool("apiclay_client_app_create", args, null);
    }

    async function addClientAppRoutes(options) {
      options = options || {};
      var args = { app_id: validateAppId(options.appId || options.app_id) };
      if (options.routes && options.routes.length > 0) args.routes = validateClientAppRoutes(options.routes);
      var origins = options.webOrigins || options.web_origins;
      if (origins && origins.length > 0) args.web_origins = validateWebOrigins(origins);
      if (!args.routes && !args.web_origins) throw new Error("Provide routes or web_origins to add.");
      return callMcpTool("apiclay_client_app_add", args, null);
    }

    async function updateClientApp(options) {
      options = options || {};
      var args = { app_id: validateAppId(options.appId || options.app_id) };
      if (typeof options.paused === "boolean") args.paused = options.paused;
      var remRoutes = options.removeRoutes || options.remove_routes;
      if (remRoutes && remRoutes.length > 0) args.remove_routes = validateClientAppRoutes(remRoutes);
      var remOrigins = options.removeWebOrigins || options.remove_web_origins;
      if (remOrigins && remOrigins.length > 0) args.remove_web_origins = validateWebOrigins(remOrigins);
      var localLim = options.localCallsPerHour !== undefined ? options.localCallsPerHour : options.local_calls_per_hour;
      if (localLim !== undefined && localLim !== null && localLim !== "") {
        if (typeof localLim === "boolean") {
          throw new Error("local_calls_per_hour must be a non-negative integer.");
        }
        var parsedLim = Number(localLim);
        if (!Number.isInteger(parsedLim) || parsedLim < 0) {
          throw new Error("local_calls_per_hour must be a non-negative integer.");
        }
        args.local_calls_per_hour = parsedLim;
      }
      var alert = options.spendAlertCreditsPerDay !== undefined ? options.spendAlertCreditsPerDay : options.spend_alert_credits_per_day;
      if (alert !== undefined && alert !== null && alert !== "") {
        if (typeof alert === "boolean") {
          throw new Error("spend_alert_credits_per_day must be a non-negative number.");
        }
        var parsedAlert = Number(alert);
        if (!Number.isFinite(parsedAlert) || parsedAlert < 0) throw new Error("spend_alert_credits_per_day must be a non-negative number.");
        args.spend_alert_credits_per_day = parsedAlert;
      }
      if (Object.keys(args).length <= 1) throw new Error("Provide at least one field to update.");
      return callMcpTool("apiclay_client_app_update", args, null);
    }

    async function callApiViaMcp(options) {
      options = options || {};
      var vendor = validateVendor(options.vendor);
      var routePath = String(options.path || "").trim();
      if (!routePath) throw new Error("path is required.");
      normalizeRoute(vendor + "/" + routePath.replace(/^\/+/, ""));
      var method = validateHttpMethod(options.method, "GET");
      var args = { vendor: vendor, path: routePath, method: method };
      if (options.query !== undefined && options.query !== null) {
        if (typeof options.query !== "object" || Array.isArray(options.query)) {
          throw new Error("query must be a plain object.");
        }
        var cleanQuery = {};
        var qKeys = Object.keys(options.query);
        for (var i = 0; i < qKeys.length; i++) {
          var qv = options.query[qKeys[i]];
          if (qv !== undefined && qv !== null) cleanQuery[qKeys[i]] = String(qv);
        }
        args.query = cleanQuery;
      }
      if (options.body !== undefined && options.body !== null) {
        if (method === "GET" || method === "HEAD") {
          throw new Error("Cannot send a request body with " + method + ". Use query parameters or choose POST/PUT/PATCH.");
        }
        if (typeof options.body !== "object" || Array.isArray(options.body)) {
          throw new Error("body must be a JSON object.");
        }
        args.body = options.body;
      }
      if (options.headers !== undefined && options.headers !== null) {
        if (typeof options.headers !== "object" || Array.isArray(options.headers)) {
          throw new Error("headers must be a plain object.");
        }
        var cleanHeaders = {};
        var hKeys = Object.keys(options.headers);
        for (var j = 0; j < hKeys.length; j++) {
          var hk = String(hKeys[j]).trim();
          var lower = hk.toLowerCase();
          if (lower === "authorization" || lower === "token" || lower === "cookie" || lower === "host") {
            throw new Error("Header '" + hk + "' cannot be forwarded via apiclay_call_api.");
          }
          var hv = options.headers[hKeys[j]];
          if (hv !== undefined && hv !== null) {
            var hvStr = String(hv);
            if (/[\r\n\x00]/.test(hk + hvStr)) throw new Error("Invalid header characters.");
            cleanHeaders[hk] = hvStr;
          }
        }
        args.headers = cleanHeaders;
      }
      return callMcpTool("apiclay_call_api", args, null);
    }

    async function callAsClientApp(options) {
      options = options || {};
      var appId = validateAppId(options.appId || options.app_id);
      var vendor = validateClientAppVendor(options.vendor);
      var routePath = String(options.path || "").trim();
      if (!routePath) throw new Error("path is required.");
      normalizeRoute(vendor + "/" + routePath.replace(/^\/+/, ""));
      var method = validateHttpMethod(options.method, "GET");
      var args = { app_id: appId, vendor: vendor, path: routePath, method: method };
      if (options.query !== undefined && options.query !== null) {
        if (typeof options.query !== "object" || Array.isArray(options.query)) {
          throw new Error("query must be a plain object.");
        }
        var cleanQuery = {};
        var qKeys = Object.keys(options.query);
        for (var i = 0; i < qKeys.length; i++) {
          var qv = options.query[qKeys[i]];
          if (qv !== undefined && qv !== null) cleanQuery[qKeys[i]] = String(qv);
        }
        args.query = cleanQuery;
      }
      if (options.body !== undefined && options.body !== null) {
        if (method === "GET" || method === "HEAD") {
          throw new Error("Cannot send a request body with " + method + ". Use query parameters or choose POST/PUT/PATCH.");
        }
        if (typeof options.body !== "object" || Array.isArray(options.body)) {
          throw new Error("body must be a JSON object.");
        }
        args.body = options.body;
      }
      return callMcpTool("apiclay_client_app_call", args, null);
    }

    return {
      call: call,
      getAsyncRun: getAsyncRun,
      cancelAsyncRun: cancelAsyncRun,
      approveAsyncRun: approveAsyncRun,
      extract: extract,
      search: search,
      searchCatalog: searchCatalog,
      describe: describe,
      describeApi: describeApi,
      balance: balance,
      getAccountStatus: getAccountStatus,
      getPricingCatalog: getPricingCatalog,
      createWebset: createWebset,
      listWebsets: listWebsets,
      getWebsetStatus: getWebsetStatus,
      getWebsetRows: getWebsetRows,
      exportWebset: exportWebset,
      exportWebsetCsv: exportWebsetCsv,
      exportWebsetJsonl: exportWebsetJsonl,
      controlWebset: controlWebset,
      deleteWebset: deleteWebset,
      fetchWebsetCompletedRows: fetchWebsetCompletedRows,
      enrichValuesWithWebset: enrichValuesWithWebset,
      listMonitors: listMonitors,
      createMonitor: createMonitor,
      updateMonitor: updateMonitor,
      setMonitorActive: setMonitorActive,
      deleteMonitor: deleteMonitor,
      runMonitor: runMonitor,
      getMonitorDeliveries: getMonitorDeliveries,
      clientApps: clientApps,
      callApiViaMcp: callApiViaMcp,
      listClientApps: listClientApps,
      createClientApp: createClientApp,
      addClientAppRoutes: addClientAppRoutes,
      updateClientApp: updateClientApp,
      callAsClientApp: callAsClientApp,
      setApiKey: setApiKey,
      clearApiKey: clearApiKey,
      getApiKeyStatus: getApiKeyStatus,
      setProxyConfig: setProxyConfig,
      saveProxySettings: saveProxySettings,
      clearCache: clearCache,
      getCacheStats: getCacheStats,
    };
  }

  var defaultRuntime = createApiClayExcelRuntime();

  return {
    BASE_URL: BASE_URL,
    DEFAULT_PROXY_CONFIG: DEFAULT_PROXY_CONFIG,
    normalizeRoute: normalizeRoute,
    validateVendor: validateVendor,
    validateClientAppVendor: validateClientAppVendor,
    validateBridgeId: validateBridgeId,
    validateAppId: validateAppId,
    validateExtractUrl: validateExtractUrl,
    validateOwnProxyHost: validateOwnProxyHost,
    getProxySummary: getProxySummary,
    validateProxyConfig: validateProxyConfig,
    toWebsetProxyConfig: toWebsetProxyConfig,
    extractFieldPath: extractFieldPath,
    serializeQuery: serializeQuery,
    isTextContentType: isTextContentType,
    formatIsoTimestamp: formatIsoTimestamp,
    formatHttpError: formatHttpError,
    createApiClayExcelRuntime: createApiClayExcelRuntime,
    call: defaultRuntime.call,
    getAsyncRun: defaultRuntime.getAsyncRun,
    cancelAsyncRun: defaultRuntime.cancelAsyncRun,
    approveAsyncRun: defaultRuntime.approveAsyncRun,
    extract: defaultRuntime.extract,
    search: defaultRuntime.search,
    searchCatalog: defaultRuntime.searchCatalog,
    describe: defaultRuntime.describe,
    describeApi: defaultRuntime.describeApi,
    balance: defaultRuntime.balance,
    getAccountStatus: defaultRuntime.getAccountStatus,
    getPricingCatalog: defaultRuntime.getPricingCatalog,
    createWebset: defaultRuntime.createWebset,
    listWebsets: defaultRuntime.listWebsets,
    getWebsetStatus: defaultRuntime.getWebsetStatus,
    getWebsetRows: defaultRuntime.getWebsetRows,
    exportWebset: defaultRuntime.exportWebset,
    exportWebsetCsv: defaultRuntime.exportWebsetCsv,
    exportWebsetJsonl: defaultRuntime.exportWebsetJsonl,
    controlWebset: defaultRuntime.controlWebset,
    deleteWebset: defaultRuntime.deleteWebset,
    fetchWebsetCompletedRows: defaultRuntime.fetchWebsetCompletedRows,
    enrichValuesWithWebset: defaultRuntime.enrichValuesWithWebset,
    listMonitors: defaultRuntime.listMonitors,
    createMonitor: defaultRuntime.createMonitor,
    updateMonitor: defaultRuntime.updateMonitor,
    setMonitorActive: defaultRuntime.setMonitorActive,
    deleteMonitor: defaultRuntime.deleteMonitor,
    runMonitor: defaultRuntime.runMonitor,
    getMonitorDeliveries: defaultRuntime.getMonitorDeliveries,
    clientApps: defaultRuntime.clientApps,
    callApiViaMcp: defaultRuntime.callApiViaMcp,
    listClientApps: defaultRuntime.listClientApps,
    createClientApp: defaultRuntime.createClientApp,
    addClientAppRoutes: defaultRuntime.addClientAppRoutes,
    updateClientApp: defaultRuntime.updateClientApp,
    callAsClientApp: defaultRuntime.callAsClientApp,
    setApiKey: defaultRuntime.setApiKey,
    clearApiKey: defaultRuntime.clearApiKey,
    getApiKeyStatus: defaultRuntime.getApiKeyStatus,
    setProxyConfig: defaultRuntime.setProxyConfig,
    saveProxySettings: defaultRuntime.saveProxySettings,
    clearCache: defaultRuntime.clearCache,
    getCacheStats: defaultRuntime.getCacheStats,
  };
});

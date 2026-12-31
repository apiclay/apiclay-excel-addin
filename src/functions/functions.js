/* global CustomFunctions, OfficeRuntime */
/**
 * ApiClay for Excel: the custom functions and the client for the ApiClay API.
 *
 * Formulas:
 *   =APICLAY.CALL(route, [paramsJson], [fieldPath])
 *   =APICLAY.EXTRACT(url, [format], [renderMode])
 *   =APICLAY.SEARCH([query], [limit])               -> GET /v1/catalog/search (free)
 *   =APICLAY.DESCRIBE(vendor)                       -> GET /v1/catalog/<vendor> (free)
 *   =APICLAY.BALANCE()                              -> GET /v1/account/status (free)
 *   =APICLAY.CLIENTAPPS([appId])                    -> POST /v1/mcp (free)
 *
 * The task pane uses the same client for the catalog, account, Websets, monitors and Client Apps.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    var exported = factory();
    root.ApiClayExcel = exported;
    // Excel shows our text on the cell's error flag only when the error is a CustomFunctions.Error.
    var withExcelErrors = function (fn) {
      return async function () {
        try {
          return await fn.apply(null, arguments);
        } catch (err) {
          throw new CustomFunctions.Error(
            CustomFunctions.ErrorCode.invalidValue,
            String((err && err.message) || err)
          );
        }
      };
    };
    if (typeof CustomFunctions !== "undefined" && typeof CustomFunctions.associate === "function") {
      CustomFunctions.associate("CALL", withExcelErrors(exported.call));
      CustomFunctions.associate("EXTRACT", withExcelErrors(exported.extract));
      CustomFunctions.associate("SEARCH", withExcelErrors(exported.search));
      CustomFunctions.associate("DESCRIBE", withExcelErrors(exported.describe));
      CustomFunctions.associate("BALANCE", withExcelErrors(exported.balance));
      CustomFunctions.associate("CLIENTAPPS", withExcelErrors(exported.clientApps));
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
  var STORAGE_KEY_CACHE = "apiclay_excel_cache_v1";
  var MAX_STORED_CACHE_CHARS = 1000000;
  var MAX_EXCEL_CELL_CHARS = 32000;
  var WEBSET_ROWS_PAGE = 500;
  // A job keeps the first 64 KB of an answer. The rest of its JSON is missing, so no value can be read from it.
  var CUT_ANSWER = "This answer is over 64 KB, so the value was cut off. Use a formula for this row (GET routes only).";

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

  /**
   * ApiClay matches a route exactly as it is listed, so a part such as {id} stays in the address.
   * Its value is sent as an input with that name.
   */
  function routeAddress(route) {
    return route.replace(/[{}]/g, encodeURIComponent);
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
      var vendor = validateVendor(r.vendor);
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
      if (status === 429 && (ownCode === "RATE_LIMIT_REACHED" || ownCode === "POLICY_LIMIT_EXCEEDED")) {
        return "ApiClay rate limit reached (429): " + (detail || "retry shortly.");
      }
      if (status === 403 && ownCode && ownCode !== "SOURCE_UNAVAILABLE") {
        return "ApiClay refused request (403 " + ownCode + ")" + (detail ? ": " + detail : "");
      }
      if (ownCode && ownCode !== "SOURCE_UNAVAILABLE") {
        return "ApiClay HTTP " + status + " (" + ownCode + ")" + (detail ? ": " + detail : "");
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

  /**
   * Excel runs written text that begins with "=", "+", "-" or "@" as a formula. An apostrophe in front keeps it
   * plain text and is not shown in the cell. A negative number such as -5 stays a number.
   * It also turns codes such as 007, 12E4 or a 16-digit number into another number, so they are kept as text too.
   */
  function asPlainCellText(value) {
    if (typeof value !== "string") return value;
    if (/^(0\d+|\d{16,}|\d+e\d+)$/i.test(value)) return "'" + value;
    if (!/^[=+\-@]/.test(value)) return value;
    if (/^-(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(value)) return value;
    return "'" + value;
  }

  /** Finished rows as blocks of neighbouring cells, so no other cell has to be written. A row can hold several values. */
  function groupFinishedRows(outputs, written) {
    var blocks = [];
    var open = null;
    for (var i = 0; i < outputs.length; i++) {
      if (!written[i]) {
        open = null;
        continue;
      }
      if (!open) {
        open = { start: i, values: [] };
        blocks.push(open);
      }
      open.values.push([].concat(outputs[i]).map(asPlainCellText));
    }
    return blocks;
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

    // Answers that cost credits are also kept on this device, so reopening a workbook within the
    // cache time does not pay for them again.
    var cacheGeneration = 0;
    var runningCalls = new Map();
    var storedCacheLoad = null;
    var savingCache = false;
    var cacheChanged = false;

    function loadStoredCache() {
      if (!storedCacheLoad) {
        var generation = cacheGeneration;
        storedCacheLoad = Promise.resolve()
          .then(function () { return storage.getItem(STORAGE_KEY_CACHE); })
          .then(function (raw) {
            var list = raw ? JSON.parse(raw) : [];
            if (generation !== cacheGeneration || !Array.isArray(list)) return;
            for (var i = 0; i < list.length; i++) {
              var row = list[i];
              if (Array.isArray(row) && row[2] > clockMs() && row[2] <= clockMs() + cacheTtlMs && !cache.has(row[0])) {
                cache.set(row[0], { value: row[1], expiresAt: row[2], paid: true });
              }
            }
          })
          .catch(function () {
            // A damaged or unavailable store only means that the answers are fetched again.
          });
      }
      return storedCacheLoad;
    }

    function storedCacheText() {
      var rows = [];
      var size = 2;
      Array.from(cache.entries()).reverse().forEach(function (pair) {
        if (!pair[1].paid || pair[1].expiresAt <= clockMs()) return;
        var text = JSON.stringify([pair[0], pair[1].value, pair[1].expiresAt]);
        if (size + text.length + 1 > MAX_STORED_CACHE_CHARS) return;
        size += text.length + 1;
        rows.push(text);
      });
      return rows.length > 0 ? "[" + rows.reverse().join(",") + "]" : "";
    }

    async function saveStoredCache() {
      cacheChanged = true;
      if (savingCache) return;
      savingCache = true;
      try {
        while (cacheChanged) {
          cacheChanged = false;
          var text = storedCacheText();
          if (text) await storage.setItem(STORAGE_KEY_CACHE, text);
          else await storage.removeItem(STORAGE_KEY_CACHE);
        }
      } catch (_) {
        // The answers stay available in memory.
      } finally {
        savingCache = false;
      }
    }

    /** Cells that need the same answer at the same moment share one call. `makeCall` returns { value, keep }. */
    function sharePaidCall(key, makeCall) {
      var running = runningCalls.get(key);
      if (running) return running;
      var generation = cacheGeneration;
      running = (async function () {
        try {
          var result = await makeCall();
          if (result.keep && generation === cacheGeneration) {
            cacheSet(key, result.value);
            cache.get(key).paid = true;
            saveStoredCache();
          }
          return result;
        } finally {
          if (runningCalls.get(key) === running) runningCalls.delete(key);
        }
      })();
      runningCalls.set(key, running);
      return running;
    }

    function clearCache() {
      cacheGeneration++;
      cache.clear();
      runningCalls.clear();
      saveStoredCache();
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

    /** Sends one paid request. Returns { text }, or { notice } when the answer is a file and not text. */
    async function requestText(url, init) {
      init.headers.Authorization = "Bearer " + (await requireApiKey());
      var res = await fetchImpl(url, init);
      var contentType = getContentTypeHeader(res);
      if (!res.ok) {
        throw new Error(formatHttpError(res.status, await res.text(), true));
      }
      if (!isTextContentType(contentType)) {
        return { notice: await readBinaryNotice(res, contentType) };
      }
      return { text: await res.text() };
    }

    /** Calls a route. A GET answer is remembered for the cache time, a POST answer is not. */
    async function callRoute(route, inputs, method) {
      var url = BASE_URL + "/v1/api/" + routeAddress(normalizeRoute(route));
      var init = { method: "GET", headers: { Accept: "application/json, text/plain;q=0.9" } };
      if (method === "POST") {
        init.method = "POST";
        init.headers["Content-Type"] = "application/json";
        init.body = JSON.stringify(inputs || {});
        return ask();
      }
      var qs = serializeQuery(inputs);
      if (qs) url += "?" + qs;
      var cacheKey = "call:" + url;
      await loadStoredCache();
      var cached = cacheGet(cacheKey);
      return cached !== null ? { value: cached, saved: true } : sharePaidCall(cacheKey, ask);

      async function ask() {
        var got = await requestText(url, init);
        if (got.notice) return got;
        try {
          return { value: JSON.parse(got.text), keep: true };
        } catch (_) {
          return { value: got.text, keep: true };
        }
      }
    }

    async function call(route, paramsJson, fieldPath) {
      var got = await callRoute(route, paramsJson, "GET");
      return got.notice || formatScalar(extractFieldPath(got.value, fieldPath));
    }

    /** Reads a web page. `only` can hold a CSS selector and the fields to take from the page. */
    async function readPage(url, format, renderMode, only) {
      var endpoint = BASE_URL + "/v1/api/apiclay/extract?url=" + encodeURIComponent(validateExtractUrl(url));
      var proxy = validateProxyConfig(await storage.getItem(STORAGE_KEY_PROXY));
      var headers = {
        "X-ApiClay-Html": validateHeaderValue(String(format || "markdown").toLowerCase(), "format"),
        "X-ApiClay-Render": validateHeaderValue(String(renderMode || "auto").toLowerCase(), "renderMode"),
      };
      if (only && only.selector) headers["X-ApiClay-Html-Selector"] = validateHeaderValue(only.selector, "CSS selector");
      if (only && only.fields) headers["X-ApiClay-Extract"] = JSON.stringify(only.fields);
      var cacheKey = "extract:" + JSON.stringify(headers) + ":" + proxyCacheFingerprint(proxy) + ":" + endpoint;
      headers["X-Proxy-Config"] = proxy;
      await loadStoredCache();
      var cached = cacheGet(cacheKey);
      if (cached !== null) return { value: cached };
      return sharePaidCall(cacheKey, async function () {
        var got = await requestText(endpoint, { method: "GET", headers: headers });
        return got.notice ? got : { value: got.text, keep: true };
      });
    }

    async function extract(url, format, renderMode) {
      var got = await readPage(url, format, renderMode);
      return got.notice || truncateForExcel(got.value);
    }

    async function searchCatalog(query, limit) {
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

    async function getAccountStatus() {
      return fetchV1Json("GET", "/v1/account/status?tz=UTC", null, null);
    }

    async function balance() {
      var status = await getAccountStatus();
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
      // With a list of paths, each finished row is a list of values. Each path fills one column.
      var fieldPaths = Array.isArray(options.fieldPaths) ? options.fieldPaths : null;
      if (isNaN(rowCount) || rowCount < 0) rowCount = valueIndices.length;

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
        outputs.push("");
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

      function valueAt(result, path) {
        return formatScalar(mode === "route" ? extractFieldPath(result, path) : result);
      }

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

        while (pageCount < MAX_WEBSET_ROW_PAGES && (totalExpected === 0 || seenCount < totalExpected)) {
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
            var cut = mode === "route" && item.truncated && typeof item.result === "string" && (fieldPaths || [options.fieldPath]).some(Boolean);
            if (item.error || item.status === "failed" || cut) {
              failed++;
              var reason = "ERROR: " + String(item.error || (cut ? CUT_ANSWER : "Row failed"));
              outputs[origIdx] = fieldPaths ? fieldPaths.map(function (_path, n) { return n ? "" : reason; }) : reason;
              written[origIdx] = true;
            } else {
              succeeded++;
              outputs[origIdx] = fieldPaths ? fieldPaths.map(valueAt.bind(null, item.result)) : valueAt(item.result, options.fieldPath);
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

    /** How a job reads web pages, with the proxy that is saved in the task pane. */
    async function pageJobSettings(format, renderMode, selector) {
      var settings = {
        output_mode: validateHeaderValue(String(format || "markdown").toLowerCase(), "format"),
        render_mode: validateHeaderValue(String(renderMode || "auto").toLowerCase(), "renderMode"),
        proxy: toWebsetProxyConfig(await storage.getItem(STORAGE_KEY_PROXY)),
      };
      if (selector) settings.html_selector = validateHeaderValue(selector, "CSS selector");
      return settings;
    }

    async function enrichValuesWithWebset(options) {
      options = options || {};
      var values = Array.isArray(options.values) ? options.values : [];
      var mode = options.mode === "extract" ? "extract" : "route";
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

      var outputs = values.map(function () { return ""; });
      var written = values.map(function () { return false; });
      if (seedRows.length === 0) {
        return { websetId: "", status: "done", processed: 0, succeeded: 0, skipped: skipped, failed: 0, valueIndices: [], outputs: outputs, written: written };
      }

      var body = {
        name: "Excel " + mode + " (" + seedRows.length + " rows)",
        kind: mode,
        rows: seedRows,
        concurrency: 8,
      };
      if (options.maxCostCredits !== undefined && options.maxCostCredits !== null && options.maxCostCredits !== "") {
        if (typeof options.maxCostCredits === "boolean") throw new Error("maxCostCredits must be a positive number.");
        var cap = Number(options.maxCostCredits);
        if (!Number.isFinite(cap) || cap <= 0) throw new Error("maxCostCredits must be a positive number.");
        body.max_cost_credits = cap;
      }

      if (mode === "extract") {
        body.extract = await pageJobSettings(options.format, options.renderMode);
      } else {
        var norm = normalizeRoute(options.route);
        var slash = norm.indexOf("/");
        var paramName = String(options.paramName || "q").trim();
        if (!paramName) throw new Error("paramName is required for route enrichment.");
        body.target = { vendor: norm.slice(0, slash), path: "/" + routeAddress(norm.slice(slash + 1)), method: "GET" };
        body.mapping = [{ column: "input", target: "query", name: paramName }];
      }

      var created = await createWebset(body);
      var websetId = validateBridgeId(created.webset_id || (created.webset && created.webset.webset_id), "webset_id");
      // The rows of the sheet are remembered before the wait, in case the panel is closed.
      if (options.onCreated) await options.onCreated(websetId, valueIndices);
      var pollDelay = parseInt(options.pollDelayMs, 10);
      if (isNaN(pollDelay) || pollDelay < 0) pollDelay = 1500;

      var detail = created.webset || created;
      var status = String(detail.status || "queued");
      for (var a = 0; a < 24; a++) {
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
        initialSkipped: skipped,
        status: status,
        detail: detail,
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

    async function setClientAppPaused(appId, paused) {
      return callMcpTool("apiclay_client_app_update", { app_id: validateAppId(appId), paused: Boolean(paused) }, null);
    }

    return {
      call: call,
      callRoute: callRoute,
      readPage: readPage,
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
      exportWebsetCsv: exportWebsetCsv,
      exportWebsetJsonl: exportWebsetJsonl,
      controlWebset: controlWebset,
      deleteWebset: deleteWebset,
      fetchWebsetCompletedRows: fetchWebsetCompletedRows,
      pageJobSettings: pageJobSettings,
      enrichValuesWithWebset: enrichValuesWithWebset,
      listMonitors: listMonitors,
      createMonitor: createMonitor,
      setMonitorActive: setMonitorActive,
      deleteMonitor: deleteMonitor,
      runMonitor: runMonitor,
      getMonitorDeliveries: getMonitorDeliveries,
      clientApps: clientApps,
      listClientApps: listClientApps,
      createClientApp: createClientApp,
      setClientAppPaused: setClientAppPaused,
      setApiKey: setApiKey,
      clearApiKey: clearApiKey,
      getApiKeyStatus: getApiKeyStatus,
      saveProxySettings: saveProxySettings,
      clearCache: clearCache,
      getCacheStats: getCacheStats,
    };
  }

  return Object.assign({
    normalizeRoute: normalizeRoute,
    routeAddress: routeAddress,
    validateBridgeId: validateBridgeId,
    validateExtractUrl: validateExtractUrl,
    toWebsetProxyConfig: toWebsetProxyConfig,
    extractFieldPath: extractFieldPath,
    formatScalar: formatScalar,
    formatIsoTimestamp: formatIsoTimestamp,
    formatHttpError: formatHttpError,
    asPlainCellText: asPlainCellText,
    groupFinishedRows: groupFinishedRows,
    createApiClayExcelRuntime: createApiClayExcelRuntime,
  }, createApiClayExcelRuntime());
});

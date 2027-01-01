"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const excelApi = require("../src/functions/functions");

function makeMemoryStorage() {
  const store = new Map();
  return {
    getItem: async (k) => (store.has(k) ? store.get(k) : null),
    setItem: async (k, v) => { store.set(k, String(v)); },
    removeItem: async (k) => { store.delete(k); },
  };
}

function makeMockResponse(status, body, headers = {}) {
  const lower = Object.fromEntries(Object.entries(headers).map(([k, v]) => [k.toLowerCase(), v]));
  const rawStr = typeof body === "string" ? body : JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300,
    status,
    headers: {
      get: (name) => lower[String(name).toLowerCase()] || null,
    },
    arrayBuffer: async () => Buffer.from(rawStr).buffer,
    text: async () => rawStr,
  };
}

test("manifest.xml meets AppSource SharedRuntime/CustomFunctions rules and LICENSE + PRIVACY exist", () => {
  const xml = fs.readFileSync(path.join(__dirname, "..", "manifest.xml"), "utf8");
  assert.ok(xml.includes('xsi:type="TaskPaneApp"'));
  assert.ok(xml.includes("<ProviderName>ApiClay Team</ProviderName>"));
  assert.ok(xml.includes('<SupportUrl DefaultValue="https://apiclay.com/contact"/>'));
  assert.ok(xml.includes('Name="CustomFunctionsRuntime"'));
  assert.ok(xml.includes('Name="SharedRuntime"'));
  assert.ok(xml.includes("https://apiclay.com/static/excel-addin/v1/src/functions/functions.json"));
  assert.ok(fs.existsSync(path.join(__dirname, "..", "LICENSE")));
  assert.ok(fs.existsSync(path.join(__dirname, "..", "PRIVACY.md")));
});

test("functions.json declares all 6 custom functions matching functions.js", () => {
  const meta = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "src", "functions", "functions.json"), "utf8"));
  assert.deepEqual(
    meta.functions.map((f) => f.id),
    ["CALL", "EXTRACT", "SEARCH", "DESCRIBE", "BALANCE", "CLIENTAPPS"]
  );
  for (const fn of ["call", "extract", "search", "describe", "balance", "clientApps"]) {
    assert.equal(typeof excelApi[fn], "function");
  }
});

test("Formulas give Excel's own error with our text, and pass good answers through", async () => {
  const associated = {};
  class ExcelError extends Error {
    constructor(code, message) { super(message); this.code = code; }
  }
  const context = {
    CustomFunctions: {
      Error: ExcelError,
      ErrorCode: { invalidValue: "#VALUE!" },
      associate: (id, fn) => { associated[id] = fn; },
    },
    OfficeRuntime: { storage: makeMemoryStorage() },
    fetch: async () => makeMockResponse(200, { v: "ok" }, { "content-type": "application/json" }),
    TextEncoder, TextDecoder, URL, URLSearchParams, setTimeout, clearTimeout,
  };
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "src", "functions", "functions.js"), "utf8"), context);
  assert.deepEqual(Object.keys(associated), ["CALL", "EXTRACT", "SEARCH", "DESCRIBE", "BALANCE", "CLIENTAPPS"]);
  await assert.rejects(associated.CALL("acme/x"), (err) =>
    err instanceof ExcelError && err.code === "#VALUE!" && /API key not configured/.test(err.message));
  await context.ApiClayExcel.setApiKey("apiclay_test_key_9999");
  assert.equal(await associated.CALL("acme/x", "", "v"), "ok");
});

test("APICLAY.CALL sends Bearer auth, extracts fieldPath, caches responses, and respects TTL", async () => {
  let now = 100000;
  let calls = 0;
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    clockMs: () => now,
    cacheTtlMs: 60000,
    fetchImpl: async (url, init) => {
      calls++;
      assert.equal(url, "https://api.apiclay.com/v1/api/finance/quote?symbol=AAPL");
      assert.equal(init.headers.Authorization, "Bearer apiclay_excel_test_1234");
      return makeMockResponse(200, { quote: { price: 198.42 } });
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");
  assert.equal(await runtime.call("finance/quote", '{"symbol":"AAPL"}', "quote.price"), 198.42);
  assert.equal(await runtime.call("finance/quote", '{"symbol":"AAPL"}', "quote.price"), 198.42);
  assert.equal(calls, 1);

  now += 61000;
  assert.equal(await runtime.call("finance/quote", '{"symbol":"AAPL"}', "quote.price"), 198.42);
  assert.equal(calls, 2);
});

test("APICLAY.EXTRACT validates inputs and sends exact headers to /v1/api/apiclay/extract", async () => {
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    fetchImpl: async (url, init) => {
      assert.equal(url, "https://api.apiclay.com/v1/api/apiclay/extract?url=https%3A%2F%2Fexample.org%2Fpage");
      assert.equal(init.headers.Authorization, "Bearer apiclay_excel_test_1234");
      assert.equal(init.headers["X-ApiClay-Html"], "markdown");
      assert.equal(init.headers["X-ApiClay-Render"], "static");
      return makeMockResponse(200, "# Page Title");
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");
  assert.equal(await runtime.extract("https://example.org/page", "markdown", "static"), "# Page Title");
  await assert.rejects(() => runtime.extract("ftp://bad.example.com", "markdown"), /http:\/\/ or https:\/\//i);
});

test("APICLAY.SEARCH and APICLAY.DESCRIBE use REST /v1/catalog/* and read r.name", async () => {
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    fetchImpl: async (url, init) => {
      assert.equal(init.headers.Authorization, "Bearer apiclay_excel_test_1234");
      if (url.startsWith("https://api.apiclay.com/v1/catalog/search")) {
        assert.ok(url.includes("q=weather"));
        assert.ok(url.includes("limit=5"));
        return makeMockResponse(200, {
          results: [{ vendor: "weatherco", title: "Weather API", category: "Weather", datasource_type: "custom_http_api", pricing: { credits_per_call: 0.002 }, route_count: 3 }],
        });
      }
      assert.equal(url, "https://api.apiclay.com/v1/catalog/weatherco");
      return makeMockResponse(200, {
        vendor: "weatherco",
        datasource_type: "custom_http_api",
        pricing: { credits_per_call: 0.002 },
        routes: [{ method: "GET", path: "/forecast", kind: "custom_http_api", name: "Daily Forecast" }],
      });
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");
  const searchRows = await runtime.search("weather", 5);
  assert.deepEqual(searchRows, [
    ["Vendor", "Title", "Category", "Datasource", "Credits/Call", "Routes"],
    ["weatherco", "Weather API", "Weather", "custom_http_api", 0.002, 3],
  ]);

  const descRows = await runtime.describe("weatherco");
  assert.deepEqual(descRows, [
    ["Method", "Path", "Kind", "Name", "Credits/Call"],
    ["GET", "/forecast", "custom_http_api", "Daily Forecast", 0.002],
  ]);
});

test("Native /v1/websets bulk enrichment, /v1/account/status (=APICLAY.BALANCE), /v1/pricing/catalog, and /v1/monitors work", async () => {
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    sleepMs: async () => {},
    fetchImpl: async (url, init) => {
      if (url.startsWith("https://api.apiclay.com/v1/account/status")) {
        return makeMockResponse(200, { balance: 42.75, days: [{ date: "2026-12-01", debit: 3.5, refund: 0.4 }] });
      }
      if (url === "https://api.apiclay.com/v1/pricing/catalog") {
        return makeMockResponse(200, { available: true, browser_render_fee: 0.005, options: [{ type: "residential", country: "US", price_per_gb: 2.5 }] });
      }
      if (url === "https://api.apiclay.com/v1/websets" && init.method === "POST") {
        const body = JSON.parse(init.body);
        assert.equal(body.kind, "extract");
        assert.equal(body.extract.proxy.visibility, "apiclay");
        assert.equal(body.extract.proxy.type, "residential");
        return makeMockResponse(201, { webset_id: "ws999xyz", webset: { webset_id: "ws999xyz", status: "queued" } });
      }
      if (url === "https://api.apiclay.com/v1/websets/ws999xyz") {
        return makeMockResponse(200, { webset: { webset_id: "ws999xyz", status: "done", spent_credits: 0.004 } });
      }
      if (url.startsWith("https://api.apiclay.com/v1/websets/ws999xyz/rows")) {
        return makeMockResponse(200, {
          rows: [
            { index: 0, status: "ok", result: "# Example 1" },
            { index: 1, status: "failed", error: "Timeout" },
          ],
        });
      }
      if (url === "https://api.apiclay.com/v1/websets/ws999xyz/cancel") {
        return makeMockResponse(200, { status: "cancelled" });
      }
      if (url === "https://api.apiclay.com/v1/websets/ws999xyz/export.csv") {
        return makeMockResponse(200, { url: "https://spaces.example.com/ws999xyz.csv" });
      }
      if (url === "https://api.apiclay.com/v1/monitors" && init.method === "GET") {
        return makeMockResponse(200, { monitors: [{ monitor_id: "mon77", name: "Pricing Watch", active: true }] });
      }
      if (url === "https://api.apiclay.com/v1/monitors/mon77/run" && init.method === "POST") {
        return makeMockResponse(200, { ok: true });
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");
  assert.equal(await runtime.balance(), 42.75);
  assert.equal((await runtime.getPricingCatalog()).browser_render_fee, 0.005);

  const summary = await runtime.enrichValuesWithWebset({
    values: ["https://example.com", "", "https://apiclay.com"],
    mode: "extract",
    format: "markdown",
    pollDelayMs: 0,
  });
  assert.equal(summary.websetId, "ws999xyz");
  assert.equal(summary.succeeded, 1);
  assert.equal(summary.failed, 1);
  assert.equal(summary.skipped, 1);
  assert.deepEqual(summary.outputs, ["# Example 1", "", "ERROR: Timeout"]);
  assert.equal((await runtime.controlWebset("ws999xyz", "cancel")).status, "cancelled");
  assert.equal((await runtime.exportWebsetCsv("ws999xyz")).url, "https://spaces.example.com/ws999xyz.csv");

  assert.equal((await runtime.listMonitors()).monitors.length, 1);
  assert.equal((await runtime.runMonitor("mon77")).ok, true);
});

test("Client Apps MCP helpers and APICLAY.CLIENTAPPS list vs detail match schemas", async () => {
  const seen = [];
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    fetchImpl: async (url, init) => {
      assert.equal(url, "https://api.apiclay.com/v1/mcp");
      assert.equal(init.headers["MCP-Protocol-Version"], "2025-06-18");
      const req = JSON.parse(init.body);
      seen.push(req.params.name);
      if (req.params.name === "apiclay_client_apps_list") {
        if (req.params.arguments.app_id) {
          return makeMockResponse(200, {
            jsonrpc: "2.0",
            id: 1,
            result: {
              structuredContent: {
                app: { app_id: "app_xl01", name: "Excel App", platform: "web", paused: false, routes: [{ vendor: "foodrecipe", method: "GET", path: "/search" }], web_origins: ["https://app.example.com"] },
                today: { calls: 4, errors: 0 },
                credits_left: 9.0,
              },
            },
          });
        }
        return makeMockResponse(200, {
          jsonrpc: "2.0",
          id: 1,
          result: {
            structuredContent: {
              apps: [{ app_id: "app_xl01", name: "Excel App", platform: "web", paused: false, web_origins: ["https://app.example.com"], local_calls_per_hour: 300, spend_alert_credits_per_day: 1 }],
            },
          },
        });
      }
      if (req.params.name === "apiclay_client_app_create") {
        return makeMockResponse(200, { jsonrpc: "2.0", id: 1, result: { structuredContent: { app_id: "app_xl_new" } } });
      }
      if (req.params.name === "apiclay_client_app_update") {
        return makeMockResponse(200, { jsonrpc: "2.0", id: 1, result: { structuredContent: { app: { app_id: "app_xl01", paused: true } } } });
      }
      throw new Error("Unexpected MCP tool: " + req.params.name);
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");
  const listRows = await runtime.clientApps();
  assert.deepEqual(listRows[0], ["App ID", "Name", "Platform", "Paused", "Web Origins", "Local Cap/hr", "Spend Alert/day"]);

  const detailRows = await runtime.clientApps("app_xl01");
  assert.equal(detailRows[0][4], "Routes");
  assert.equal(detailRows[1][4], 1);

  assert.equal((await runtime.createClientApp({ requestId: "xl_req_0001", name: "Excel App", routes: [{ vendor: "foodrecipe", method: "GET", path: "/search" }], webOrigins: ["https://app.example.com"] })).app_id, "app_xl_new");
  await runtime.setClientAppPaused("app_xl01", true);

  await assert.rejects(() => runtime.listClientApps({ appId: "apiclay_secret_must_not_pass" }), /secret apiclay_\* API key/i);
  assert.deepEqual(seen, [
    "apiclay_client_apps_list",
    "apiclay_client_apps_list",
    "apiclay_client_app_create",
    "apiclay_client_app_update",
  ]);
});

test("Forward-compatibility: future server enums/caps pass through to fetch and server 400/403 errors propagate", async () => {
  const seen = [];
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    fetchImpl: async (url, init) => {
      seen.push({ method: init.method, url, headers: init.headers, body: init.body ? JSON.parse(init.body) : null });
      if (url.endsWith("/v1/websets/wsFuture/retry_all")) {
        return makeMockResponse(403, { error: "Action retry_all not enabled on plan" });
      }
      if (url.startsWith("https://api.apiclay.com/v1/catalog/search")) {
        return makeMockResponse(200, { results: [] });
      }
      if (url.startsWith("https://api.apiclay.com/v1/api/apiclay/extract")) {
        return makeMockResponse(200, "ok");
      }
      if (url === "https://api.apiclay.com/v1/mcp") {
        return makeMockResponse(200, { jsonrpc: "2.0", id: 1, result: { structuredContent: { ok: true } } });
      }
      return makeMockResponse(200, { ok: true });
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");
  await runtime.saveProxySettings({ mode: "apiclay", poolType: "satellite", country: "DE", capBytes: 4000000 });
  assert.deepEqual(excelApi.toWebsetProxyConfig('{"apiclay":"satellite","country":"DE","cap_bytes":4000000}'), {
    visibility: "apiclay",
    type: "satellite",
    country: "DE",
    cap_bytes: 4000000,
  });

  assert.equal(await runtime.extract("https://example.org/doc", "pdf_tables", "hybrid"), "ok");
  assert.equal(seen[0].headers["X-ApiClay-Html"], "pdf_tables");
  assert.equal(seen[0].headers["X-ApiClay-Render"], "hybrid");
  assert.deepEqual(JSON.parse(seen[0].headers["X-Proxy-Config"]), { apiclay: "satellite", country: "DE", cap_bytes: 4000000 });

  await runtime.searchCatalog("analytics", 100);
  assert.ok(seen[1].url.includes("limit=100"));

  await runtime.createClientApp({
    name: "Future App",
    platform: "desktop",
    routes: [{ vendor: "acme.analytics", method: "GET", path: "/metrics" }],
  });
  assert.equal(seen[2].body.params.arguments.platform, "desktop");
  assert.equal(seen[2].body.params.arguments.routes[0].vendor, "acme.analytics");

  await assert.rejects(() => runtime.controlWebset("wsFuture", "retry_all"), /Action retry_all not enabled/i);
  await assert.rejects(() => runtime.extract("https://example.org", "markdown\r\nX-Bad: 1"), /control characters/i);
});

test("Error handling rejects missing API key, traversal/reserved routes, 402 credits, and prototype paths", async () => {
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    fetchImpl: async () => makeMockResponse(402, { code: "INSUFFICIENT_BALANCE", error: "INSUFFICIENT_BALANCE", message: "Out of credits" }),
  });

  await assert.rejects(() => runtime.call("vendor/route"), /API key not configured/i);
  await runtime.setApiKey("apiclay_excel_test_1234");
  await assert.rejects(() => runtime.call("vendor/../secret"), /traversal|\.\./i);
  await assert.rejects(() => runtime.call("vendor/__internal"), /reserved/i);
  await assert.rejects(() => runtime.call("vendor/route"), /ApiClay credits exhausted \(402\)/);
  assert.throws(() => excelApi.extractFieldPath({}, "constructor.prototype"), /Disallowed fieldPath/i);
});

test("Upstream 401/402 disambiguation, binary responses, skipped Webset rows, own-proxy safety, and Monitor pause/resume", async () => {
  let putBody = null;
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    sleepMs: async () => {},
    fetchImpl: async (url, init) => {
      if (url.includes("/v1/api/vendor/upstream401")) {
        return makeMockResponse(401, { error: "Upstream key rejected" });
      }
      if (url.includes("/v1/api/vendor/upstream402")) {
        return makeMockResponse(402, { message: "Upstream billing plan required" });
      }
      if (url.includes("/v1/api/vendor/apiclay403")) {
        return makeMockResponse(403, { error: "AUTH_FAILED", code: "AUTH_FAILED", message: "Authentication failed" });
      }
      if (url.includes("/v1/api/vendor/pdf")) {
        return makeMockResponse(200, "%PDF-1.7", { "Content-Type": "application/pdf" });
      }
      if (url.startsWith("https://api.apiclay.com/v1/account/status")) {
        return makeMockResponse(200, { balance: 15, timezone: "UTC" });
      }
      if (url === "https://api.apiclay.com/v1/monitors/mon77" && init.method === "GET") {
        return makeMockResponse(200, {
          monitor: {
            monitor_id: "mon77",
            name: "Pricing Watch",
            target: { vendor: "shop", path: "/price", method: "GET" },
            schedule: { interval_seconds: 3600 },
            diff: { mode: "sha256" },
            webhook: { url: "https://hooks.example.com/m", secret_set: true },
            active: true,
            state: { last_run_at: 1735300000 },
            created_at: 1735200000,
            updated_at: 1735250000,
          },
        });
      }
      if (url === "https://api.apiclay.com/v1/monitors/mon77" && init.method === "PUT") {
        putBody = JSON.parse(init.body);
        return makeMockResponse(200, { monitor_id: "mon77", monitor: { monitor_id: "mon77", active: putBody.active } });
      }
      if (url === "https://api.apiclay.com/v1/websets" && init.method === "POST") {
        return makeMockResponse(201, { webset_id: "wsSkipXl", webset: { webset_id: "wsSkipXl", status: "done" } });
      }
      if (url.startsWith("https://api.apiclay.com/v1/websets/wsSkipXl/rows")) {
        return makeMockResponse(200, {
          rows: [
            { index: 0, status: "ok", result: "Result 1" },
            { index: 1, status: "skipped", result: null, error: "" },
          ],
        });
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");
  await assert.rejects(() => runtime.call("vendor/upstream401"), /upstream API, not your ApiClay account/i);
  await assert.rejects(() => runtime.call("vendor/upstream402"), /upstream API, not your ApiClay account/i);
  await assert.rejects(() => runtime.call("vendor/apiclay403"), /ApiClay auth error/i);

  const binText = await runtime.call("vendor/pdf");
  assert.match(binText, /Binary response \(application\/pdf/i);

  await runtime.setMonitorActive("mon77", false);
  assert.equal(putBody.active, false);
  assert.equal(putBody.monitor_id, undefined);
  assert.equal(putBody.state, undefined);
  assert.equal(putBody.created_at, undefined);
  assert.equal(putBody.updated_at, undefined);
  assert.equal(putBody.webhook.secret_set, undefined);

  const skipSummary = await runtime.enrichValuesWithWebset({ values: ["a", "b"], mode: "route", route: "shop/item", paramName: "q", pollDelayMs: 0 });
  assert.equal(skipSummary.status, "done");
  assert.equal(skipSummary.succeeded, 1);
  assert.equal(skipSummary.skipped, 1);
  assert.deepEqual(skipSummary.outputs, ["Result 1", ""]);

  await assert.rejects(() => runtime.saveProxySettings({ mode: "own", hostname: "http://proxy.example.com:8080" }), /omit http:\/\//i);
  await runtime.saveProxySettings({ mode: "own", hostname: "proxy1.example.com:8080", username: "u1", password: "pw_secret_xl" });
  const st = await runtime.getApiKeyStatus();
  assert.ok(!JSON.stringify(st).includes("pw_secret_xl"));
  assert.equal(st.proxySummary.passwordSet, true);
  await runtime.saveProxySettings({ mode: "own", hostname: "proxy2.example.com:8080", username: "u1", password: "" });
  assert.equal((await runtime.getApiKeyStatus()).proxySummary.passwordSet, false);
});

test("Red-team fixes: WAF 403, proxy-scoped extract cache & invalidation, non-destructive writeback, cycle guard, status=done, and delete/export.jsonl/resume cap", async () => {
  // WAF 403 must not blame API key
  assert.match(excelApi.formatHttpError(403, "<html>WAF blocked</html>", false), /^ApiClay HTTP 403:/);
  assert.doesNotMatch(excelApi.formatHttpError(403, "<html>WAF blocked</html>", false), /auth error/i);
  assert.match(
    excelApi.formatHttpError(403, JSON.stringify({ code: "AUTH_FAILED", error: "AUTH_FAILED", message: "revoked" }), false),
    /ApiClay auth error/i
  );

  // Own-proxy Webset Extract requires non-empty username and password
  assert.throws(
    () => excelApi.toWebsetProxyConfig('{"hostname":"proxy.example.com:8080","username":"","password":""}'),
    /non-empty proxy username and password/i
  );

  // Extract cache respects proxy changes and saveProxySettings clears cache
  let extractHits = 0;
  let lastResumeBody = null;
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    sleepMs: async () => {},
    fetchImpl: async (url, init) => {
      if (url.includes("/v1/api/apiclay/extract")) {
        extractHits++;
        return makeMockResponse(200, "extract #" + extractHits + " via " + init.headers["X-Proxy-Config"]);
      }
      if (url === "https://api.apiclay.com/v1/websets" && init.method === "POST") {
        return makeMockResponse(201, { webset_id: "wsPreserve", webset: { webset_id: "wsPreserve", status: "done" } });
      }
      if (url.startsWith("https://api.apiclay.com/v1/websets/wsPreserve/rows")) {
        return makeMockResponse(200, {
          rows: [
            { index: 0, status: "ok", result: "Updated 0" },
            { index: 1, status: "skipped", result: null },
          ],
          next_offset: 0,
        });
      }
      if (url === "https://api.apiclay.com/v1/websets/wsPreserve/resume") {
        lastResumeBody = JSON.parse(init.body);
        return makeMockResponse(200, { webset: { webset_id: "wsPreserve", status: "queued" } });
      }
      if (url === "https://api.apiclay.com/v1/websets/wsPreserve/export.jsonl") {
        return makeMockResponse(200, { url: "https://cdn.apiclay.com/ws.jsonl", format: "jsonl" });
      }
      if (url === "https://api.apiclay.com/v1/websets/wsPreserve" && init.method === "DELETE") {
        return makeMockResponse(200, { deleted: true });
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");
  const firstExtract = await runtime.extract("https://example.org", "markdown", "auto");
  const cachedExtract = await runtime.extract("https://example.org", "markdown", "auto");
  assert.equal(firstExtract, cachedExtract);
  assert.equal(extractHits, 1);

  await runtime.saveProxySettings({ mode: "apiclay", poolType: "residential", country: "DE", capBytes: 2000000 });
  const deExtract = await runtime.extract("https://example.org", "markdown", "auto");
  assert.equal(extractHits, 2);
  assert.ok(deExtract.includes('"country":"DE"'));

  // Empty inputs create no job and write nothing
  const emptyRes = await runtime.enrichValuesWithWebset({
    values: ["", "  "],
    mode: "route",
    route: "acme/lookup",
    paramName: "q",
  });
  assert.equal(emptyRes.status, "done");
  assert.equal(emptyRes.websetId, "");
  assert.deepEqual(emptyRes.written, [false, false]);

  // Blank and skipped rows are not written + stops on repeating next_offset
  const partial = await runtime.enrichValuesWithWebset({
    values: ["row0", "", "row2"],
    mode: "route",
    route: "acme/lookup",
    paramName: "q",
    pollDelayMs: 0,
  });
  assert.equal(partial.outputs[0], "Updated 0");
  assert.deepEqual(partial.written, [true, false, false]);

  // Resume with max_cost_credits, export.jsonl and deleteWebset
  await runtime.controlWebset("wsPreserve", "resume", { maxCostCredits: 3.5 });
  assert.deepEqual(lastResumeBody, { max_cost_credits: 3.5 });

  const expJsonl = await runtime.exportWebsetJsonl("wsPreserve");
  assert.equal(expJsonl.format, "jsonl");

  const delRes = await runtime.deleteWebset("wsPreserve");
  assert.equal(delRes.deleted, true);

});

test("Round-2 fixes: binary notice cancels body without arrayBuffer, running/pasted Webset counts skip /rows, and bounded formatIsoTimestamp", async () => {
  let canceled = false;
  let rowsCalls = 0;

  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    sleepMs: async () => {},
    fetchImpl: async (url) => {
      if (url.includes("/v1/api/vendor/bigpdf")) {
        return {
          ok: true,
          status: 200,
          headers: new Map([
            ["content-type", "application/pdf"],
            ["content-length", "104857600"],
          ]),
          body: {
            async cancel() {
              canceled = true;
            },
          },
          async arrayBuffer() {
            throw new Error("arrayBuffer must not be called for binary notice");
          },
          async text() {
            throw new Error("text must not be called for binary notice");
          },
        };
      }
      if (url === "https://api.apiclay.com/v1/websets/wsPasted1") {
        return makeMockResponse(200, {
          webset: {
            webset_id: "wsPasted1",
            status: "done",
            spent_credits: 0.42,
            counts: { total: 100, done: 100, ok: 95, failed: 3, skipped: 2 },
          },
        });
      }
      if (url === "https://api.apiclay.com/v1/websets/wsRunning1") {
        return makeMockResponse(200, {
          webset: {
            webset_id: "wsRunning1",
            status: "running",
            spent_credits: 0.12,
            counts: { total: 50, done: 20, ok: 18, failed: 1, skipped: 1 },
          },
        });
      }
      if (url.includes("/rows")) {
        rowsCalls++;
        return makeMockResponse(200, { rows: [] });
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");

  // Binary notice reads Content-Length & cancels stream without buffering arrayBuffer()
  const pdfNotice = await runtime.call("vendor/bigpdf", "{}");
  assert.equal(canceled, true);
  assert.match(pdfNotice, /Binary response \(application\/pdf, 104857600 bytes\)/);

  // Pasted/reloaded Webset (rowCount=0, valueIndices=[]) skips /rows and returns detail.counts
  const pastedSummary = await runtime.fetchWebsetCompletedRows({
    websetId: "wsPasted1",
    rowCount: 0,
    valueIndices: [],
  });
  assert.equal(rowsCalls, 0);
  assert.equal(pastedSummary.processed, 100);
  assert.equal(pastedSummary.succeeded, 95);
  assert.equal(pastedSummary.failed, 3);
  assert.equal(pastedSummary.skipped, 2);
  assert.deepEqual(pastedSummary.outputs, []);

  // Running Webset reports live progress from detail.counts instead of all zeros
  const runningSummary = await runtime.fetchWebsetCompletedRows({
    websetId: "wsRunning1",
    rowCount: 50,
    valueIndices: [0, 1],
  });
  assert.equal(rowsCalls, 0);
  assert.equal(runningSummary.status, "running");
  assert.equal(runningSummary.processed, 20);
  assert.equal(runningSummary.succeeded, 18);
  assert.equal(runningSummary.failed, 1);
  assert.equal(runningSummary.skipped, 1);

  // Bounded formatIsoTimestamp
  assert.equal(excelApi.formatIsoTimestamp(1e20), "");
  assert.equal(excelApi.formatIsoTimestamp(Infinity), "");
  assert.equal(excelApi.formatIsoTimestamp(1735300000), "2024-12-27T11:46:40.000Z");
});

test("Error-contract fixes (#311/#317): /extract SOURCE_UNAVAILABLE is upstream, 429 POLICY_LIMIT_EXCEEDED is ApiClay rate limit (not 405/413), and 403 ROUTE_NOT_ALLOWED/DOMAIN_NOT_ALLOWED attribute to ApiClay", async () => {
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    sleepMs: async () => {},
    fetchImpl: async (url) => {
      if (url.includes("tag%3D401")) return makeMockResponse(401, { error: "SOURCE_UNAVAILABLE", code: "SOURCE_UNAVAILABLE", message: "Upstream answered HTTP 401" });
      if (url.includes("tag%3D402")) return makeMockResponse(402, { error: "SOURCE_UNAVAILABLE", code: "SOURCE_UNAVAILABLE", message: "Upstream answered HTTP 402" });
      if (url.includes("tag%3D403src")) return makeMockResponse(403, { error: "SOURCE_UNAVAILABLE", code: "SOURCE_UNAVAILABLE", message: "Upstream answered HTTP 403" });
      if (url.includes("tag%3D429src")) return makeMockResponse(429, { error: "SOURCE_UNAVAILABLE", code: "SOURCE_UNAVAILABLE", message: "Upstream answered HTTP 429" });
      if (url.includes("tag%3D429pol")) return makeMockResponse(429, { error: "POLICY_LIMIT_EXCEEDED", code: "POLICY_LIMIT_EXCEEDED", message: "Per-minute limit" });
      if (url.includes("tag%3D405pol")) return makeMockResponse(405, { error: "POLICY_LIMIT_EXCEEDED", code: "POLICY_LIMIT_EXCEEDED", message: "Method blocked" });
      if (url.includes("tag%3D413pol")) return makeMockResponse(413, { error: "POLICY_LIMIT_EXCEEDED", code: "POLICY_LIMIT_EXCEEDED", message: "Payload too large" });
      if (url.includes("tag%3D403dom")) return makeMockResponse(403, { error: "DOMAIN_NOT_ALLOWED", code: "DOMAIN_NOT_ALLOWED", message: "Domain denied" });
      if (url.includes("tag%3D403route")) return makeMockResponse(403, { error: "ROUTE_NOT_ALLOWED", code: "ROUTE_NOT_ALLOWED", message: "Route denied" });
      if (url.includes("tag%3D403auth")) return makeMockResponse(403, { error: "AUTH_FAILED", code: "AUTH_FAILED", message: "Invalid key" });
      throw new Error("Unexpected URL: " + url);
    },
  });

  await runtime.setApiKey("apiclay_excel_test_1234");

  for (const tag of ["401", "402", "403src", "429src"]) {
    await assert.rejects(
      () => runtime.extract("https://example.com/p?tag=" + tag, "markdown", "auto"),
      (err) =>
        /upstream API, not your ApiClay account/i.test(err.message) &&
        !/ApiClay auth|ApiClay credits|ApiClay rate limit|ApiClay refused/i.test(err.message)
    );
  }

  await assert.rejects(
    () => runtime.extract("https://example.com/p?tag=429pol", "markdown", "auto"),
    /ApiClay rate limit reached \(429\)/i
  );
  await assert.rejects(
    () => runtime.extract("https://example.com/p?tag=405pol", "markdown", "auto"),
    (err) => /ApiClay HTTP 405 \(POLICY_LIMIT_EXCEEDED\)/.test(err.message) && !/rate limit|429/i.test(err.message)
  );
  await assert.rejects(
    () => runtime.extract("https://example.com/p?tag=413pol", "markdown", "auto"),
    (err) => /ApiClay HTTP 413 \(POLICY_LIMIT_EXCEEDED\)/.test(err.message) && !/rate limit|429/i.test(err.message)
  );
  await assert.rejects(
    () => runtime.extract("https://example.com/p?tag=403dom", "markdown", "auto"),
    (err) => /ApiClay refused request \(403 DOMAIN_NOT_ALLOWED\)/.test(err.message) && !/upstream API/i.test(err.message)
  );
  await assert.rejects(
    () => runtime.extract("https://example.com/p?tag=403route", "markdown", "auto"),
    (err) => /ApiClay refused request \(403 ROUTE_NOT_ALLOWED\)/.test(err.message) && !/upstream API/i.test(err.message)
  );
  await assert.rejects(
    () => runtime.extract("https://example.com/p?tag=403auth", "markdown", "auto"),
    /ApiClay auth error \(403\)/i
  );
});

test("Bulk results: formula-like text stays text, only finished rows are written, in blocks", () => {
  assert.equal(excelApi.asPlainCellText("=HYPERLINK(1)"), "'=HYPERLINK(1)");
  assert.equal(excelApi.asPlainCellText("+49 30 1234"), "'+49 30 1234");
  assert.equal(excelApi.asPlainCellText("- item"), "'- item");
  assert.equal(excelApi.asPlainCellText("@name"), "'@name");
  assert.equal(excelApi.asPlainCellText("-5"), "-5");
  assert.equal(excelApi.asPlainCellText(-5), -5);
  assert.equal(excelApi.asPlainCellText("-1.5e3"), "-1.5e3");
  assert.deepEqual(excelApi.groupFinishedRows(["a", "=b", "", "c"], [true, true, false, true]), [
    { start: 0, values: [["a"], ["'=b"]] },
    { start: 3, values: [["c"]] },
  ]);
  assert.deepEqual(["007", "12345678901234567", "12E4"].map(excelApi.asPlainCellText), ["'007", "'12345678901234567", "'12E4"]);
});

test("Cells with the same call share one request, the answer survives a restart, and Clear Cache removes it", async () => {
  const storage = makeMemoryStorage();
  let now = 1000000;
  let hits = 0;
  const make = () => excelApi.createApiClayExcelRuntime({
    storage,
    clockMs: () => now,
    fetchImpl: async () => {
      hits++;
      await new Promise((r) => setTimeout(r, 5));
      return makeMockResponse(200, { n: hits }, { "content-type": "application/json" });
    },
  });
  const settle = () => new Promise((r) => setTimeout(r, 5));
  const first = make();
  await first.setApiKey("apiclay_test_key_9999");
  const same = await Promise.all(Array.from({ length: 50 }, () => first.call("acme/x", '{"q":"1"}', "n")));
  assert.deepEqual([...new Set(same)], [1]);
  await Promise.all([first.extract("https://example.com"), first.extract("https://example.com")]);
  assert.equal(hits, 2);
  await settle();

  const reopened = make();
  assert.equal(await reopened.call("acme/x", '{"q":"1"}', "n"), 1);
  assert.equal(hits, 2);
  reopened.clearCache();
  await settle();
  assert.equal(await storage.getItem("apiclay_excel_cache_v1"), null);
  assert.equal(await make().call("acme/x", '{"q":"1"}', "n"), 3);
  await settle();

  now += 6 * 60 * 1000;
  assert.equal(await make().call("acme/x", '{"q":"1"}', "n"), 4);

  // A call that was still running when the key changed must not fill the new key's cache.
  const late = first.call("acme/late", "", "n");
  await settle().then(() => first.setApiKey("apiclay_other_key_1111"));
  await late;
  const before = hits;
  await first.call("acme/late", "", "n");
  assert.equal(hits, before + 1);
});

test("A failed shared call is not remembered", async () => {
  let hits = 0;
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    fetchImpl: async () => makeMockResponse(++hits === 1 ? 500 : 200, { v: "ok" }, { "content-type": "application/json" }),
  });
  await runtime.setApiKey("apiclay_test_key_9999");
  const both = await Promise.allSettled([runtime.call("acme/x"), runtime.call("acme/x")]);
  assert.deepEqual(both.map((r) => r.status), ["rejected", "rejected"]);
  assert.equal(hits, 1);
  assert.equal(await runtime.call("acme/x", "", "v"), "ok");
});

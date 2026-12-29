"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");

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

test("manifest.xml meets AppSource SharedRuntime/CustomFunctions rules and LICENSE + PRIVACY + functions.html exist", () => {
  const xml = fs.readFileSync(path.join(__dirname, "..", "manifest.xml"), "utf8");
  assert.ok(xml.includes('xsi:type="TaskPaneApp"'));
  assert.ok(xml.includes("<ProviderName>ApiClay Team</ProviderName>"));
  assert.ok(xml.includes('<SupportUrl DefaultValue="https://apiclay.com/contact"/>'));
  assert.ok(xml.includes('Name="CustomFunctionsRuntime"'));
  assert.ok(xml.includes('Name="SharedRuntime"'));
  assert.ok(xml.includes("https://apiclay.com/static/excel-addin/src/functions/functions.json"));
  assert.ok(fs.existsSync(path.join(__dirname, "..", "src", "functions", "functions.html")));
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

test("taskpane HTML and JS have no unsafe innerHTML or hardcoded keys", () => {
  const html = fs.readFileSync(path.join(__dirname, "..", "src", "taskpane", "taskpane.html"), "utf8");
  const js = fs.readFileSync(path.join(__dirname, "..", "src", "taskpane", "taskpane.js"), "utf8");
  assert.ok(!/\.innerHTML\b/i.test(html + js));
  assert.ok(!/\beval\s*\(/i.test(html + js));
  assert.ok(!/apiclay_[a-f0-9]{16,}/i.test(html + js));
  // Taskpane exposes extract format/render controls when Webset mode is extract
  assert.ok(html.includes('id="webset-format"'));
  assert.ok(html.includes('id="webset-render"'));
  assert.ok(js.includes("toggleWebsetModeFields"));
  assert.ok(html.includes('id="proxy-pass"'));
  assert.ok(html.includes('type="password"'));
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
        return makeMockResponse(200, { balance: 42.75, totals: { net_spent_30d: 3.1 } });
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

test("Client Apps MCP helpers, apiclay_call_api, and APICLAY.CLIENTAPPS list vs detail match schemas", async () => {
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
      if (req.params.name === "apiclay_client_app_add" || req.params.name === "apiclay_client_app_update") {
        return makeMockResponse(200, { jsonrpc: "2.0", id: 1, result: { structuredContent: { app: { app_id: "app_xl01", paused: true } } } });
      }
      if (req.params.name === "apiclay_client_app_call" || req.params.name === "apiclay_call_api") {
        return makeMockResponse(200, { jsonrpc: "2.0", id: 1, result: { structuredContent: { status: 200, body: { ok: true } } } });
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
  await runtime.addClientAppRoutes({ appId: "app_xl01", webOrigins: ["https://sub.example.com"] });
  await runtime.updateClientApp({ appId: "app_xl01", paused: true, localCallsPerHour: 100 });
  assert.equal((await runtime.callAsClientApp({ appId: "app_xl01", vendor: "foodrecipe", path: "/search", query: { q: "dal" } })).status, 200);
  assert.equal((await runtime.callApiViaMcp({ vendor: "foodrecipe", path: "/search", query: { q: "dal" } })).status, 200);

  await assert.rejects(() => runtime.callApiViaMcp({ vendor: "foodrecipe", path: "/search", headers: { Authorization: "Bearer x" } }), /cannot be forwarded/i);
  await assert.rejects(() => runtime.listClientApps({ appId: "apiclay_secret_must_not_pass" }), /secret apiclay_\* API key/i);
  await assert.rejects(() => runtime.updateClientApp({ appId: "app_xl01", localCallsPerHour: true }), /non-negative integer/i);
  assert.deepEqual(seen, [
    "apiclay_client_apps_list",
    "apiclay_client_apps_list",
    "apiclay_client_app_create",
    "apiclay_client_app_add",
    "apiclay_client_app_update",
    "apiclay_client_app_call",
    "apiclay_call_api",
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
  await runtime.setProxyConfig('{"apiclay":"satellite","country":"DE","cap_bytes":4000000}');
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

  await runtime.searchCatalog("analytics", 100, "", "clickhouse");
  assert.ok(seen[1].url.includes("limit=100"));
  assert.ok(seen[1].url.includes("datasource_type=clickhouse"));

  await runtime.createClientApp({
    name: "Future App",
    platform: "desktop",
    routes: [{ vendor: "acme.analytics", method: "GET", path: "/metrics" }],
  });
  assert.equal(seen[2].body.params.arguments.platform, "desktop");
  assert.equal(seen[2].body.params.arguments.routes[0].vendor, "acme.analytics");

  await runtime.updateClientApp({ appId: "app_xl01", paused: false, localCallsPerHour: "", spendAlertCreditsPerDay: null });
  assert.equal(seen[3].body.params.arguments.local_calls_per_hour, undefined);
  assert.equal(seen[3].body.params.arguments.spend_alert_credits_per_day, undefined);

  await runtime.updateClientApp({ appId: "app_xl01", localCallsPerHour: 25000 });
  assert.equal(seen[4].body.params.arguments.local_calls_per_hour, 25000);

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

test("Upstream 401/402 disambiguation, binary responses, skipped Webset rows, own-proxy safety, days/startDate, GET-body guard, and Monitor pause/resume", async () => {
  let putBody = null;
  let lastAcctUrl = "";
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
        lastAcctUrl = url;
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

  await runtime.getAccountStatus("UTC", true, 3, "2026-12-01T12:00:00Z");
  assert.ok(lastAcctUrl.includes("days=3"));
  assert.ok(lastAcctUrl.includes("start_date=2026-12-01"));
  await assert.rejects(() => runtime.getAccountStatus("UTC", false, 8), /between 1 and 7/i);

  await assert.rejects(() => runtime.callApiViaMcp({ vendor: "shop", path: "/items", method: "GET", body: { a: 1 } }), /Cannot send a request body with GET/i);
  await assert.rejects(() => runtime.callAsClientApp({ appId: "app_xl01", vendor: "shop", path: "/items", method: "GET", body: { a: 1 } }), /Cannot send a request body with GET/i);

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

test("Red-team fixes: WAF 403, proxy-scoped extract cache & invalidation, non-destructive writeback, cycle guard, status=done, delete/export.jsonl/resume cap, async runs, and selection capture", async () => {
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
  const seenCalls = [];
  const runtime = excelApi.createApiClayExcelRuntime({
    storage: makeMemoryStorage(),
    sleepMs: async () => {},
    fetchImpl: async (url, init) => {
      seenCalls.push({ url, method: init.method, headers: init.headers, body: init.body });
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
      if (url.includes("/v1/api/apiclay/runs/run99")) {
        return makeMockResponse(200, { run_id: "run99", status: "succeeded", done: true });
      }
      if (url.includes("/v1/api/acme/slow")) {
        return makeMockResponse(202, { run_id: "run99", status: "queued" });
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

  // Empty-input early return uses status="done" and preserves existing outputs
  const emptyRes = await runtime.enrichValuesWithWebset({
    values: ["", "  "],
    existingOutputs: ["Keep A", "Keep B"],
    mode: "route",
    route: "acme/lookup",
    paramName: "q",
  });
  assert.equal(emptyRes.status, "done");
  assert.deepEqual(emptyRes.outputs, ["Keep A", "Keep B"]);
  assert.deepEqual(emptyRes.written, [false, false]);

  // Non-destructive writeback preserves blank & skipped cells + stops on repeating next_offset
  const partial = await runtime.enrichValuesWithWebset({
    values: ["row0", "", "row2"],
    existingOutputs: ["Old 0", "Keep Blank Row", "Keep Skipped Row"],
    mode: "route",
    route: "acme/lookup",
    paramName: "q",
    pollDelayMs: 0,
  });
  assert.deepEqual(partial.outputs, ["Updated 0", "Keep Blank Row", "Keep Skipped Row"]);
  assert.deepEqual(partial.written, [true, false, false]);

  // Resume with max_cost_credits, export.jsonl, deleteWebset, and async runs
  await runtime.controlWebset("wsPreserve", "resume", { maxCostCredits: 3.5 });
  assert.deepEqual(lastResumeBody, { max_cost_credits: 3.5 });

  const expJsonl = await runtime.exportWebsetJsonl("wsPreserve");
  assert.equal(expJsonl.format, "jsonl");

  const delRes = await runtime.deleteWebset("wsPreserve");
  assert.equal(delRes.deleted, true);

  await runtime.call("acme/slow", "{}", "run_id", { asyncMode: true });
  assert.equal(seenCalls[seenCalls.length - 1].headers["X-ApiClay-Async"], "true");
  await runtime.getAsyncRun("run99");
  await runtime.cancelAsyncRun("run99");
  await runtime.approveAsyncRun("run99", { otp: "111222" });

  // Verify taskpane captures sheet/address + column 0 before Webset, strips sheet prefix, and wires clearPassword + new controls
  const tpJs = fs.readFileSync(path.join(__dirname, "..", "src", "taskpane", "taskpane.js"), "utf8");
  const tpHtml = fs.readFileSync(path.join(__dirname, "..", "src", "taskpane", "taskpane.html"), "utf8");
  assert.ok(tpJs.includes("inputCol.worksheet.name"));
  assert.ok(tpJs.includes('rawAddr.lastIndexOf("!")'));
  assert.ok(tpJs.includes("getRange(localAddr).getColumn(0).getOffsetRange(0, 1)"));
  assert.ok(tpJs.includes("ApiClayExcel.getWebsetStatus(targetId)"));
  assert.ok(tpJs.includes("clearPassword:"));
  assert.ok(tpHtml.includes("proxy-clear-pass"));
  assert.ok(tpHtml.includes("check-webset-btn"));
  assert.ok(tpHtml.includes("export-webset-jsonl-btn"));
  assert.ok(tpHtml.includes("delete-webset-btn"));
});

test("Round-2 fixes: binary notice cancels body without arrayBuffer, running/pasted Webset counts skip /rows, strict startDate, and bounded formatIsoTimestamp", async () => {
  let canceled = false;
  let rowsCalls = 0;
  let lastAcctUrl = "";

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
      if (url.includes("/v1/account/status")) {
        lastAcctUrl = url;
        return makeMockResponse(200, { balance: 15 });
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

  // Bounded formatIsoTimestamp and strict startDate validation
  assert.equal(excelApi.formatIsoTimestamp(1e20), "");
  assert.equal(excelApi.formatIsoTimestamp(Infinity), "");
  assert.equal(excelApi.formatIsoTimestamp(1735300000), "2024-12-27T11:46:40.000Z");

  await runtime.getAccountStatus("UTC", true, 5, "2026-04-01T10:00:00Z");
  assert.ok(lastAcctUrl.includes("start_date=2026-04-01"));
  await assert.rejects(() => runtime.getAccountStatus("UTC", true, 5, "2026-04-01Tgarbage"), /YYYY-MM-DD/i);
  await assert.rejects(() => runtime.getAccountStatus("UTC", true, 5, "2026-02-30"), /valid calendar date/i);
});

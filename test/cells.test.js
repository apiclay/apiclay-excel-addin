"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const functions = require("../src/functions/functions.js");
const products = require("../src/taskpane/product.js");
const createCells = require("../src/taskpane/cells.js");
const { fakeExcel } = require("./fake-excel.js");

const read = (name) => fs.readFileSync(path.join(__dirname, "..", "src", "taskpane", name), "utf8");

/** The cell tools with a small Excel and answers for the calls to ApiClay. */
function open(rows, answer, options) {
  const excel = fakeExcel(rows, options);
  const calls = [];
  const store = new Map();
  const runtime = functions.createApiClayExcelRuntime({
    storage: {
      getItem: async (k) => (store.has(k) ? store.get(k) : null),
      setItem: async (k, v) => { store.set(k, v); },
      removeItem: async (k) => { store.delete(k); },
    },
    fetchImpl: async (url, init) => {
      const call = { url, method: init.method, headers: init.headers, body: init.body ? JSON.parse(init.body) : null };
      calls.push(call);
      if (!answer) throw new Error("No call was expected: " + url);
      const got = answer(call);
      const text = typeof got.body === "string" ? got.body : JSON.stringify(got.body);
      return { ok: !got.status || got.status < 300, status: got.status || 200, headers: new Map([["content-type", "application/json"]]), text: async () => text };
    },
  });
  store.set("apiclay_excel_api_key_v1", "apiclay_test_key_1234");
  globalThis.Excel = excel.Excel;
  return { cells: createCells({ ...functions, ...runtime }, products), excel, calls, store };
}

const input = (name, more) => ({ name, type: "string", required: true, column: "", value: "", ...more });
const SHOP = () => [["Name", "Price", "Id"], ["Cup", 12.5, "'007"], ["", "", ""], ["Pot \"big\"", "ask us", 9]];

test("a formula reads its own row, keeps quotes and braces, and stays empty without input", async () => {
  const { cells } = open(SHOP());
  assert.equal(cells.buildFormula({ route: "acme/find", method: "GET", inputs: [input("q", { column: "A" }), input("limit", { value: "5", required: false })] }, "data[0].name", 2),
    '=IF(A2="","",APICLAY.CALL("acme/find","{""q"":"""&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A2,"\\","\\\\"),"""","\\"""),CHAR(10),"\\n")&""",""limit"":""5""}","data[0].name"))');
  assert.equal(cells.buildFormula({ route: "acme/users/{id}", method: "GET", inputs: [input("id", { value: "a b" })] }, "", 4),
    '=APICLAY.CALL("acme/users/{id}","{""id"":""a b""}")');
  assert.throws(() => cells.buildFormula({ route: "acme/users/{id}", method: "GET", inputs: [] }, "", 4), /Fill in \{id\}/);
  assert.throws(() => cells.buildFormula({ route: "acme/find", method: "POST", inputs: [] }, "", 2), /only use GET/);
});

test("a formula works around the limits of Excel: 255 characters of text, decimal commas and dates", async () => {
  const { cells, excel } = open([["Day", "Size"], [45658, 12.5]]);
  excel.formats.set("2:1", "dd/mm/yyyy");
  excel.selection = [2, 3, 1, 1];
  const form = { route: "acme/find", method: "GET", inputs: [input("day", { column: "A" }), input("size", { column: "B", type: "number" }), input("note", { value: "x".repeat(600) })] };
  await cells.insertCallFormulas(form, [], false);
  const formula = excel.column(3, 2)[1];
  (formula.match(/"(?:[^"]|"")*"/g) || []).forEach((piece) => assert.ok(piece.slice(1, -1).replace(/""/g, "\"").length <= 255));
  assert.match(formula, /YEAR\(A2\)&"-"&RIGHT\("0"&MONTH\(A2\),2\)/);
  assert.match(formula, /SUBSTITUTE\(B2,",","\."\)/);
});

test("the formula asks before it replaces a cell and never reads its own column", async () => {
  const { cells, excel } = open(SHOP());
  const form = { route: "acme/find", method: "GET", inputs: [input("q", { column: "A" })] };
  excel.selection = [2, 2, 1, 1];
  assert.deepEqual(await cells.insertCallFormulas(form, ["a", "b"], false), { filled: 2 });
  assert.equal((await cells.insertCallFormulas(form, ["a", "b"], true)).count, 2);
  assert.match(excel.column(3, 2)[1], /,"b"\)\)$/);
  // A formula that shows nothing now is still something to replace.
  assert.deepEqual(await cells.insertCallFormulas(form, ["a", "b"], false), { filled: 2 });
  excel.selection = [2, 1, 1, 1];
  await assert.rejects(cells.insertCallFormulas(form, [], true), /also reads/);
  excel.selection = [1, 5, 1, 1];
  await assert.rejects(cells.insertCallFormulas(form, [], true), /below the header/);
});

test("one answer: a POST body keeps types, and a value of the address goes as an input", async () => {
  const { cells, calls } = open(SHOP(), () => ({ body: { ok: true } }));
  const got = await cells.getOneAnswer({ route: "acme/users/{id}/orders", method: "POST", rows: "all", inputs: [
    input("id", { column: "C" }), input("price", { column: "B", type: "number" }), input("count", { value: "3", type: "integer" }),
    input("paid", { value: "false", type: "boolean" }), input("tags", { value: '["a"]', type: "array" }), input("none", { required: false }),
  ] });
  assert.equal(got.row, 2);
  assert.equal(calls[0].url, "https://api.apiclay.com/v1/api/acme/users/%7Bid%7D/orders");
  assert.deepEqual(calls[0].body, { id: "007", price: 12.5, count: 3, paid: false, tags: ["a"] });
});

test("addresses with braces: formula call, one answer, both kinds of jobs and monitors", async () => {
  const { cells, calls } = open([["Title"], ["London"]], (call) => {
    if (call.url.endsWith("/v1/websets")) return { status: 201, body: { webset_id: "j1", webset: { webset_id: "j1", status: "running" } } };
    return { status: 200, body: { extract: "London is a city" } };
  });
  const form = { route: "wiki/get_summary/{title}", method: "GET", rows: "all", inputs: [input("title", { column: "A" })] };
  await cells.getOneAnswer(form);
  assert.equal(calls[0].url, "https://api.apiclay.com/v1/api/wiki/get_summary/%7Btitle%7D?title=London");
  await cells.startRows(form, ["extract"], 1, false);
  assert.deepEqual(calls[1].body.target, { vendor: "wiki", path: "/get_summary/%7Btitle%7D", method: "GET" });
  assert.deepEqual(calls[1].body.mapping, [{ column: "title", target: "query", name: "title" }]);
  await cells.createMonitor({ ...form, inputs: [input("title", { value: "London" })], name: "m", interval: "3600", url: "https://example.com/hook" });
  assert.deepEqual(calls[2].body.target, { vendor: "wiki", path: "/get_summary/%7Btitle%7D", method: "GET", query: { title: "London" } });
});

test("a job sends several columns with their types, and writes several values in the right rows", async () => {
  let job = null;
  const { cells, excel, store } = open(SHOP(), (call) => {
    if (call.url.endsWith("/v1/catalog/acme")) return { body: { pricing: { credits_per_call: 0.002 } } };
    if (call.method === "POST") { job = call.body; return { status: 201, body: { webset_id: "job1" } }; }
    if (call.url.includes("/job1/rows")) return { body: { rows: [
      { index: 0, status: "ok", result: { title: "=HYPERLINK(1)", stock: 4 } }, { index: 1, status: "failed", error: "Upstream 404" }] } };
    return { body: { webset: { webset_id: "job1", status: "done" } } };
  });
  const form = { route: "acme/find/{id}", method: "POST", rows: "all", output: "", inputs: [input("id", { column: "C" }), input("q.name", { column: "A" }), input("max", { value: "2", type: "integer" })] };
  assert.deepEqual(await cells.checkRows(form, ["title", "stock"]), { rows: 2, skipped: 1, price: 0.002, total: 0.004, from: "D", to: "E", filled: 0 });
  await assert.rejects(cells.startRows(form, ["title"], "", false), /most credits/);
  assert.equal(job, null);
  await cells.startRows(form, ["title", "stock"], "0,5", false);
  assert.deepEqual(job.rows, [{ id: "007", q_name: "Cup", max: 2 }, { id: "9", q_name: 'Pot "big"', max: 2 }]);
  assert.deepEqual(job.mapping.map((one) => [one.column, one.target, one.name]), [["id", "body", "id"], ["q_name", "body", "q.name"], ["max", "body", "max"]]);
  assert.equal(job.max_cost_credits, 0.5);
  assert.deepEqual([excel.column(4, 1)[0], excel.column(5, 1)[0]], ["title", "stock"]);
  assert.equal(await cells.countWaitingJobs(), 1);

  // The place of the job is saved in the workbook, without the key or a cell's content.
  assert.doesNotMatch(JSON.stringify(excel.settings), new RegExp("Cup|" + store.get("apiclay_excel_api_key_v1")));

  excel.grid.set("2:1", "Other");
  assert.deepEqual(await cells.writeJob("job1", false), { moved: true });
  assert.equal(excel.column(4, 2)[1], undefined);
  excel.grid.set("2:1", "Cup");
  const done = await cells.writeJob("job1", false);
  assert.deepEqual([done.wroteRows, done.failed, done.firstError, done.written], [2, 1, "row 4, Upstream 404", true]);
  assert.deepEqual(excel.column(4, 4), ["title", "=HYPERLINK(1)", undefined, "ERROR: Upstream 404"]);
  assert.equal(excel.grid.get("2:4"), "=HYPERLINK(1)", "an answer never becomes a formula");
  assert.deepEqual(excel.column(5, 4), ["stock", 4, undefined, undefined]);
  assert.equal(await cells.countWaitingJobs(), 0);
  assert.equal(await cells.writeJob("unknown", false), null);
  excel.name = "Renamed";
  await assert.rejects(cells.writeJob("job1", true), /renamed or deleted/);
});

test("a job names the row with a missing value, counts cell errors as empty, and never writes over its inputs", async () => {
  const { cells } = open([["Name", "Id"], ["Cup", 7], ["Pot", "#N/A"]]);
  const form = { route: "acme/find", method: "GET", rows: "all", inputs: [input("q", { column: "A" }), input("id", { column: "B" })] };
  await assert.rejects(cells.checkRows(form, []), /"id" is empty in row 3/);
  await assert.rejects(cells.checkRows({ ...form, inputs: [input("q", { column: "A" })], output: "A" }, []), /is an input/);
  await assert.rejects(cells.checkRows({ ...form, inputs: [input("q", { value: "x" })] }, []), /from a column/);
});

test("only the failed rows run again, in their own places", async () => {
  const made = [];
  const { cells, excel } = open([["Name"], ["a"], ["b"], ["c"]], (call) => {
    if (call.method === "POST") { made.push(call.body); return { status: 201, body: { webset_id: "job" + made.length } }; }
    if (call.method === "DELETE") return { body: { deleted: true } };
    if (call.url.includes("job1/rows")) return { body: { rows: [{ index: 0, status: "ok", result: 1 }, { index: 1, status: "failed", input: { q: "b" } }, { index: 2, status: "ok", result: 3 }] } };
    if (call.url.includes("job2/rows")) return { body: { rows: [{ index: 0, status: "ok", result: "second" }] } };
    if (call.url.endsWith("/v1/websets")) return { body: { websets: [{ webset_id: "job2", status: "done" }, { webset_id: "other", status: "running" }] } };
    return { body: { webset: { webset_id: "job1", status: "done", kind: "route", name: "n", target: { vendor: "acme", path: "/find", method: "GET", headers: {} }, mapping: [{ column: "q", target: "query", name: "q" }], max_cost_credits: 1 } } };
  });
  await cells.startRows({ route: "acme/find", method: "GET", rows: "all", inputs: [input("q", { column: "A" })] }, [], 1, false);
  await cells.retryFailedRows("job1");
  assert.deepEqual(made[1].rows, [{ q: "b" }]);
  await cells.writeJob("job2", false);
  assert.deepEqual(excel.column(2, 4), ["acme/find", undefined, "second", undefined]);
  assert.deepEqual((await cells.listJobs()).map((job) => [job.id, job.here, job.written]), [["job2", true, true], ["other", false, false]]);
  await cells.deleteJob("job2");
  assert.deepEqual(JSON.parse(excel.settings.ApiClayJobs).map((job) => job.id), ["job1"]);
});

test("a list becomes an Excel table with a free name, asks first, and cannot put a formula in the sheet", async () => {
  const { cells, excel } = open(SHOP(), null, { tables: [{ name: "apiclaylist1", area: [20, 1, 3, 2] }] });
  excel.selection = [1, 1, 1, 1];
  assert.equal((await cells.writeTable(["t"], [["x"]], false)).filled, 2);
  excel.selection = [19, 1, 1, 1];
  await assert.rejects(cells.writeTable(["t"], [["x"]], true), /run into the table "apiclaylist1"/);
  excel.selection = [6, 2, 1, 1];
  const done = await cells.writeTable(["title", "Title", ""], [["=1+1", -5, "007"], ["@SUM(1)", { a: 1 }, "1234567890123456789"]], false);
  assert.equal(done.table, "ApiClayList2");
  assert.deepEqual({ name: excel.tables[1].name, area: excel.tables[1].area, hasHeaders: excel.tables[1].hasHeaders }, { name: "ApiClayList2", area: [6, 2, 3, 3], hasHeaders: true });
  assert.deepEqual([2, 3, 4].map((column) => excel.column(column, 8).slice(5)), [["title", "=1+1", "@SUM(1)"], ["Title 2", -5, '{"a":1}'], ["Value", "007", "1234567890123456789"]]);
  assert.equal(excel.grid.get("7:2"), "=1+1");
});

test("long lists are written in groups", async () => {
  const { cells, excel } = open([]);
  excel.selection = [1, 1, 1, 1];
  await cells.writeTable(["n"], Array.from({ length: 2500 }, (_v, i) => [i]), false);
  assert.deepEqual(excel.writes.map((one) => one.rows), [1000, 1000, 501]);
  assert.equal(excel.grid.get("2501:1"), 2499);
});

test("pages: product details in columns, unclear prices with a note, a failed page keeps its reason", async () => {
  const pages = {
    "https://a.shop/p/1": { body: { name: "Mug &amp; cup", image: ["/img/1.jpg"], offers: { price: "1.299,00", priceCurrency: "eur" } } },
    "https://a.shop/p/2": { body: { og_title: "Pan", meta_price: "1.299", ld_blocks: [] } },
    "https://a.shop/p/3": { status: 422, body: { error: "response exceeded the route's data cap" } },
  };
  const { cells, excel, calls } = open([["Link"]], (call) => pages[decodeURIComponent(call.url.split("url=")[1])]);
  excel.selection = [2, 1, 1, 1];
  const place = await cells.preparePages(Object.keys(pages).map((url) => ({ url })), "product", "", false);
  const errors = [];
  for (const link of place.links) errors.push((await cells.readPageToRow(place, link, { format: "product", render: "auto", selector: "" })).error);
  const row = (r) => [2, 3, 4, 5, 6].map((c) => excel.grid.get(r + ":" + c));
  assert.deepEqual(row(3), ["Mug & cup", 1299, "EUR", "https://a.shop/img/1.jpg", undefined]);
  assert.deepEqual(row(4), ["Pan", undefined, undefined, undefined, "Unclear price: 1.299"]);
  assert.match(row(5)[0], /^ERROR: This page needs more data than your limit/);
  assert.equal(errors.filter(Boolean).length, 1);
  assert.ok(calls[0].headers["X-ApiClay-Extract"].includes("ld+json:Product"));

  excel.grid.set("3:1", "https://other.shop/");
  const before = calls.length;
  assert.match((await cells.readPageToRow(place, place.links[0], { format: "product" })).error, /another link/);
  assert.equal(calls.length, before);
});

test("links from cells: results stand next to their own link, also as a job", async () => {
  let job = null;
  const { cells, excel } = open([["Link", "Note"], ["https://a.shop/1", "x"], ["none", ""], ["https://a.shop/1", ""], ["https://a.shop/2", ""]], (call) => {
    if (call.method === "POST") { job = call.body; return { status: 201, body: { webset_id: "p1" } }; }
    if (call.url.includes("/rows")) return { body: { rows: [{ index: 0, status: "ok", result: "one" }, { index: 1, status: "ok", result: "two" }] } };
    return { body: { webset: { webset_id: "p1", status: "done" } } };
  });
  excel.selection = [2, 1, 1000000, 1];
  const got = await cells.getSelectedLinks();
  assert.deepEqual([got.left, got.column, got.links.length], [2, "A", 2]);
  const place = await cells.preparePages(got.links, "text", got.column, false);
  await assert.rejects(cells.startPageJob(place, { format: "product" }, 1), /cannot read/);
  await cells.startPageJob(place, { format: "text", render: "auto", selector: "main" }, 1);
  assert.deepEqual([job.extract.output_mode, job.extract.html_selector, job.extract.proxy.visibility], ["text", "main", "apiclay"]);
  await cells.writeJob("p1", false);
  assert.deepEqual(excel.column(3, 5), ["Text", "one", undefined, undefined, "two"]);
});

test("an answer that the job cut off shows an error, not an empty cell", async () => {
  const { cells, excel } = open([["Name"], ["a"], ["b"]], (call) => (call.url.includes("/rows")
    ? { body: { rows: [{ index: 0, status: "ok", truncated: true, result: '{"html":"cut of' }, { index: 1, status: "ok", result: { stats: { nodes: 5 }, name: "b" } }] } }
    : { body: { webset: { webset_id: "cut1", status: "done" } } }));
  excel.selection = [2, 1, 2, 1];
  const selected = await cells.readSelectedColumn();
  await cells.rememberColumnJob("cut1", { ...selected.job, mode: "route", fieldPaths: ["stats.nodes", "name"] }, [0, 1]);
  const done = await cells.writeJob("cut1", false);
  assert.deepEqual([done.wroteRows, done.failed], [2, 1]);
  assert.match(done.firstError, /^row 2, This answer is over 64 KB/);
  assert.match(excel.column(2, 3)[1], /^ERROR: This answer is over 64 KB/);
  assert.deepEqual([excel.column(2, 3)[2], excel.column(3, 3)[2]], [5, "b"]);

  // Without a chosen value the text is written as far as it was kept.
  await cells.rememberColumnJob("cut1", { ...selected.job, mode: "route", fieldPaths: [""] }, [0, 1]);
  assert.equal((await cells.writeJob("cut1", false)).failed, 0);
  assert.equal(excel.column(2, 3)[1], '{"html":"cut of');
});

test("the older bulk form keeps its place in the workbook too", async () => {
  const { cells, excel } = open([["Name"], ["a"], [""], ["b"]], (call) => (call.url.includes("/rows")
    ? { body: { rows: [{ index: 0, status: "ok", result: { v: 1 } }, { index: 1, status: "ok", result: { v: 2 } }] } }
    : { body: { webset: { webset_id: "old1", status: "done" } } }));
  excel.selection = [2, 1, 3, 1];
  const selected = await cells.readSelectedColumn();
  assert.deepEqual([selected.values, selected.filled], [["a", "", "b"], 0]);
  await cells.rememberColumnJob("old1", { ...selected.job, mode: "route", fieldPaths: ["v"] }, [0, 2]);
  assert.equal((await cells.writeJob("old1", false)).wroteRows, 2);
  assert.deepEqual(excel.column(2, 4), [undefined, 1, undefined, 2]);
  assert.equal((await cells.readSelectedColumn()).filled, 2, "the form asks before it replaces these");
});

test("price rule: a normal formula with the right results", async () => {
  const { cells, excel } = open(SHOP());
  assert.equal(cells.buildPriceFormula("B2", { percent: "10" }), '=IF(ISNUMBER(B2),ROUND(B2*1.1,2),"")');
  assert.equal((await cells.insertPriceColumn({ column: "B", rows: "all", percent: "10", amount: "-1", rate: "", ending: "0.99" })).column, "D");
  assert.deepEqual(excel.column(4, 2), ["New price", '=IF(ISNUMBER(B2),0.99-INT(-ROUND(B2*1.1-1-0.99,2)),"")']);
  const price = (value, rule) => {
    const words = cells.buildPriceFormula("X", rule).replace(/^=IF\(ISNUMBER\(X\),(.*),""\)$/, "$1");
    return Number(new Function("X", "ROUND", "INT", "return " + words)(value, (n, d) => Number(n.toFixed(d)), Math.floor).toFixed(2));
  };
  assert.deepEqual([price(12.5, { ending: "0.99" }), price(12.99, { ending: "0.99" }), price(13, { ending: "0.95" }), price(12.2, { ending: "0.00" })], [12.99, 12.99, 13.95, 13]);
  assert.throws(() => cells.buildPriceFormula("B2", { percent: "x" }), /must be a number/);
  assert.throws(() => cells.buildPriceFormula("B2", { percent: "-100" }), /more than -100/);
});

test("readPrice takes one clear price only", () => {
  const cases = { "$1,299.00": 1299, "1.299,00 €": 1299, "Rs. 1,299": 1299, "12,50": 12.5, "1.299": null, "10 - 20": null, "free": null, "1 299,90 kr": 1299.9 };
  Object.entries(cases).forEach(([words, price]) => assert.equal(products.readPrice(words), price, words));
});

test("a monitor gets its own secret, which is returned once and not stored", async () => {
  const { cells, calls, store, excel } = open(SHOP(), () => ({ status: 201, body: { monitor_id: "m1" } }));
  const form = { route: "acme/price", method: "GET", name: "Coffee", interval: "3600", watch: "data.price", url: "https://example.com/hook", inputs: [input("q", { value: "coffee" })] };
  const { secret } = await cells.createMonitor(form);
  assert.match(secret, /^[0-9a-f]{64}$/);
  assert.deepEqual(calls[0].body, {
    name: "Coffee", target: { vendor: "acme", path: "/price", method: "GET", query: { q: "coffee" } }, schedule: { interval_seconds: 3600 },
    webhook: { url: "https://example.com/hook", secret }, active: true, diff: { mode: "jsonpath", paths: ["data.price"] },
  });
  assert.ok(!JSON.stringify([...store.values(), excel.settings]).includes(secret));
  await assert.rejects(cells.createMonitor({ ...form, url: "http://example.com/hook" }), /https/);
  await assert.rejects(cells.createMonitor({ ...form, interval: "10" }), /how often/);
});

test("the search box reads a cURL command without its key, and gives the form a real route", () => {
  const box = { window: {} };
  vm.runInNewContext(read("api-picker.js"), box);
  const picker = box.window.ApiClayPicker;
  const got = JSON.parse(JSON.stringify(picker.readCurl("curl -X POST 'https://apiclay.com/v1/api/acme/find?a=1' -H 'Authorization: Bearer apiclay_abcdefgh12345' -d '{\"q\":\"x\",\"key\":\"apiclay_abcdefgh12345\"}'")));
  assert.deepEqual([got.vendor, got.path, got.method, got.inputs, got.body], ["acme", "find", "POST", { a: "1" }, { q: "x" }]);
  assert.equal(picker.readCurl("curl https://evil.example/v1/api/acme/find"), null);
  const choice = picker.choiceOf({ vendor: "wiki" }, { method: "GET", path: "/summary/{title}", query: [{ name: "lang" }], path_params: [{ name: "title", required: true }] });
  assert.deepEqual([choice.path, choice.fields.map((one) => one.name).join()], ["summary/{title}", "title,lang"]);
});

test("the panel keeps its older elements, loads only files that exist, and uses no HTML sinks", () => {
  const html = read("taskpane.html");
  const scripts = ["taskpane.js", "tools.js", "cells.js", "api-picker.js", "product.js"].map(read).join("\n");
  ("api-key save-key clear-key status-pill masked-key balance-info pricing-info key-msg webset-mode webset-route webset-param webset-field webset-format webset-render " +
    "webset-cap run-webset-btn webset-id-input webset-controls check-webset-btn pause-webset-btn resume-webset-btn cancel-webset-btn export-webset-btn export-webset-jsonl-btn " +
    "delete-webset-btn webset-msg proxy-mode proxy-pool proxy-country proxy-cap proxy-host proxy-user proxy-pass proxy-clear-pass save-proxy clear-cache cache-info proxy-msg " +
    "search-query search-btn search-msg search-results load-monitors-btn monitors-msg monitors-list load-apps-btn insert-apps-btn apps-msg apps-list")
    .split(" ").forEach((id) => assert.equal(html.split(`id="${id}"`).length, 2, id));
  [...html.matchAll(/(?:src|href)="((?!https:)[^"?]+)\?v=\d+"/g)].forEach(([, file]) => read(file));
  assert.equal([...html.matchAll(/(?:src|href)="(?!https:)/g)].length, 7);
  assert.doesNotMatch(html + scripts, /innerHTML|outerHTML|insertAdjacentHTML|document\.write|\beval\s*\(|window\.confirm|apiclay_[a-f0-9]{16,}/);
});

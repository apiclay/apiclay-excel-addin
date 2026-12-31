/* global Office, ApiClayExcel, ApiClayCells, ApiClayPicker, ApiClayTools */
/**
 * Task pane controller: the tabs, the API key, the proxy, and the lists of APIs, monitors and Client Apps.
 * It runs in the Shared Runtime, next to functions.js.
 */
(function () {
  "use strict";

  function byId(id) {
    return document.getElementById(id);
  }

  function setStatus(id, ok, message) {
    var el = byId(id);
    el.className = "status " + (ok ? "ok" : "err");
    el.textContent = String(message || "");
  }

  function wordsOf(err) {
    return err && err.message ? err.message : String(err);
  }

  /** A button that shows a loading sign and cannot be pressed twice while its work runs. */
  function onPress(button, statusId, job) {
    button.addEventListener("click", async function () {
      button.disabled = true;
      button.setAttribute("aria-busy", "true");
      try {
        await job();
      } catch (err) {
        setStatus(statusId, false, wordsOf(err));
      } finally {
        button.disabled = false;
        button.removeAttribute("aria-busy");
      }
    });
  }

  // Office add-ins cannot open a "Are you sure?" window, so the same button has to be pressed twice.
  var CONFIRM_MS = 10000;
  var waitingConfirm = { what: "", until: 0 };

  function pressedTwice(what, statusId, message) {
    var confirmed = waitingConfirm.what === what && Date.now() < waitingConfirm.until;
    waitingConfirm = confirmed ? { what: "", until: 0 } : { what: what, until: Date.now() + CONFIRM_MS };
    if (!confirmed) setStatus(statusId, false, message);
    return confirmed;
  }

  function make(tag, className, text) {
    var node = document.createElement(tag);
    node.className = className;
    node.textContent = text || "";
    return node;
  }

  function smallButton(text, statusId, job) {
    var button = make("button", "secondary", text);
    button.type = "button";
    onPress(button, statusId, job);
    return button;
  }

  function resultItem(title, meta, buttons) {
    var item = make("div", "result-item");
    var row = make("div", "row");
    row.append.apply(row, buttons);
    item.append(make("div", "result-title", title), make("div", "result-meta", meta), row);
    return item;
  }

  // -- Tabs -------------------------------------------------------------------

  function openTab(name) {
    document.querySelectorAll(".tab-btn").forEach(function (button) {
      var isOpen = button.dataset.tab === name;
      button.classList.toggle("active", isOpen);
      button.setAttribute("aria-selected", String(isOpen));
      button.tabIndex = isOpen ? 0 : -1;
      byId("tab-" + button.dataset.tab).classList.toggle("active", isOpen);
    });
    ApiClayTools.opened(name);
  }

  // -- Account and proxy ------------------------------------------------------

  function showPill(ok, words) {
    byId("status-pill").className = "pill " + (ok ? "pill-ok" : "pill-warn");
    byId("status-pill").textContent = words;
  }

  /** A saved key can be deleted or replaced later. Only ApiClay's answer tells if it still works. */
  function showKeyAccepted(yes) {
    if (document.body.classList.contains("no-key")) return;
    showPill(yes, yes ? "Key Connected" : "Key refused");
    byId("key-refused").hidden = yes;
  }

  async function refreshAccountOverview() {
    try {
      ApiClayTools.showBalance(await ApiClayExcel.getAccountStatus());
      showKeyAccepted(true);
    } catch (err) {
      byId("balance-info").textContent = "The balance could not be loaded.";
      if (String(err && err.message).indexOf("ApiClay auth error") === 0) showKeyAccepted(false);
    }
    try {
      var pricing = await ApiClayExcel.getPricingCatalog();
      if (pricing && pricing.available) {
        byId("pricing-info").textContent = "Browser render fee: " + String(pricing.browser_render_fee || 0) + " cr | Proxy pools: " + String(Array.isArray(pricing.options) ? pricing.options.length : 0);
      }
    } catch (_) {
      byId("pricing-info").textContent = "";
    }
  }

  function toggleWebsetModeFields(mode) {
    byId("webset-route-fields").hidden = mode === "extract";
    byId("webset-extract-fields").hidden = mode !== "extract";
  }

  function toggleProxyModeFields(mode) {
    byId("proxy-apiclay-fields").hidden = mode === "own";
    byId("proxy-own-fields").hidden = mode !== "own";
  }

  function applyProxySummary(summary) {
    byId("proxy-mode").value = summary.mode;
    toggleProxyModeFields(summary.mode);
    if (summary.mode === "own") {
      byId("proxy-host").value = summary.hostname;
      byId("proxy-user").value = summary.username;
      byId("proxy-pass").value = "";
      byId("proxy-clear-pass").checked = false;
      byId("proxy-pass-hint").textContent = summary.passwordSet
        ? "A proxy password is saved locally. Leave blank to keep it for the same host."
        : "Stored locally in Office storage and never shown back.";
      return;
    }
    var pool = byId("proxy-pool");
    pool.value = summary.poolType;
    if (pool.value !== summary.poolType) {
      // A pool that ApiClay added later is kept as it was saved.
      pool.add(new Option(summary.poolType, summary.poolType, true, true));
    }
    byId("proxy-country").value = summary.country;
    byId("proxy-cap").value = String(summary.capBytes);
  }

  async function refreshStatus() {
    var status = await ApiClayExcel.getApiKeyStatus();
    showPill(status.configured, status.configured ? "Key Connected" : "Key Required");
    byId("key-refused").hidden = true;
    byId("masked-key").textContent = status.configured ? "Active key: " + status.maskedKey : "No API key configured.";
    ApiClayTools.connected(status.configured);
    if (status.configured) refreshAccountOverview();
    else byId("pricing-info").textContent = "";
    applyProxySummary(status.proxySummary);

    var stats = ApiClayExcel.getCacheStats();
    byId("cache-info").textContent = "Cached responses: " + stats.entries + " / " + stats.maxEntries + " (TTL " + stats.ttlSeconds + "s)";
    return status.configured;
  }

  // -- Discover ---------------------------------------------------------------

  /** Writes a formula in the selected cell. A filled cell needs a second press. */
  async function insertFormula(what, statusId, insert) {
    var done = await insert(false);
    if (done.filled) {
      if (!pressedTwice("insert " + what, statusId, "The selected cell is filled. Press the same button again within 10 seconds to replace it.")) return;
      done = await insert(true);
    }
    setStatus(statusId, true, "Inserted " + done.formula + " in " + done.cell + ".");
  }

  /** Uses the API's own example for the inputs. The route also goes in the form, to change the inputs there. */
  async function insertCall(vendor) {
    var described = await ApiClayExcel.describeApi(vendor);
    var route = (described.routes || []).filter(function (one) { return one.method === "GET" && one.kind !== "swagger"; })[0];
    if (!route) throw new Error("This API has no GET route for a formula. Choose its route in \"1. Choose an API\" instead.");
    var form = ApiClayTools.chooseRoute(described, route);
    var missing = form.inputs.filter(function (one) { return one.required && !one.value; }).map(function (one) { return one.name; });
    if (missing.length) {
      throw new Error("The route is now in \"1. Choose an API\". Fill in " + missing.join(", ") + " there, then insert the formula.");
    }
    await insertFormula("CALL " + vendor, "search-msg", function (replace) { return ApiClayCells.insertCallFormulas(form, [], replace); });
  }

  function renderSearchResults(rows) {
    var items = rows.slice(1).map(function (row) {
      var vendor = row[0];
      return resultItem((row[1] || vendor) + " (" + vendor + ")", [row[2] || "General", row[3], row[4] !== "" ? row[4] + " cr/call" : "trial/credits"].join(" | "), [
        smallButton("Insert CALL", "search-msg", function () { return insertCall(vendor); }),
        smallButton("Insert DESCRIBE", "search-msg", function () {
          return insertFormula("DESCRIBE " + vendor, "search-msg", function (replace) {
            return ApiClayCells.insertFormula("=APICLAY.DESCRIBE(\"" + vendor.replace(/"/g, "\"\"") + "\")", replace);
          });
        }),
      ]);
    });
    byId("search-results").replaceChildren.apply(byId("search-results"), items);
    setStatus("search-msg", true, items.length ? "Found " + items.length + " API(s) (0 credits used)." : "No matching APIs found.");
  }

  // -- Monitors and Client Apps -----------------------------------------------

  async function loadMonitors(message) {
    ApiClayTools.waitIn("monitors-list");
    var monitors = [];
    try {
      monitors = (await ApiClayExcel.listMonitors()).monitors || [];
    } finally {
      byId("monitors-list").replaceChildren();
    }
    setStatus("monitors-msg", true, message || (monitors.length ? "Loaded " + monitors.length + " monitor(s)." : "No monitors configured on this account."));
    monitors.forEach(function (monitor) {
      var id = String(monitor.monitor_id || "");
      var lastRun = ApiClayExcel.formatIsoTimestamp(monitor.state && monitor.state.last_run_at);
      var item = resultItem(
        String(monitor.name || id),
        id + " | " + (monitor.active ? "Active" : "Paused") + " | Last run: " + (lastRun ? lastRun.replace("T", " ").slice(0, 16) + " UTC" : "never"),
        [
          smallButton("Run Now", "monitors-msg", async function () {
            await ApiClayExcel.runMonitor(id);
            await loadMonitors("Monitor " + id + " ran.");
            refreshAccountOverview();
          }),
          smallButton(monitor.active ? "Pause" : "Resume", "monitors-msg", async function () {
            await ApiClayExcel.setMonitorActive(id, !monitor.active);
            await loadMonitors((monitor.active ? "Paused " : "Resumed ") + id + ".");
          }),
        ]
      );
      ApiClayTools.addMonitorTools(item, item.querySelector(".row"), id, function () { return loadMonitors("Deleted " + id + "."); });
      byId("monitors-list").append(item);
    });
  }

  async function loadClientApps() {
    ApiClayTools.waitIn("apps-list");
    var apps = [];
    try {
      apps = (await ApiClayExcel.listClientApps()).apps || [];
    } finally {
      byId("apps-list").replaceChildren();
    }
    setStatus("apps-msg", true, apps.length ? "Loaded " + apps.length + " Client App(s) (0 credits)." : "No Client Apps found on this account.");
    byId("apps-list").append.apply(byId("apps-list"), apps.map(function (app) {
      var id = String(app.app_id || "");
      return resultItem(String(app.name || id) + " (" + String(app.platform || "web") + ")", id + " | " + (app.paused ? "Paused" : "Active"), [
        smallButton(app.paused ? "Resume" : "Pause", "apps-msg", async function () {
          await ApiClayExcel.setClientAppPaused(id, !app.paused);
          await loadClientApps();
        }),
      ]);
    }));
  }

  // -- Websets ----------------------------------------------------------------

  function websetId() {
    var id = byId("webset-id-input").value.trim();
    if (!id) throw new Error("Enter or run a Webset ID first.");
    return id;
  }

  function showWebset(id) {
    byId("webset-id-input").value = id;
    byId("webset-controls").hidden = !id;
  }

  function websetWords(id, status, ok, failed, skipped, spent) {
    return "Webset " + id + " (" + status + "): " + ok + " succeeded, " + failed + " failed, " + skipped + " skipped" +
      (spent === undefined ? "" : " | Credits spent: " + spent) + ".";
  }

  async function runWebsetFromSelection() {
    setStatus("webset-msg", true, "Reading selection and creating Webset job...");
    var selected = await ApiClayCells.readSelectedColumn();
    if (selected.filled && !pressedTwice("enrich " + JSON.stringify(selected.job), "webset-msg", "The next column has " + selected.filled + " filled cell(s). Press the same button again within 10 seconds to replace them.")) {
      return;
    }
    var cap = byId("webset-cap").value;
    var job = Object.assign(selected.job, { mode: byId("webset-mode").value, fieldPaths: [byId("webset-field").value] });
    var summary = await ApiClayExcel.enrichValuesWithWebset({
      values: selected.values,
      mode: job.mode,
      route: byId("webset-route").value,
      paramName: byId("webset-param").value,
      fieldPath: job.fieldPaths[0],
      format: byId("webset-format").value,
      renderMode: byId("webset-render").value,
      maxCostCredits: cap ? Number(cap) : "",
      onCreated: async function (id, valueIndices) {
        showWebset(id);
        job = await ApiClayCells.rememberColumnJob(id, job, valueIndices);
      },
    });
    if (!summary.websetId) throw new Error("The selected cells are empty.");
    var words = websetWords(summary.websetId, summary.status, summary.succeeded, summary.failed, summary.skipped, summary.spentCredits);
    if (summary.status === "running" || summary.status === "queued") {
      words += " Still running in background; click Check Status / Write Completed Rows once finished.";
    } else if ((await ApiClayCells.writeSummary(job, summary, false)).moved) {
      words += " The input cells changed since the start, so nothing was written. Click Check Status / Write Completed Rows to decide.";
    }
    setStatus("webset-msg", summary.failed === 0, words);
    refreshAccountOverview();
  }

  async function checkAndWriteWebset() {
    var id = websetId();
    setStatus("webset-msg", true, "Checking status for Webset " + id + "...");
    var got = await ApiClayExcel.getWebsetStatus(id);
    var detail = got.webset || got;
    var counts = detail.counts || {};
    var words = websetWords(id, detail.status, counts.ok || 0, counts.failed || 0, counts.skipped || 0, detail.spent_credits);
    var done = await ApiClayCells.writeJob(id, false);
    if (done && done.moved) {
      if (!pressedTwice("write " + id, "webset-msg", "The input cells changed since the start, for example by sorting. Press the same button again within 10 seconds to write anyway.")) return;
      done = await ApiClayCells.writeJob(id, true);
    }
    if (!done) words += " This workbook does not know its rows. Use Export CSV or Export JSONL to download all results.";
    else if (done.wroteRows) words += " Wrote " + done.wroteRows + " row(s).";
    setStatus("webset-msg", !counts.failed, words);
    refreshAccountOverview();
  }

  async function controlWebset(action) {
    var id = websetId();
    if (action === "cancel" && !pressedTwice("cancel " + id, "webset-msg", "Press the same button again within 10 seconds to cancel Webset " + id + ". Pending rows will be skipped and this cannot be undone.")) {
      return;
    }
    var cap = byId("webset-cap").value.trim();
    await ApiClayExcel.controlWebset(id, action, action === "resume" && cap ? { maxCostCredits: cap } : {});
    setStatus("webset-msg", true, "Webset " + id + ": " + action + " sent.");
  }

  async function exportWebset(format, name) {
    var got = await (format === "csv" ? ApiClayExcel.exportWebsetCsv : ApiClayExcel.exportWebsetJsonl)(websetId());
    if (!got || !/^https:\/\//.test(got.url || "")) {
      setStatus("webset-msg", true, "Export is still building; retry shortly.");
      return;
    }
    setStatus("webset-msg", true, "");
    var link = make("a", "", "Download the " + name + " file");
    link.href = got.url;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    byId("webset-msg").append(link);
  }

  async function deleteWebset() {
    var id = websetId();
    if (!pressedTwice("delete " + id, "webset-msg", "Press the same button again within 10 seconds to delete Webset " + id + ". Stored rows will be permanently removed and this cannot be undone.")) {
      return;
    }
    await ApiClayCells.deleteJob(id);
    showWebset("");
    setStatus("webset-msg", true, "Webset " + id + " deleted.");
  }

  // -- Start ------------------------------------------------------------------

  function bindEvents() {
    document.querySelectorAll(".tab-btn").forEach(function (button) {
      button.addEventListener("click", function () { openTab(button.dataset.tab); });
    });

    onPress(byId("save-key"), "key-msg", async function () {
      await ApiClayExcel.setApiKey(byId("api-key").value);
      ApiClayPicker.forget();
      byId("api-key").value = "";
      await refreshStatus();
      setStatus("key-msg", true, "API key saved to Office storage.");
    });
    onPress(byId("clear-key"), "key-msg", async function () {
      await ApiClayExcel.clearApiKey();
      ApiClayPicker.forget();
      await refreshStatus();
      setStatus("key-msg", true, "API key removed.");
    });

    byId("proxy-mode").addEventListener("change", function (ev) { toggleProxyModeFields(ev.target.value); });
    onPress(byId("save-proxy"), "proxy-msg", async function () {
      await ApiClayExcel.saveProxySettings(byId("proxy-mode").value === "own" ? {
        mode: "own",
        hostname: byId("proxy-host").value,
        username: byId("proxy-user").value,
        password: byId("proxy-pass").value,
        clearPassword: byId("proxy-clear-pass").checked,
      } : {
        mode: "apiclay",
        poolType: byId("proxy-pool").value,
        country: byId("proxy-country").value,
        capBytes: byId("proxy-cap").value,
      });
      await refreshStatus();
      setStatus("proxy-msg", true, "Proxy settings saved.");
    });
    onPress(byId("clear-cache"), "proxy-msg", async function () {
      ApiClayExcel.clearCache();
      await refreshStatus();
      setStatus("proxy-msg", true, "Formula cache cleared.");
    });

    onPress(byId("search-btn"), "search-msg", async function () {
      setStatus("search-msg", true, "Searching ApiClay marketplace...");
      renderSearchResults(await ApiClayExcel.search(byId("search-query").value, 10));
    });

    byId("webset-mode").addEventListener("change", function (ev) { toggleWebsetModeFields(ev.target.value); });
    byId("webset-id-input").addEventListener("input", function (ev) { byId("webset-controls").hidden = !ev.target.value.trim(); });
    onPress(byId("run-webset-btn"), "webset-msg", runWebsetFromSelection);
    onPress(byId("check-webset-btn"), "webset-msg", checkAndWriteWebset);
    ["pause", "resume", "cancel"].forEach(function (action) {
      onPress(byId(action + "-webset-btn"), "webset-msg", function () { return controlWebset(action); });
    });
    onPress(byId("export-webset-btn"), "webset-msg", function () { return exportWebset("csv", "CSV"); });
    onPress(byId("export-webset-jsonl-btn"), "webset-msg", function () { return exportWebset("jsonl", "JSONL"); });
    onPress(byId("delete-webset-btn"), "webset-msg", deleteWebset);

    onPress(byId("load-monitors-btn"), "monitors-msg", function () { return loadMonitors(); });
    onPress(byId("load-apps-btn"), "apps-msg", loadClientApps);
    onPress(byId("insert-apps-btn"), "apps-msg", function () {
      return insertFormula("CLIENTAPPS", "apps-msg", function (replace) { return ApiClayCells.insertFormula("=APICLAY.CLIENTAPPS()", replace); });
    });
  }

  /** Excel tells its theme to the panel, so the panel is dark only when Excel is. */
  function followOfficeTheme() {
    var theme = typeof Office !== "undefined" && Office.context && Office.context.officeTheme;
    var color = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec((theme && theme.bodyBackgroundColor) || "");
    var light = color ? (parseInt(color[1], 16) + parseInt(color[2], 16) + parseInt(color[3], 16)) / 3 : 255;
    document.documentElement.classList.toggle("dark", light < 110);
  }

  async function boot() {
    followOfficeTheme();
    ApiClayTools.start({
      refresh: refreshAccountOverview,
      monitors: function () { byId("load-monitors-btn").click(); },
      apps: function () { byId("load-apps-btn").click(); },
    });
    bindEvents();
    try {
      openTab((await refreshStatus()) ? "call" : "setup");
    } catch (err) {
      openTab("setup");
      setStatus("key-msg", false, wordsOf(err));
    }
  }

  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(boot);
  } else {
    document.addEventListener("DOMContentLoaded", boot);
  }
})();

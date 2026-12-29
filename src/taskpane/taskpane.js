/* global Office, Excel, ApiClayExcel */
/**
 * ApiClay Excel Task Pane controller (runs inside SharedRuntime alongside functions.js).
 */
(function () {
  "use strict";

  var activeWebsetId = "";

  function setStatus(id, ok, message) {
    var el = document.getElementById(id);
    if (!el) return;
    el.className = "status " + (ok ? "ok" : "err");
    el.textContent = String(message || "");
  }

  function clearNode(node) {
    while (node && node.firstChild) {
      node.removeChild(node.firstChild);
    }
  }

  async function refreshAccountOverview() {
    var balanceEl = document.getElementById("balance-info");
    var pricingEl = document.getElementById("pricing-info");
    try {
      var acct = await ApiClayExcel.getAccountStatus("UTC", false);
      var spent = acct && acct.totals && acct.totals.net_spent_30d !== undefined ? acct.totals.net_spent_30d : 0;
      balanceEl.textContent = "Balance: " + String(acct && acct.balance !== undefined ? acct.balance : 0) + " cr (30d net: " + String(spent) + " cr)";
    } catch (_) {
      balanceEl.textContent = "";
    }
    try {
      var pricing = await ApiClayExcel.getPricingCatalog();
      if (pricing && pricing.available) {
        pricingEl.textContent = "Browser render fee: " + String(pricing.browser_render_fee || 0) + " cr | Proxy pools: " + String(Array.isArray(pricing.options) ? pricing.options.length : 0);
      }
    } catch (_) {
      pricingEl.textContent = "";
    }
  }

  async function refreshStatus() {
    var status = await ApiClayExcel.getApiKeyStatus();
    var pill = document.getElementById("status-pill");
    var masked = document.getElementById("masked-key");
    var proxyInput = document.getElementById("proxy-json");
    var cacheInfo = document.getElementById("cache-info");

    if (status.configured) {
      pill.className = "pill pill-ok";
      pill.textContent = "Key Connected";
      masked.textContent = "Active key: " + status.maskedKey;
      refreshAccountOverview();
    } else {
      pill.className = "pill pill-warn";
      pill.textContent = "Key Required";
      masked.textContent = "No API key configured.";
      document.getElementById("balance-info").textContent = "";
      document.getElementById("pricing-info").textContent = "";
    }
    proxyInput.value = status.proxyConfig || ApiClayExcel.DEFAULT_PROXY_CONFIG;

    var stats = ApiClayExcel.getCacheStats();
    cacheInfo.textContent = "Cached responses: " + stats.entries + " / " + stats.maxEntries + " (TTL " + stats.ttlSeconds + "s)";
  }

  async function insertFormulaIntoSelectedCell(formula, statusId) {
    if (typeof Excel === "undefined" || typeof Excel.run !== "function") {
      setStatus(statusId || "search-msg", true, "Formula: " + formula);
      return;
    }
    await Excel.run(async function (context) {
      var range = context.workbook.getSelectedRange();
      range.formulas = [[formula]];
      await context.sync();
    });
    setStatus(statusId || "search-msg", true, "Inserted formula into selected cell.");
  }

  function renderSearchResults(rows) {
    var container = document.getElementById("search-results");
    clearNode(container);
    if (!Array.isArray(rows) || rows.length <= 1) {
      setStatus("search-msg", true, "No matching APIs found.");
      return;
    }
    setStatus("search-msg", true, "Found " + (rows.length - 1) + " API(s) (0 credits used).");
    for (var i = 1; i < rows.length; i++) {
      var row = rows[i];
      var vendor = String(row[0] || "");
      var title = String(row[1] || vendor);
      var category = String(row[2] || "General");
      var datasource = String(row[3] || "");
      var credits = row[4] !== "" ? String(row[4]) + " cr/call" : "trial/credits";

      var card = document.createElement("div");
      card.className = "result-item";

      var titleEl = document.createElement("div");
      titleEl.className = "result-title";
      titleEl.textContent = title + " (" + vendor + ")";

      var metaEl = document.createElement("div");
      metaEl.className = "result-meta";
      metaEl.textContent = category + " | " + datasource + " | " + credits;

      var actions = document.createElement("div");
      actions.className = "row";

      var callBtn = document.createElement("button");
      callBtn.type = "button";
      callBtn.className = "secondary";
      callBtn.textContent = "Insert CALL";
      callBtn.addEventListener("click", (function (v) {
        return function () {
          var safeVendor = v.replace(/"/g, '""');
          insertFormulaIntoSelectedCell('=APICLAY.CALL("' + safeVendor + '/<route>", "{}")', "search-msg").catch(function (err) {
            setStatus("search-msg", false, err && err.message ? err.message : String(err));
          });
        };
      })(vendor));

      var descBtn = document.createElement("button");
      descBtn.type = "button";
      descBtn.className = "secondary";
      descBtn.textContent = "Insert DESCRIBE";
      descBtn.addEventListener("click", (function (v) {
        return function () {
          var safeVendor = v.replace(/"/g, '""');
          insertFormulaIntoSelectedCell('=APICLAY.DESCRIBE("' + safeVendor + '")', "search-msg").catch(function (err) {
            setStatus("search-msg", false, err && err.message ? err.message : String(err));
          });
        };
      })(vendor));

      actions.appendChild(callBtn);
      actions.appendChild(descBtn);
      card.appendChild(titleEl);
      card.appendChild(metaEl);
      card.appendChild(actions);
      container.appendChild(card);
    }
  }

  function renderMonitors(data) {
    var container = document.getElementById("monitors-list");
    clearNode(container);
    var monitors = data && Array.isArray(data.monitors) ? data.monitors : [];
    if (monitors.length === 0) {
      setStatus("monitors-msg", true, "No monitors configured on this account.");
      return;
    }
    setStatus("monitors-msg", true, "Loaded " + monitors.length + " monitor(s).");
    for (var i = 0; i < monitors.length; i++) {
      var mon = monitors[i] || {};
      var monId = String(mon.monitor_id || mon.id || "");
      var card = document.createElement("div");
      card.className = "result-item";

      var titleEl = document.createElement("div");
      titleEl.className = "result-title";
      titleEl.textContent = String(mon.name || monId);

      var metaEl = document.createElement("div");
      metaEl.className = "result-meta";
      metaEl.textContent = monId + " | " + (mon.active ? "Active" : "Paused");

      var runBtn = document.createElement("button");
      runBtn.type = "button";
      runBtn.className = "secondary";
      runBtn.textContent = "Run Now";
      runBtn.addEventListener("click", (function (id) {
        return async function () {
          try {
            setStatus("monitors-msg", true, "Triggering monitor " + id + "...");
            await ApiClayExcel.runMonitor(id);
            setStatus("monitors-msg", true, "Monitor " + id + " ran.");
          } catch (err) {
            setStatus("monitors-msg", false, err && err.message ? err.message : String(err));
          }
        };
      })(monId));

      card.appendChild(titleEl);
      card.appendChild(metaEl);
      card.appendChild(runBtn);
      container.appendChild(card);
    }
  }

  function renderClientApps(data) {
    var container = document.getElementById("apps-list");
    clearNode(container);
    var apps = data && Array.isArray(data.apps) ? data.apps : [];
    if (apps.length === 0) {
      setStatus("apps-msg", true, "No Client Apps found on this account.");
      return;
    }
    setStatus("apps-msg", true, "Loaded " + apps.length + " Client App(s) (0 credits).");
    for (var i = 0; i < apps.length; i++) {
      var app = apps[i] || {};
      var card = document.createElement("div");
      card.className = "result-item";

      var titleEl = document.createElement("div");
      titleEl.className = "result-title";
      titleEl.textContent = String(app.name || app.app_id || "") + " (" + String(app.platform || "web") + ")";

      var metaEl = document.createElement("div");
      metaEl.className = "result-meta";
      metaEl.textContent = String(app.app_id || "") + " | " + (app.paused ? "Paused" : "Active");

      var toggleBtn = document.createElement("button");
      toggleBtn.type = "button";
      toggleBtn.className = "secondary";
      toggleBtn.textContent = app.paused ? "Resume" : "Pause";
      toggleBtn.addEventListener("click", (function (targetId, nextPaused) {
        return async function () {
          try {
            setStatus("apps-msg", true, "Updating " + targetId + "...");
            await ApiClayExcel.updateClientApp({ appId: targetId, paused: nextPaused });
            var updated = await ApiClayExcel.listClientApps({});
            renderClientApps(updated);
          } catch (err) {
            setStatus("apps-msg", false, err && err.message ? err.message : String(err));
          }
        };
      })(String(app.app_id || ""), !app.paused));

      card.appendChild(titleEl);
      card.appendChild(metaEl);
      card.appendChild(toggleBtn);
      container.appendChild(card);
    }
  }

  async function runWebsetFromSelection() {
    if (typeof Excel === "undefined" || typeof Excel.run !== "function") {
      setStatus("webset-msg", false, "Open this taskpane inside Microsoft Excel to enrich selected cells.");
      return;
    }
    setStatus("webset-msg", true, "Reading selection and creating Webset job...");
    var inputValues = [];
    await Excel.run(async function (context) {
      var range = context.workbook.getSelectedRange();
      range.load("values");
      await context.sync();
      for (var i = 0; i < range.values.length; i++) {
        inputValues.push(range.values[i][0]);
      }
    });

    var capRaw = document.getElementById("webset-cap").value;
    var summary = await ApiClayExcel.enrichValuesWithWebset({
      values: inputValues,
      mode: document.getElementById("webset-mode").value,
      route: document.getElementById("webset-route").value,
      paramName: document.getElementById("webset-param").value,
      fieldPath: document.getElementById("webset-field").value,
      maxCostCredits: capRaw ? Number(capRaw) : "",
    });

    if (summary.websetId) {
      activeWebsetId = summary.websetId;
      document.getElementById("webset-controls").style.display = "flex";
    }
    if (summary.outputs && summary.outputs.length > 0 && summary.processed > 0) {
      await Excel.run(async function (context) {
        var range = context.workbook.getSelectedRange();
        var outRange = range.getOffsetRange(0, 1);
        outRange.values = summary.outputs.map(function (v) { return [v]; });
        await context.sync();
      });
    }
    setStatus("webset-msg", summary.failed === 0, "Webset " + summary.websetId + " (" + summary.status + "): " + summary.succeeded + " succeeded, " + summary.failed + " failed, " + summary.skipped + " skipped.");
    refreshAccountOverview();
  }

  function bindEvents() {
    document.getElementById("save-key").addEventListener("click", async function () {
      try {
        var input = document.getElementById("api-key");
        await ApiClayExcel.setApiKey(input.value);
        input.value = "";
        await refreshStatus();
        setStatus("key-msg", true, "API key saved to Office storage.");
      } catch (err) {
        setStatus("key-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("clear-key").addEventListener("click", async function () {
      try {
        await ApiClayExcel.clearApiKey();
        await refreshStatus();
        setStatus("key-msg", true, "API key removed.");
      } catch (err) {
        setStatus("key-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("save-proxy").addEventListener("click", async function () {
      try {
        await ApiClayExcel.setProxyConfig(document.getElementById("proxy-json").value);
        await refreshStatus();
        setStatus("proxy-msg", true, "Proxy configuration saved.");
      } catch (err) {
        setStatus("proxy-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("clear-cache").addEventListener("click", async function () {
      ApiClayExcel.clearCache();
      await refreshStatus();
      setStatus("proxy-msg", true, "Formula cache cleared.");
    });

    document.getElementById("search-btn").addEventListener("click", async function () {
      try {
        var query = document.getElementById("search-query").value;
        setStatus("search-msg", true, "Searching ApiClay marketplace...");
        var rows = await ApiClayExcel.search(query, 10);
        renderSearchResults(rows);
      } catch (err) {
        setStatus("search-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("run-webset-btn").addEventListener("click", function () {
      runWebsetFromSelection().catch(function (err) {
        setStatus("webset-msg", false, err && err.message ? err.message : String(err));
      });
    });

    function wireWebsetAction(btnId, act) {
      document.getElementById(btnId).addEventListener("click", async function () {
        if (!activeWebsetId) return;
        try {
          await ApiClayExcel.controlWebset(activeWebsetId, act, {});
          setStatus("webset-msg", true, "Webset " + activeWebsetId + ": " + act + " sent.");
        } catch (err) {
          setStatus("webset-msg", false, err && err.message ? err.message : String(err));
        }
      });
    }
    wireWebsetAction("pause-webset-btn", "pause");
    wireWebsetAction("resume-webset-btn", "resume");
    wireWebsetAction("cancel-webset-btn", "cancel");

    document.getElementById("export-webset-btn").addEventListener("click", async function () {
      if (!activeWebsetId) return;
      try {
        var res = await ApiClayExcel.exportWebsetCsv(activeWebsetId);
        setStatus("webset-msg", true, res && res.url ? ("CSV download URL: " + res.url) : "Export is still building; retry shortly.");
      } catch (err) {
        setStatus("webset-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("load-monitors-btn").addEventListener("click", async function () {
      try {
        setStatus("monitors-msg", true, "Loading monitors...");
        var data = await ApiClayExcel.listMonitors();
        renderMonitors(data);
      } catch (err) {
        setStatus("monitors-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("load-apps-btn").addEventListener("click", async function () {
      try {
        setStatus("apps-msg", true, "Loading Client Apps...");
        var data = await ApiClayExcel.listClientApps({});
        renderClientApps(data);
      } catch (err) {
        setStatus("apps-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("insert-apps-btn").addEventListener("click", function () {
      insertFormulaIntoSelectedCell("=APICLAY.CLIENTAPPS()", "apps-msg").catch(function (err) {
        setStatus("apps-msg", false, err && err.message ? err.message : String(err));
      });
    });
  }

  function boot() {
    bindEvents();
    refreshStatus().catch(function (err) {
      setStatus("key-msg", false, err && err.message ? err.message : String(err));
    });
  }

  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(boot);
  } else if (typeof document !== "undefined") {
    document.addEventListener("DOMContentLoaded", boot);
  }
})();

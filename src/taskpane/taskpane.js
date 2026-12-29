/* global Office, Excel, ApiClayExcel */
/**
 * ApiClay Excel Task Pane controller (runs inside SharedRuntime alongside functions.js).
 */
(function () {
  "use strict";

  var activeWebsetId = "";
  var lastWebsetRun = null;

  function setActiveWebsetId(id) {
    activeWebsetId = String(id || "").trim();
    var idInput = document.getElementById("webset-id-input");
    if (idInput && idInput.value.trim() !== activeWebsetId) {
      idInput.value = activeWebsetId;
    }
    var controls = document.getElementById("webset-controls");
    if (controls) {
      controls.style.display = activeWebsetId ? "flex" : "none";
    }
  }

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

  function toggleWebsetModeFields(mode) {
    var isExtract = mode === "extract";
    var routeBox = document.getElementById("webset-route-fields");
    var extractBox = document.getElementById("webset-extract-fields");
    if (routeBox) routeBox.style.display = isExtract ? "none" : "block";
    if (extractBox) extractBox.style.display = isExtract ? "block" : "none";
  }

  function toggleProxyModeFields(mode) {
    var isOwn = mode === "own";
    var apiBox = document.getElementById("proxy-apiclay-fields");
    var ownBox = document.getElementById("proxy-own-fields");
    if (apiBox) apiBox.style.display = isOwn ? "none" : "block";
    if (ownBox) ownBox.style.display = isOwn ? "block" : "none";
  }

  function applyProxySummary(summary) {
    if (!summary) return;
    var mode = summary.mode === "own" ? "own" : "apiclay";
    var modeEl = document.getElementById("proxy-mode");
    if (modeEl) modeEl.value = mode;
    toggleProxyModeFields(mode);
    if (mode === "own") {
      document.getElementById("proxy-host").value = summary.hostname || "";
      document.getElementById("proxy-user").value = summary.username || "";
      document.getElementById("proxy-pass").value = "";
      var clearPassEl = document.getElementById("proxy-clear-pass");
      if (clearPassEl) clearPassEl.checked = false;
      var hintEl = document.getElementById("proxy-pass-hint");
      if (hintEl) {
        hintEl.textContent = summary.passwordSet
          ? "A proxy password is saved locally. Leave blank to keep it for the same host."
          : "Stored locally in Office storage and never shown back.";
      }
    } else {
      var poolEl = document.getElementById("proxy-pool");
      var poolVal = summary.poolType || "residential";
      if (poolEl) {
        var exists = false;
        for (var i = 0; i < poolEl.options.length; i++) {
          if (poolEl.options[i].value === poolVal) { exists = true; break; }
        }
        if (!exists) {
          var opt = document.createElement("option");
          opt.value = poolVal;
          opt.textContent = poolVal;
          poolEl.appendChild(opt);
        }
        poolEl.value = poolVal;
      }
      document.getElementById("proxy-country").value = summary.country || "US";
      document.getElementById("proxy-cap").value = String(summary.capBytes || 2000000);
    }
  }

  function formatShortIso(epochSeconds) {
    var iso = ApiClayExcel.formatIsoTimestamp(epochSeconds);
    return iso ? iso.replace("T", " ").slice(0, 16) + " UTC" : "never";
  }

  async function refreshStatus() {
    var status = await ApiClayExcel.getApiKeyStatus();
    var pill = document.getElementById("status-pill");
    var masked = document.getElementById("masked-key");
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
    if (status.proxySummary) {
      applyProxySummary(status.proxySummary);
    }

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

      var lastRun = mon.state && mon.state.last_run_at ? formatShortIso(mon.state.last_run_at) : "never";
      var metaEl = document.createElement("div");
      metaEl.className = "result-meta";
      metaEl.textContent = monId + " | " + (mon.active ? "Active" : "Paused") + " | Last run: " + lastRun;

      var btnRow = document.createElement("div");
      btnRow.className = "row";

      var runBtn = document.createElement("button");
      runBtn.type = "button";
      runBtn.className = "secondary";
      runBtn.textContent = "Run Now";
      runBtn.addEventListener("click", (function (id) {
        return async function () {
          try {
            setStatus("monitors-msg", true, "Running monitor " + id + "...");
            await ApiClayExcel.runMonitor(id);
            setStatus("monitors-msg", true, "Monitor " + id + " ran.");
            var refreshed = await ApiClayExcel.listMonitors();
            renderMonitors(refreshed);
          } catch (err) {
            setStatus("monitors-msg", false, err && err.message ? err.message : String(err));
          }
        };
      })(monId));

      var toggleBtn = document.createElement("button");
      toggleBtn.type = "button";
      toggleBtn.className = "secondary";
      toggleBtn.textContent = mon.active ? "Pause" : "Resume";
      toggleBtn.addEventListener("click", (function (id, nextActive) {
        return async function () {
          try {
            setStatus("monitors-msg", true, (nextActive ? "Resuming " : "Pausing ") + id + "...");
            await ApiClayExcel.setMonitorActive(id, nextActive);
            var refreshed = await ApiClayExcel.listMonitors();
            renderMonitors(refreshed);
            setStatus("monitors-msg", true, (nextActive ? "Resumed " : "Paused ") + id + ".");
          } catch (err) {
            setStatus("monitors-msg", false, err && err.message ? err.message : String(err));
          }
        };
      })(monId, !mon.active));

      btnRow.appendChild(runBtn);
      btnRow.appendChild(toggleBtn);
      card.appendChild(titleEl);
      card.appendChild(metaEl);
      card.appendChild(btnRow);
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

  async function writeWebsetOutputsToTarget(targetCtx, summary) {
    if (!targetCtx || !targetCtx.sheetName || !targetCtx.address) return 0;
    if (!summary || !Array.isArray(summary.outputs) || summary.outputs.length === 0) return 0;
    var writtenFlags = Array.isArray(summary.written) ? summary.written : [];
    var wroteCount = 0;
    for (var w = 0; w < writtenFlags.length; w++) {
      if (writtenFlags[w]) wroteCount++;
    }
    if (wroteCount === 0) return 0;

    var rawAddr = String(targetCtx.address || "");
    var bangIdx = rawAddr.lastIndexOf("!");
    var localAddr = bangIdx >= 0 ? rawAddr.slice(bangIdx + 1) : rawAddr;
    if (!localAddr) return 0;

    await Excel.run(async function (context) {
      var sheet = context.workbook.worksheets.getItem(targetCtx.sheetName);
      var outRange = sheet.getRange(localAddr).getColumn(0).getOffsetRange(0, 1);
      outRange.load("values");
      await context.sync();

      var existingVals = Array.isArray(outRange.values) ? outRange.values : [];
      var merged = [];
      for (var i = 0; i < summary.outputs.length; i++) {
        if (writtenFlags[i]) {
          merged.push([summary.outputs[i]]);
        } else {
          var prevVal = existingVals[i] && existingVals[i].length > 0 ? existingVals[i][0] : "";
          merged.push([prevVal]);
        }
      }
      outRange.values = merged;
      await context.sync();
    });
    return wroteCount;
  }

  async function runWebsetFromSelection() {
    if (typeof Excel === "undefined" || typeof Excel.run !== "function") {
      setStatus("webset-msg", false, "Open this taskpane inside Microsoft Excel to enrich selected cells.");
      return;
    }
    setStatus("webset-msg", true, "Reading selection and creating Webset job...");
    var inputValues = [];
    var existingOutputs = [];
    var capturedSheetName = "";
    var capturedAddress = "";
    await Excel.run(async function (context) {
      var range = context.workbook.getSelectedRange();
      var inputCol = range.getColumn(0);
      var outCol = inputCol.getOffsetRange(0, 1);
      inputCol.load(["values", "address"]);
      inputCol.worksheet.load("name");
      outCol.load("values");
      await context.sync();
      capturedSheetName = inputCol.worksheet.name;
      capturedAddress = inputCol.address;
      for (var i = 0; i < inputCol.values.length; i++) {
        inputValues.push(inputCol.values[i][0]);
        existingOutputs.push(outCol.values && outCol.values[i] ? outCol.values[i][0] : "");
      }
    });

    var capRaw = document.getElementById("webset-cap").value;
    var mode = document.getElementById("webset-mode").value;
    var fieldPath = document.getElementById("webset-field").value;
    var summary = await ApiClayExcel.enrichValuesWithWebset({
      values: inputValues,
      existingOutputs: existingOutputs,
      mode: mode,
      route: document.getElementById("webset-route").value,
      paramName: document.getElementById("webset-param").value,
      fieldPath: fieldPath,
      format: document.getElementById("webset-format").value,
      renderMode: document.getElementById("webset-render").value,
      maxCostCredits: capRaw ? Number(capRaw) : "",
    });

    if (summary.websetId) {
      setActiveWebsetId(summary.websetId);
      lastWebsetRun = {
        websetId: summary.websetId,
        sheetName: capturedSheetName,
        address: capturedAddress,
        rowCount: inputValues.length,
        valueIndices: summary.valueIndices || [],
        mode: mode,
        fieldPath: fieldPath,
      };
    }
    var wroteCount = await writeWebsetOutputsToTarget(lastWebsetRun, summary);
    var spendPart = summary.spentCredits !== undefined ? (" | Credits spent: " + summary.spentCredits) : "";
    var tailNote = wroteCount === 0 && (summary.status === "running" || summary.status === "queued")
      ? " Still running in background; click Check Status / Write Completed Rows once finished."
      : "";
    setStatus("webset-msg", summary.failed === 0, "Webset " + summary.websetId + " (" + summary.status + "): " + summary.succeeded + " succeeded, " + summary.failed + " failed, " + summary.skipped + " skipped" + spendPart + "." + tailNote);
    refreshAccountOverview();
  }

  async function checkAndWriteWebset() {
    var idInput = document.getElementById("webset-id-input");
    var targetId = String((idInput && idInput.value) || activeWebsetId || "").trim();
    if (!targetId) {
      setStatus("webset-msg", false, "Enter or run a Webset ID first.");
      return;
    }
    setActiveWebsetId(targetId);
    setStatus("webset-msg", true, "Checking status for Webset " + targetId + "...");
    var hasMatchingTarget = lastWebsetRun && lastWebsetRun.websetId === targetId;
    var summary;
    var wroteCount = 0;
    if (hasMatchingTarget) {
      summary = await ApiClayExcel.fetchWebsetCompletedRows({
        websetId: targetId,
        mode: lastWebsetRun.mode,
        fieldPath: lastWebsetRun.fieldPath,
        rowCount: lastWebsetRun.rowCount,
        valueIndices: lastWebsetRun.valueIndices,
      });
      if (typeof Excel !== "undefined" && typeof Excel.run === "function") {
        wroteCount = await writeWebsetOutputsToTarget(lastWebsetRun, summary);
      }
    } else {
      var polled = await ApiClayExcel.getWebsetStatus(targetId);
      var detail = (polled && polled.webset) || polled || {};
      var counts = detail.counts || {};
      var okCount = counts.ok !== undefined ? counts.ok : (counts.succeeded || 0);
      summary = {
        websetId: targetId,
        status: String(detail.status || "running"),
        processed: Number(counts.done !== undefined ? counts.done : (Number(okCount) + Number(counts.failed || 0) + Number(counts.skipped || 0))),
        succeeded: Number(okCount || 0),
        failed: Number(counts.failed || 0),
        skipped: Number(counts.skipped || 0),
        spentCredits: detail.spent_credits !== undefined ? detail.spent_credits : 0,
      };
    }
    var msg = "Webset " + targetId + " (" + summary.status + "): " + summary.succeeded + " succeeded, " + summary.failed + " failed, " + summary.skipped + " skipped";
    if (wroteCount > 0) {
      msg += " | Wrote " + wroteCount + " row(s) to " + lastWebsetRun.sheetName + ".";
    } else if (!hasMatchingTarget) {
      msg += ". Use Export CSV or Export JSONL to download all results.";
    }
    setStatus("webset-msg", summary.failed === 0, msg);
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

    document.getElementById("webset-mode").addEventListener("change", function (ev) {
      toggleWebsetModeFields(ev.target.value);
    });

    document.getElementById("proxy-mode").addEventListener("change", function (ev) {
      toggleProxyModeFields(ev.target.value);
    });

    document.getElementById("save-proxy").addEventListener("click", async function () {
      try {
        var mode = document.getElementById("proxy-mode").value;
        var clearPassEl = document.getElementById("proxy-clear-pass");
        var opts = mode === "own"
          ? {
              mode: "own",
              hostname: document.getElementById("proxy-host").value,
              username: document.getElementById("proxy-user").value,
              password: document.getElementById("proxy-pass").value,
              clearPassword: Boolean(clearPassEl && clearPassEl.checked),
            }
          : {
              mode: "apiclay",
              poolType: document.getElementById("proxy-pool").value,
              country: document.getElementById("proxy-country").value,
              capBytes: document.getElementById("proxy-cap").value,
            };
        await ApiClayExcel.saveProxySettings(opts);
        await refreshStatus();
        setStatus("proxy-msg", true, "Proxy settings saved.");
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

    document.getElementById("webset-id-input").addEventListener("input", function (ev) {
      setActiveWebsetId(ev.target.value);
    });

    document.getElementById("check-webset-btn").addEventListener("click", function () {
      checkAndWriteWebset().catch(function (err) {
        setStatus("webset-msg", false, err && err.message ? err.message : String(err));
      });
    });

    function wireWebsetAction(btnId, act) {
      document.getElementById(btnId).addEventListener("click", async function () {
        var targetId = String(document.getElementById("webset-id-input").value || activeWebsetId || "").trim();
        if (!targetId) return;
        if (act === "cancel" && typeof window !== "undefined" && typeof window.confirm === "function") {
          if (!window.confirm("Cancel Webset " + targetId + "? Pending rows will be skipped and this cannot be undone.")) {
            return;
          }
        }
        try {
          var bodyObj = {};
          if (act === "resume") {
            var capVal = document.getElementById("webset-cap").value;
            if (capVal && String(capVal).trim() !== "") {
              bodyObj.maxCostCredits = Number(capVal);
            }
          }
          await ApiClayExcel.controlWebset(targetId, act, bodyObj);
          setStatus("webset-msg", true, "Webset " + targetId + ": " + act + " sent.");
        } catch (err) {
          setStatus("webset-msg", false, err && err.message ? err.message : String(err));
        }
      });
    }
    wireWebsetAction("pause-webset-btn", "pause");
    wireWebsetAction("resume-webset-btn", "resume");
    wireWebsetAction("cancel-webset-btn", "cancel");

    document.getElementById("export-webset-btn").addEventListener("click", async function () {
      var targetId = String(document.getElementById("webset-id-input").value || activeWebsetId || "").trim();
      if (!targetId) return;
      try {
        var res = await ApiClayExcel.exportWebsetCsv(targetId);
        setStatus("webset-msg", true, res && res.url ? ("CSV download URL: " + res.url) : "Export is still building; retry shortly.");
      } catch (err) {
        setStatus("webset-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("export-webset-jsonl-btn").addEventListener("click", async function () {
      var targetId = String(document.getElementById("webset-id-input").value || activeWebsetId || "").trim();
      if (!targetId) return;
      try {
        var res = await ApiClayExcel.exportWebsetJsonl(targetId);
        setStatus("webset-msg", true, res && res.url ? ("JSONL download URL: " + res.url) : "Export is still building; retry shortly.");
      } catch (err) {
        setStatus("webset-msg", false, err && err.message ? err.message : String(err));
      }
    });

    document.getElementById("delete-webset-btn").addEventListener("click", async function () {
      var targetId = String(document.getElementById("webset-id-input").value || activeWebsetId || "").trim();
      if (!targetId) return;
      if (typeof window !== "undefined" && typeof window.confirm === "function") {
        if (!window.confirm("Delete Webset " + targetId + "? Stored rows will be permanently removed and this cannot be undone.")) {
          return;
        }
      }
      try {
        await ApiClayExcel.deleteWebset(targetId);
        if (lastWebsetRun && lastWebsetRun.websetId === targetId) lastWebsetRun = null;
        setActiveWebsetId("");
        setStatus("webset-msg", true, "Webset " + targetId + " deleted.");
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

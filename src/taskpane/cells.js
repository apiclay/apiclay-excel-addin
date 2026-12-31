/* global Excel */
/**
 * Everything that the task pane does with cells: formulas, lists, jobs, web pages and price columns.
 * The screen is in tools.js, and the calls to ApiClay are in functions.js.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory;
  else root.ApiClayCells = factory(root.ApiClayExcel, root.ApiClayProduct);
})(typeof globalThis !== "undefined" ? globalThis : this, function (api, products) {
  "use strict";

  var MAX_JOB_ROWS = 10000;
  var MAX_JOB_CELL_CHARS = 2000;
  var MAX_REMEMBERED_JOBS = 10;
  var ROWS_PAGE = 500;
  var MONITOR_INTERVALS = [300, 900, 3600, 21600, 86400, 604800];
  var PAGE_JOB_FORMATS = ["markdown", "text", "json", "semantic_tree", "links", "xhr_json"];
  // The places of the jobs are saved in the workbook. They hold no key and no cell content.
  var JOBS_SETTING = "ApiClayJobs";
  // Excel takes a limited amount of data in one step, so long results are written in groups.
  var WRITE_ROWS = 1000;
  var WRITE_CHARS = 1000000;

  // -- Cells ----------------------------------------------------------------

  /** Runs one piece of work in the workbook. It waits when somebody is typing in a cell. */
  async function work(job) {
    if (typeof Excel === "undefined" || typeof Excel.run !== "function") {
      throw new Error("Open this panel in Microsoft Excel.");
    }
    return Excel.run({ delayForCellEdit: true }, job);
  }

  function columnLetter(column) {
    var out = "";
    for (var n = column; n > 0; n = Math.floor((n - 1) / 26)) {
      out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
    }
    return out;
  }

  function columnNumber(letter) {
    var text = String(letter || "").trim().toUpperCase();
    if (!/^[A-Z]{1,3}$/.test(text)) throw new Error("Choose a column, such as B.");
    var out = 0;
    for (var i = 0; i < text.length; i++) out = out * 26 + text.charCodeAt(i) - 64;
    return out;
  }

  function isBlank(value) {
    return value === "" || value === null || value === undefined;
  }

  function toCell(value) {
    return api.asPlainCellText(api.formatScalar(value));
  }

  /** Rows and columns start at 1 here, as people read them. */
  function area(sheet, row, column, rows, columns) {
    return sheet.getRangeByIndexes(row - 1, column - 1, rows, columns);
  }

  /** The active sheet, its last row and column with data, and the selection. */
  async function readPlace(context) {
    var sheet = context.workbook.worksheets.getActiveWorksheet();
    var used = sheet.getUsedRangeOrNullObject(true);
    var selected = context.workbook.getSelectedRange();
    sheet.load("name");
    used.load("rowIndex,columnIndex,rowCount,columnCount");
    selected.load("rowIndex,columnIndex,rowCount,columnCount");
    await context.sync();
    return {
      sheet: sheet,
      name: sheet.name,
      lastRow: used.isNullObject ? 0 : used.rowIndex + used.rowCount,
      lastColumn: used.isNullObject ? 0 : used.columnIndex + used.columnCount,
      row: selected.rowIndex + 1,
      column: selected.columnIndex + 1,
      rows: selected.rowCount
    };
  }

  /** How many cells of an area hold something. A formula counts, also when it shows nothing now. */
  async function filledIn(context, range) {
    range.load("formulas");
    await context.sync();
    return range.formulas.reduce(function (sum, line) {
      return sum + line.filter(function (cell) { return !isBlank(cell); }).length;
    }, 0);
  }

  /** Writes blocks of { row, lines } in groups that are not too large for one step. */
  async function writeBlocks(context, sheet, column, blocks) {
    var rows = 0;
    var chars = 0;
    for (var b = 0; b < blocks.length; b++) {
      var lines = blocks[b].lines;
      var start = 0;
      for (var i = 0; i < lines.length; i++) {
        rows++;
        chars += JSON.stringify(lines[i]).length;
        var full = rows >= WRITE_ROWS || chars >= WRITE_CHARS;
        if (!full && i < lines.length - 1) continue;
        area(sheet, blocks[b].row + start, column, i + 1 - start, lines[i].length).values = lines.slice(start, i + 1);
        start = i + 1;
        if (full) {
          await context.sync();
          rows = chars = 0;
        }
      }
    }
    await context.sync();
  }

  /** Writes names above the results when that header row is still empty. */
  async function writeLabels(context, sheet, firstRow, column, labels) {
    if (firstRow !== 2) return;
    var header = area(sheet, 1, column, 1, labels.length);
    if (await filledIn(context, header)) return;
    header.values = [labels.map(toCell)];
    await context.sync();
  }

  /** The columns with their names, and what is selected now. */
  function getSheetPlace() {
    return work(async function (context) {
      var place = await readPlace(context);
      var names = [];
      if (place.lastColumn) {
        var header = area(place.sheet, 1, 1, 1, place.lastColumn);
        header.load("values");
        await context.sync();
        names = header.values[0];
      }
      return {
        columns: names.map(function (name, i) { return { letter: columnLetter(i + 1), name: String(name).slice(0, 60) }; })
      };
    });
  }

  // -- Inputs of a route ----------------------------------------------------

  /** Excel keeps a date as a number, and only the format of the cell tells that it is a date. */
  function isDateFormat(format) {
    var plain = String(format || "").replace(/"[^"]*"|\\.|\[[^\]]*\]/g, "");
    return /[dy]/i.test(plain) || /mmm/i.test(plain);
  }

  /** The value of a cell for an API. Cells with an Excel error count as empty. */
  function cellInput(value, format) {
    if (typeof value === "number" && isDateFormat(format)) {
      var iso = new Date(Math.round((value - 25569) * 86400) * 1000).toISOString();
      return value % 1 ? iso.slice(0, 19) : iso.slice(0, 10);
    }
    if (typeof value !== "string") return value;
    return /^#[A-Z][A-Z0-9_\/]*[!?]?$/.test(value) ? "" : value.trim();
  }

  /** Reads columns of some rows. The answer has one entry for each column number. */
  async function readColumns(context, sheet, first, count, columns) {
    var ranges = {};
    columns.forEach(function (column) {
      ranges[column] = area(sheet, first, column, count, 1);
      ranges[column].load("values,numberFormat");
    });
    await context.sync();
    var out = {};
    columns.forEach(function (column) {
      var range = ranges[column];
      out[column] = range.values.map(function (line, r) { return cellInput(line[0], range.numberFormat[r][0]); });
    });
    return out;
  }

  /** A query holds only text. A POST body keeps numbers, true/false, lists and objects. */
  function typedInput(value, type, isBody) {
    if (isBlank(value)) return "";
    if (!isBody) return String(value);
    var kind = String(type || "").toLowerCase();
    if (/^(number|integer|int|float|double)/.test(kind) && typeof value === "string" && isFinite(Number(value))) return Number(value);
    if (/^bool/.test(kind) && /^(true|false)$/i.test(String(value))) return String(value).toLowerCase() === "true";
    if (/^(array|object|list|json)/.test(kind) && typeof value === "string") {
      try {
        return JSON.parse(value);
      } catch (_) {
        throw new Error("This input must be JSON, such as [\"a\", \"b\"]: " + value.slice(0, 60));
      }
    }
    return kind.indexOf("string") === 0 ? String(value) : value;
  }

  /** Checks the form: vendor, path, method and one entry for each input. */
  function readForm(form) {
    var route = api.normalizeRoute(form.route);
    if (form.method !== "GET" && form.method !== "POST") {
      throw new Error("Only GET and POST routes work here.");
    }
    var inputs = form.inputs.map(function (one) {
      return {
        name: one.name,
        type: one.type,
        required: Boolean(one.required) || route.indexOf("{" + one.name + "}") !== -1,
        column: one.column ? columnNumber(one.column) : 0,
        value: isBlank(one.value) ? "" : one.value
      };
    });
    inputs.forEach(function (one) {
      if (one.required && !one.column && isBlank(one.value)) throw new Error("Fill in \"" + one.name + "\".");
    });
    (route.match(/\{[^{}]*\}/g) || []).forEach(function (part) {
      if (!inputs.some(function (one) { return "{" + one.name + "}" === part; })) {
        throw new Error("Fill in " + part + ". It is a part of the address.");
      }
    });
    return { route: route, method: form.method, inputs: inputs };
  }

  function columnsOf(call) {
    return call.inputs.map(function (one) { return one.column; }).filter(Boolean);
  }

  /** The rows that the form's choice means: the selected rows, or all below the header. */
  function chosenRows(place, choice) {
    var first = 2;
    var last = place.lastRow;
    if (choice === "selected") {
      first = Math.max(2, place.row);
      last = Math.min(last, place.row + place.rows - 1);
    }
    if (last < first) throw new Error("There are no rows with data below the header.");
    return { first: first, count: last - first + 1 };
  }

  function splitRoute(route) {
    var slash = route.indexOf("/");
    return { vendor: route.slice(0, slash), path: "/" + api.routeAddress(route.slice(slash + 1)) };
  }

  // -- One answer -----------------------------------------------------------

  /** Calls the route once. Uses credits, unless the same GET answer is still remembered. */
  async function getOneAnswer(form) {
    var call = readForm(form);
    var columns = columnsOf(call);
    var rowNumber = 0;
    var cells = {};
    if (columns.length) {
      await work(async function (context) {
        var place = await readPlace(context);
        rowNumber = chosenRows(place, form.rows).first;
        cells = await readColumns(context, place.sheet, rowNumber, 1, columns);
      });
    }
    var values = {};
    call.inputs.forEach(function (one) {
      var raw = one.column ? cells[one.column][0] : one.value;
      if (isBlank(raw)) {
        if (one.required) throw new Error("\"" + one.name + "\" is empty in row " + rowNumber + ".");
        return;
      }
      values[one.name] = typedInput(raw, one.type, call.method === "POST");
    });
    var got = await api.callRoute(call.route, values, call.method);
    if (got.notice) throw new Error(got.notice);
    return { data: got.value, saved: got.saved === true, row: rowNumber };
  }

  // -- Formula --------------------------------------------------------------

  /** Text in a formula. Excel takes at most 255 characters in one piece, so long text is joined with "&". */
  function formulaText(text) {
    var pieces = String(text).match(/[\s\S]{1,250}/g) || [""];
    return pieces.map(function (piece) { return "\"" + piece.replace(/"/g, "\"\"") + "\""; }).join("&");
  }

  /** The formula part that puts a cell into JSON text: backslash, quote and line end are escaped. */
  function cellAsJsonText(ref) {
    return "SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(" + ref + ",\"\\\",\"\\\\\"),\"\"\"\",\"\\\"\"\"),CHAR(10),\"\\n\")";
  }

  /** `dates` lists the columns that hold a date in this row. */
  function buildFormula(form, fieldPath, row, dates) {
    var call = readForm(form);
    if (call.method !== "GET") {
      throw new Error("A formula can only use GET routes. Use \"Fill many rows\" for this one.");
    }
    var json = [];
    var pending = "{";
    var needed = [];
    var isFirst = true;
    function cellText(one, ref) {
      if ((dates || []).indexOf(one.column) >= 0) {
        return "YEAR(" + ref + ")&\"-\"&RIGHT(\"0\"&MONTH(" + ref + "),2)&\"-\"&RIGHT(\"0\"&DAY(" + ref + "),2)";
      }
      // Excel turns 12.5 into "12,5" in many countries. An API needs the point.
      if (/^(number|float|double)/i.test(one.type || "")) return "SUBSTITUTE(" + ref + ",\",\",\".\")";
      return cellAsJsonText(ref);
    }
    call.inputs.forEach(function (one) {
      var ref = one.column ? columnLetter(one.column) + row : "";
      if (ref && one.required) needed.push(ref + "=\"\"");
      if (!ref && isBlank(one.value)) return;
      pending += (isFirst ? "" : ",") + JSON.stringify(one.name) + ":";
      isFirst = false;
      if (ref) {
        json.push(formulaText(pending + "\""), cellText(one, ref));
        pending = "\"";
      } else {
        pending += JSON.stringify(String(one.value));
      }
    });
    if (!isFirst) json.push(formulaText(pending + "}"));
    var args = [formulaText(call.route), json.length ? json.join("&") : "\"\""];
    if (fieldPath) args.push(formulaText(fieldPath));
    var formula = "APICLAY.CALL(" + args.join(",") + ")";
    if (needed.length) {
      formula = "IF(" + (needed.length > 1 ? "OR(" + needed.join(",") + ")" : needed[0]) + ",\"\"," + formula + ")";
    }
    if (formula.length > 8000) throw new Error("This formula is too long for Excel. Use \"Fill many rows\" instead.");
    return "=" + formula;
  }

  /** Writes formulas next to each other, from the selected cell to the right. */
  async function placeFormulas(context, place, formulas, replace) {
    var range = area(place.sheet, place.row, place.column, 1, formulas.length);
    var filled = await filledIn(context, range);
    if (filled && !replace) return { filled: filled };
    range.formulas = [formulas];
    await context.sync();
    return { cell: columnLetter(place.column) + place.row, count: formulas.length, formula: formulas[0] };
  }

  /** Writes one APICLAY.CALL formula for each chosen value. */
  function insertCallFormulas(form, fieldPaths, replace) {
    var paths = fieldPaths.length ? fieldPaths : [""];
    var columns = columnsOf(readForm(form));
    return work(async function (context) {
      var place = await readPlace(context);
      if (columns.length && place.row === 1) {
        throw new Error("Select a cell below the header. The formula uses values of its own row.");
      }
      columns.forEach(function (column) {
        if (column >= place.column && column < place.column + paths.length) {
          throw new Error("The formula would stand in column " + columnLetter(column) + ", which it also reads. Select a cell in another column.");
        }
      });
      var cells = columns.map(function (column) {
        var cell = area(place.sheet, place.row, column, 1, 1);
        cell.load("values,numberFormat");
        return cell;
      });
      await context.sync();
      var dates = columns.filter(function (_column, i) {
        return typeof cells[i].values[0][0] === "number" && isDateFormat(cells[i].numberFormat[0][0]);
      });
      return placeFormulas(context, place, paths.map(function (path) { return buildFormula(form, path, place.row, dates); }), replace);
    });
  }

  function insertFormula(formula, replace) {
    return work(async function (context) {
      return placeFormulas(context, await readPlace(context), [formula], replace);
    });
  }

  // -- Write a list ---------------------------------------------------------

  /** Table headers must be filled and different from each other. */
  function tableHeader(names) {
    var seen = {};
    return names.map(function (name) {
      var base = String(name).slice(0, 200) || "Value";
      var label = base;
      for (var n = 2; seen[label.toLowerCase()]; n++) label = base + " " + n;
      seen[label.toLowerCase()] = true;
      return toCell(label);
    });
  }

  /** Writes a list from the selected cell and makes it an Excel table, with a name that is still free. */
  function writeTable(header, rows, replace) {
    return work(async function (context) {
      var place = await readPlace(context);
      var range = area(place.sheet, place.row, place.column, rows.length + 1, header.length);
      var others = range.getTables(false);
      var tables = context.workbook.tables;
      others.load("items/name");
      tables.load("items/name");
      var filled = await filledIn(context, range);
      if (others.items.length) {
        throw new Error("The list would run into the table \"" + others.items[0].name + "\". Select a cell away from it.");
      }
      if (filled && !replace) return { filled: filled };
      await writeBlocks(context, place.sheet, place.column, [
        { row: place.row, lines: [tableHeader(header)].concat(rows.map(function (line) { return line.map(toCell); })) }
      ]);
      var names = tables.items.map(function (table) { return table.name.toLowerCase(); });
      var number = 1;
      while (names.indexOf("apiclaylist" + number) >= 0) number++;
      var table = tables.add(range, true);
      table.name = "ApiClayList" + number;
      await context.sync();
      return { cell: columnLetter(place.column) + place.row, rows: rows.length, table: "ApiClayList" + number };
    });
  }

  // -- Fill many rows -------------------------------------------------------

  function lastPathName(path) {
    var parts = String(path || "").split(/[.\[\]"']+/).filter(function (part) { return part && !/^\d+$/.test(part); });
    return parts.length ? parts[parts.length - 1] : "";
  }

  /** Reads the rows of the form and checks them, without any call. */
  async function planRows(context, form, fieldPaths) {
    var call = readForm(form);
    var columns = columnsOf(call);
    if (!columns.length) throw new Error("Take at least one input from a column. Every row needs its own value.");
    var place = await readPlace(context);
    var rows = chosenRows(place, form.rows);
    if (rows.count > MAX_JOB_ROWS) throw new Error("One job takes at most " + MAX_JOB_ROWS + " rows. Select fewer rows.");

    var names = {};
    call.inputs = call.inputs.filter(function (one) { return one.column || !isBlank(one.value); });
    call.inputs.forEach(function (one) {
      // ApiClay does not take a dot or a dollar sign in the name of a column.
      one.key = one.name.replace(/[.$]/g, "_");
      while (names[one.key]) one.key += "_";
      names[one.key] = true;
    });

    var cells = await readColumns(context, place.sheet, rows.first, rows.count, columns);
    var seeds = [];
    var offsets = [];
    for (var r = 0; r < rows.count; r++) {
      var seed = readSeed(call, cells, r, rows.first + r);
      if (!seed) continue;
      seeds.push(seed);
      offsets.push(r);
    }
    if (!seeds.length) throw new Error("The chosen columns are empty in these rows.");

    var paths = fieldPaths.length ? fieldPaths : [""];
    var targetCol = form.output ? columnNumber(form.output) : place.lastColumn + 1;
    columns.forEach(function (column) {
      if (column >= targetCol && column < targetCol + paths.length) {
        throw new Error("The results would replace column " + columnLetter(column) + ", which is an input. Choose another column.");
      }
    });
    return {
      call: call, sheet: place.sheet, sheetName: place.name, seeds: seeds, offsets: offsets, paths: paths,
      first: rows.first, count: rows.count, targetCol: targetCol, inputCols: columns, mark: await markOf(cells, columns),
      filled: await filledIn(context, area(place.sheet, rows.first, targetCol, rows.count, paths.length))
    };
  }

  /** The inputs of one row, or null when all its cells are empty. */
  function readSeed(call, cells, index, rowNumber) {
    var seed = {};
    var fromCells = 0;
    var missing = "";
    call.inputs.forEach(function (one) {
      var raw = one.column ? cells[one.column][index] : one.value;
      if (isBlank(raw)) {
        if (one.required) missing = missing || one.name;
        return;
      }
      if (one.column) fromCells++;
      var value = typedInput(raw, one.type, call.method === "POST");
      if (typeof value === "object") {
        throw new Error("\"" + one.name + "\" is a list or an object. A job can only send text, numbers and true/false.");
      }
      if (String(value).length > MAX_JOB_CELL_CHARS) {
        throw new Error("The value for \"" + one.name + "\" in row " + rowNumber + " is too long for a job.");
      }
      seed[one.key] = value;
    });
    if (!fromCells) return null;
    if (missing) throw new Error("\"" + missing + "\" is empty in row " + rowNumber + ".");
    return seed;
  }

  /** Free: how many rows, what they cost and where the results go. */
  async function checkRows(form, fieldPaths) {
    var plan = await work(function (context) { return planRows(context, form, fieldPaths); });
    var pricing = (await api.describeApi(plan.call.route.split("/")[0])).pricing || {};
    var each = pricing.credits_per_call !== undefined ? pricing.credits_per_call : pricing.cost_per_request;
    var price = isBlank(each) || !isFinite(Number(each)) ? null : Number(each);
    return {
      rows: plan.seeds.length,
      skipped: plan.count - plan.seeds.length,
      price: price,
      total: price === null ? null : Number((price * plan.seeds.length).toFixed(6)),
      from: columnLetter(plan.targetCol),
      to: columnLetter(plan.targetCol + plan.paths.length - 1),
      filled: plan.filled
    };
  }

  /** A short mark of the input cells, to notice that rows were moved while a job ran. */
  async function markOf(cells, columns) {
    var text = JSON.stringify(columns.map(function (column) { return cells[column].map(String); }));
    var hash = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text));
    return hex(new Uint8Array(hash).slice(0, 12));
  }

  function hex(bytes) {
    return Array.from(bytes, function (byte) { return ("0" + byte.toString(16)).slice(-2); }).join("");
  }

  function creditLimit(raw) {
    var limit = Number(String(isBlank(raw) ? "" : raw).replace(",", "."));
    if (!isFinite(limit) || limit <= 0) throw new Error("Set the most credits that this job may use.");
    return limit;
  }

  /** Row offsets as [start, count] pairs, because the rows of a job mostly stand together. */
  function toSpans(offsets) {
    var spans = [];
    offsets.forEach(function (offset) {
      var last = spans[spans.length - 1];
      if (last && offset === last[0] + last[1]) last[1]++;
      else spans.push([offset, 1]);
    });
    return spans;
  }

  function fromSpans(spans) {
    var offsets = [];
    spans.forEach(function (span) {
      for (var i = 0; i < span[1]; i++) offsets.push(span[0] + i);
    });
    return offsets;
  }

  async function startJob(body, job, offsets) {
    var created = await api.createWebset(body);
    var id = api.validateBridgeId(created.webset_id || (created.webset && created.webset.webset_id), "webset_id");
    await rememberJob(Object.assign({}, job, { id: id, spans: toSpans(offsets) }));
    return { id: id, rows: offsets.length };
  }

  /** Starts the job. Uses credits, never more than the limit. */
  async function startRows(form, fieldPaths, limit, replace) {
    var cap = creditLimit(limit);
    var plan = await work(function (context) { return planRows(context, form, fieldPaths); });
    if (plan.filled && !replace) return { filled: plan.filled };
    var to = splitRoute(plan.call.route);
    var started = await startJob({
      name: ("Excel: " + plan.call.route).slice(0, 80),
      kind: "route",
      rows: plan.seeds,
      target: { vendor: to.vendor, path: to.path, method: plan.call.method },
      mapping: plan.call.inputs.map(function (one) {
        return { column: one.key, target: plan.call.method === "POST" ? "body" : "query", name: one.name };
      }),
      max_cost_credits: cap
    }, {
      sheet: plan.sheetName, startRow: plan.first, numRows: plan.count, targetCol: plan.targetCol, mode: "route",
      fieldPaths: plan.paths, inputCols: plan.inputCols, mark: plan.mark
    }, plan.offsets);
    await work(function (context) {
      return writeLabels(context, context.workbook.worksheets.getItem(plan.sheetName), plan.first, plan.targetCol, plan.paths.map(function (path) {
        return lastPathName(path) || plan.call.route;
      }));
    }).catch(function () {
      // The job is running already. Only its header names are missing.
    });
    return started;
  }

  // -- Jobs -----------------------------------------------------------------

  async function readJobs(context) {
    var setting = context.workbook.settings.getItemOrNullObject(JOBS_SETTING);
    setting.load("value");
    await context.sync();
    try {
      var jobs = setting.isNullObject ? [] : JSON.parse(setting.value);
      return Array.isArray(jobs) ? jobs : [];
    } catch (_) {
      return [];
    }
  }

  function changeJobs(change) {
    return work(async function (context) {
      var jobs = change(await readJobs(context));
      context.workbook.settings.add(JOBS_SETTING, JSON.stringify(jobs.slice(-MAX_REMEMBERED_JOBS)));
      await context.sync();
    });
  }

  function rememberJob(job) {
    return changeJobs(function (jobs) {
      return jobs.filter(function (one) { return one.id !== job.id; }).concat(job);
    });
  }

  function forgetJob(id) {
    return changeJobs(function (jobs) { return jobs.filter(function (one) { return one.id !== id; }); });
  }

  function findJob(jobs, id) {
    return jobs.filter(function (one) { return one.id === id; })[0] || null;
  }

  function jobView(remote, jobs) {
    var counts = remote.counts || {};
    var own = findJob(jobs, String(remote.webset_id));
    return {
      id: String(remote.webset_id || ""),
      name: String(remote.name || ""),
      status: String(remote.status || ""),
      reason: String(remote.status_reason || ""),
      total: Number(counts.total || 0),
      done: Number(counts.done || 0),
      failed: Number(counts.failed || 0),
      spent: remote.spent_credits === undefined ? null : remote.spent_credits,
      here: Boolean(own),
      sheet: own ? own.sheet : "",
      written: Boolean(own && own.written)
    };
  }

  /** The last jobs of the account. Free. */
  async function listJobs() {
    var jobs = await work(readJobs);
    return ((await api.listWebsets()).websets || []).slice(0, 15).map(function (one) { return jobView(one, jobs); });
  }

  async function getRemoteJob(id) {
    var got = await api.getWebsetStatus(id);
    return got.webset || got;
  }

  async function getJob(id) {
    return jobView(await getRemoteJob(id), await work(readJobs));
  }

  async function countWaitingJobs() {
    return (await work(readJobs)).filter(function (job) { return !job.written; }).length;
  }

  async function deleteJob(id) {
    await api.deleteWebset(id);
    await forgetJob(id);
  }

  async function jobSheet(context, job) {
    var sheet = context.workbook.worksheets.getItemOrNullObject(job.sheet);
    sheet.load("name");
    await context.sync();
    if (sheet.isNullObject) throw new Error("The sheet \"" + job.sheet + "\" was not found. It may have been renamed or deleted.");
    return sheet;
  }

  /** Writes the finished rows of a job. Null when this workbook does not know the job. */
  async function writeJob(id, force) {
    var job = findJob(await work(readJobs), id);
    if (!job) return null;
    var summary = await api.fetchWebsetCompletedRows({
      websetId: id, mode: job.mode, fieldPaths: job.fieldPaths, rowCount: job.numRows, valueIndices: fromSpans(job.spans)
    });
    return writeSummary(job, summary, force);
  }

  async function writeSummary(job, summary, force) {
    var blocks = api.groupFinishedRows(summary.outputs, summary.written).map(function (block) {
      return { row: job.startRow + block.start, lines: block.values };
    });
    var moved = await work(async function (context) {
      var sheet = await jobSheet(context, job);
      if (!force) {
        var cells = await readColumns(context, sheet, job.startRow, job.numRows, job.inputCols);
        if (await markOf(cells, job.inputCols) !== job.mark) return true;
      }
      await writeBlocks(context, sheet, job.targetCol, blocks);
      return false;
    });
    if (moved) return { moved: true };
    var finished = ["done", "completed", "cancelled", "failed"].indexOf(summary.status) >= 0;
    if (finished) await rememberJob(Object.assign({}, job, { written: true }));
    var errorRow = summary.outputs.findIndex(function (cells, i) { return summary.written[i] && /^ERROR: /.test([].concat(cells)[0]); });
    return {
      status: summary.status,
      written: finished,
      wroteRows: summary.written.filter(Boolean).length,
      failed: summary.failed,
      firstError: errorRow < 0 ? "" : "row " + (job.startRow + errorRow) + ", " + [].concat(summary.outputs[errorRow])[0].slice(7)
    };
  }

  /** The place of a job that starts from the first column of the selection, with its results in the next column. */
  function readSelectedColumn() {
    return work(async function (context) {
      var place = await readPlace(context);
      var count = Math.min(place.rows, Math.max(1, place.lastRow - place.row + 1));
      var cells = await readColumns(context, place.sheet, place.row, count, [place.column]);
      return {
        values: cells[place.column],
        filled: await filledIn(context, area(place.sheet, place.row, place.column + 1, count, 1)),
        job: {
          sheet: place.name, startRow: place.row, numRows: count, targetCol: place.column + 1,
          inputCols: [place.column], mark: await markOf(cells, [place.column])
        }
      };
    });
  }

  async function rememberColumnJob(id, job, valueIndices) {
    var placed = Object.assign({}, job, { id: id, spans: toSpans(valueIndices) });
    await rememberJob(placed);
    return placed;
  }

  /** A new job for the rows that failed. They are the only ones that are paid again. */
  async function retryFailedRows(id) {
    var job = findJob(await work(readJobs), id);
    if (!job) throw new Error("This job was not started from this workbook, so its rows are not known.");
    var remote = await getRemoteJob(id);
    var places = fromSpans(job.spans);
    var seeds = [];
    var offsets = [];
    var offset = 0;
    while (offset < places.length) {
      var page = await api.getWebsetRows(id, offset, ROWS_PAGE);
      (page.rows || []).forEach(function (row) {
        if (row.status === "failed" && places[row.index] !== undefined) {
          seeds.push(row.input);
          offsets.push(places[row.index]);
        }
      });
      if (!page.next_offset || page.next_offset <= offset) break;
      offset = page.next_offset;
    }
    if (!seeds.length) throw new Error("No row of this job failed.");
    var body = { name: remote.name, kind: remote.kind || "route", rows: seeds, max_cost_credits: creditLimit(remote.max_cost_credits) };
    if (body.kind === "extract") {
      var read = remote.extract || {};
      body.extract = await api.pageJobSettings(read.output_mode, read.render_mode, read.html_selector);
    } else {
      body.target = { vendor: remote.target.vendor, path: remote.target.path, method: remote.target.method };
      body.mapping = remote.mapping;
    }
    return startJob(body, Object.assign({}, job, { written: false }), offsets);
  }

  // -- Read websites --------------------------------------------------------

  /** Links in the first selected column, each with its row. Empty and repeated ones are left out. */
  function getSelectedLinks() {
    return work(async function (context) {
      var place = await readPlace(context);
      var count = Math.min(place.rows, place.lastRow - place.row + 1);
      var cells = count > 0 ? (await readColumns(context, place.sheet, place.row, count, [place.column]))[place.column] : [];
      var seen = {};
      var links = [];
      var left = 0;
      cells.forEach(function (value, i) {
        var url = String(value).trim();
        if (!/^https?:\/\/\S+$/i.test(url) || seen[url]) {
          if (url) left++;
          return;
        }
        seen[url] = true;
        links.push({ url: url, row: place.row + i });
      });
      if (!links.length) throw new Error("The selected cells have no links that start with http:// or https://.");
      return { links: links, left: left, column: columnLetter(place.column) };
    });
  }

  var PAGE_LABELS = {
    product: ["Title", "Price", "Currency", "Picture", "Note"],
    markdown: ["Markdown"], text: ["Text"], links: ["Links"], json: ["Structured data"], page_json: ["Page data"],
    semantic_tree: ["Semantic tree"], xhr_json: ["Loaded data"]
  };

  /**
   * Prepares the place for the results. Links from cells get their results in the next free columns of the same rows.
   * Links from the box make a list that starts at the selected cell.
   */
  function preparePages(links, format, linkColumn, replace) {
    if (links.length > MAX_JOB_ROWS) throw new Error("Read at most " + MAX_JOB_ROWS + " pages at once.");
    links.forEach(function (link) { api.validateExtractUrl(link.url); });
    var labels = PAGE_LABELS[format];
    return work(async function (context) {
      var place = await readPlace(context);
      if (linkColumn) {
        var column = place.lastColumn + 1;
        await writeLabels(context, place.sheet, links[0].row === 1 ? 1 : 2, column, labels);
        return { sheet: place.name, linkCol: columnNumber(linkColumn), column: column, links: links };
      }
      var range = area(place.sheet, place.row, place.column, links.length + 1, labels.length + 1);
      var filled = await filledIn(context, range);
      if (filled && !replace) return { filled: filled };
      await writeBlocks(context, place.sheet, place.column, [{
        row: place.row,
        lines: [["Link"].concat(labels)].concat(links.map(function (link) {
          return [link.url].concat(labels.map(function () { return ""; }));
        }))
      }]);
      return {
        sheet: place.name, linkCol: place.column, column: place.column + 1,
        links: links.map(function (link, i) { return { url: link.url, row: place.row + 1 + i }; })
      };
    });
  }

  /** Reads one page and writes it in its row at once, so a paid result is never lost. Uses credits. */
  async function readPageToRow(place, link, options) {
    var labels = PAGE_LABELS[options.format];
    var now = await work(async function (context) {
      var cell = area(await jobSheet(context, place), link.row, place.linkCol, 1, 1);
      cell.load("values");
      await context.sync();
      return String(cell.values[0][0]).trim();
    });
    if (now !== link.url) return { error: "Row " + link.row + " has another link now, so this page was not read." };
    var cells;
    var error = "";
    try {
      cells = await readPageCells(link.url, options);
    } catch (err) {
      error = /data cap/i.test(err.message) ? "This page needs more data than your limit. Raise \"Max bytes per request\" in Setup, then try again." : err.message;
      cells = labels.map(function (_label, i) { return i ? "" : "ERROR: " + error; });
    }
    await work(async function (context) {
      await writeBlocks(context, await jobSheet(context, place), place.column, [{ row: link.row, lines: [cells.map(toCell)] }]);
    });
    return { error: error };
  }

  async function readPageCells(url, options) {
    var isProduct = options.format === "product";
    var got = await api.readPage(url, isProduct ? "json" : options.format, options.render, {
      selector: options.selector, fields: isProduct ? products.FIELDS : null
    });
    if (got.notice) throw new Error(got.notice);
    if (!isProduct) return [got.value];
    var product = products.readProduct(JSON.parse(got.value), url);
    return [product.title, product.price, product.currency, product.image, product.note];
  }

  /** Many pages as one job, which goes on when the panel is closed. Uses credits, never more than the limit. */
  async function startPageJob(place, options, limit) {
    if (PAGE_JOB_FORMATS.indexOf(options.format) < 0) {
      throw new Error("A job cannot read this kind of data. Read at most 25 links at once.");
    }
    var cap = creditLimit(limit);
    var first = place.links[0].row;
    var count = place.links[place.links.length - 1].row - first + 1;
    var mark = await work(async function (context) {
      return markOf(await readColumns(context, await jobSheet(context, place), first, count, [place.linkCol]), [place.linkCol]);
    });
    return startJob({
      name: "Excel: read " + place.links.length + " pages",
      kind: "extract",
      rows: place.links.map(function (link) { return { url: link.url }; }),
      extract: await api.pageJobSettings(options.format, options.render, options.selector),
      max_cost_credits: cap
    }, {
      sheet: place.sheet, startRow: first, numRows: count, targetCol: place.column, mode: "extract",
      fieldPaths: [""], inputCols: [place.linkCol], mark: mark
    }, place.links.map(function (link) { return link.row - first; }));
  }

  // -- Price rule -----------------------------------------------------------

  function ruleNumber(raw, words, fallback) {
    var text = String(isBlank(raw) ? "" : raw).trim().replace(",", ".");
    if (!text) return fallback;
    if (!/^-?\d+(\.\d+)?$/.test(text)) throw new Error(words + " must be a number.");
    return Number(text);
  }

  function buildPriceFormula(ref, rule) {
    var percent = ruleNumber(rule.percent, "The percentage", 0);
    var amount = ruleNumber(rule.amount, "The amount", 0);
    var rate = ruleNumber(rule.rate, "The exchange rate", 1);
    var ending = String(rule.ending || "");
    if (percent <= -100) throw new Error("The percentage must be more than -100.");
    if (rate <= 0) throw new Error("The exchange rate must be more than 0.");
    var price = ref + (rate === 1 ? "" : "*" + rate) + (percent ? "*" + Number((1 + percent / 100).toFixed(6)) : "") +
      (amount ? (amount > 0 ? "+" : "") + amount : "");
    // With an ending, the price goes up to the next one, never below the price that the rule gives.
    var tail = Number(ending);
    var result = !ending ? "ROUND(" + price + ",2)" : (tail ? tail : "") + "-INT(-ROUND(" + price + (tail ? "-" + tail : "") + ",2))";
    return "=IF(ISNUMBER(" + ref + ")," + result + ",\"\")";
  }

  /** Adds a column with a normal Excel formula. No ApiClay call. */
  function insertPriceColumn(form) {
    var letter = columnLetter(columnNumber(form.column));
    return work(async function (context) {
      var place = await readPlace(context);
      var rows = chosenRows(place, form.rows);
      var formulas = [];
      for (var i = 0; i < rows.count; i++) formulas.push([buildPriceFormula(letter + (rows.first + i), form)]);
      var column = place.lastColumn + 1;
      area(place.sheet, rows.first, column, rows.count, 1).formulas = formulas;
      await writeLabels(context, place.sheet, 2, column, ["New price"]);
      await context.sync();
      return { column: columnLetter(column), formula: formulas[0][0] };
    });
  }

  // -- Monitors -------------------------------------------------------------

  /** Creates a monitor. Its signing secret is returned once and is not kept here. */
  async function createMonitor(form) {
    var name = String(form.name || "").trim();
    if (!name || name.length > 80) throw new Error("Give the monitor a name of at most 80 characters.");
    var call = readForm(form);
    var interval = Number(form.interval);
    if (MONITOR_INTERVALS.indexOf(interval) < 0) throw new Error("Choose how often to check.");
    var url = String(form.url || "").trim();
    if (!/^https:\/\/[^\s\/]+\.[^\s]+$/i.test(url)) {
      throw new Error("Enter a web address that starts with https:// and can receive the message.");
    }
    var isBody = call.method === "POST";
    var values = {};
    call.inputs.forEach(function (one) {
      if (!isBlank(one.value)) values[one.name] = typedInput(one.value, one.type, isBody);
    });
    var target = Object.assign(splitRoute(call.route), { method: call.method });
    if (Object.keys(values).length) target[isBody ? "body" : "query"] = values;
    var secret = hex(crypto.getRandomValues(new Uint8Array(32)));
    var payload = {
      name: name, target: target, schedule: { interval_seconds: interval }, webhook: { url: url, secret: secret }, active: true
    };
    var watch = String(form.watch || "").trim();
    if (watch) payload.diff = { mode: "jsonpath", paths: [watch] };
    await api.createMonitor(payload);
    return { secret: secret };
  }

  return {
    getSheetPlace: getSheetPlace,
    getOneAnswer: getOneAnswer,
    buildFormula: buildFormula,
    insertCallFormulas: insertCallFormulas,
    insertFormula: insertFormula,
    writeTable: writeTable,
    checkRows: checkRows,
    startRows: startRows,
    listJobs: listJobs,
    getJob: getJob,
    countWaitingJobs: countWaitingJobs,
    writeJob: writeJob,
    writeSummary: writeSummary,
    deleteJob: deleteJob,
    readSelectedColumn: readSelectedColumn,
    rememberColumnJob: rememberColumnJob,
    retryFailedRows: retryFailedRows,
    getSelectedLinks: getSelectedLinks,
    preparePages: preparePages,
    readPageToRow: readPageToRow,
    startPageJob: startPageJob,
    buildPriceFormula: buildPriceFormula,
    insertPriceColumn: insertPriceColumn,
    createMonitor: createMonitor
  };
});

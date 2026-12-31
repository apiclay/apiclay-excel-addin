"use strict";

/**
 * A small Excel for the tests. Like the real one, it refuses to read a property before load() and sync(),
 * and it turns written text into numbers and formulas.
 */
function fakeExcel(cells, { name = "Sheet1", settings = {}, tables = [] } = {}) {
  const grid = new Map();
  const formats = new Map();
  const state = { grid, formats, settings: { ...settings }, tables, name, selection: [2, 1, 1, 1], syncs: 0, writes: [] };
  const key = (row, column) => row + ":" + column;

  function put(row, column, value) {
    let cell = value;
    if (typeof value === "string") {
      if (value.startsWith("'")) cell = value.slice(1);
      else if (value.startsWith("=")) cell = { formula: value };
      else if (value.trim() !== "" && Number.isFinite(Number(value))) cell = Number(value);
    }
    if (cell === "" || cell === null || cell === undefined) grid.delete(key(row, column));
    else grid.set(key(row, column), cell);
  }
  const valueAt = (row, column) => {
    const cell = grid.has(key(row, column)) ? grid.get(key(row, column)) : "";
    return cell && cell.formula ? "" : cell;
  };
  cells.forEach((line, r) => line.forEach((value, c) => put(r + 1, c + 1, value)));
  state.column = (column, rows) => Array.from({ length: rows }, (_v, r) => {
    const cell = grid.get(key(r + 1, column));
    return cell && cell.formula ? cell.formula : cell;
  });

  let waiting = [];
  function proxy(properties, setters = {}, methods = {}) {
    const loaded = {};
    const target = {
      load(names) {
        waiting.push(() => String(names).split(",").forEach((one) => { loaded[one.split("/")[0]] = true; }));
      },
      ...methods,
    };
    return new Proxy(target, {
      get(_t, prop) {
        if (prop in target) return target[prop];
        if (prop === "then") return undefined; // "await" looks for it on every object.
        if (!(prop in properties)) throw new Error("Excel has no property " + String(prop));
        if (!loaded[prop] && !(prop === "isNullObject" && Object.keys(loaded).length)) throw new Error("Property " + String(prop) + " was not loaded");
        return properties[prop]();
      },
      set(_t, prop, value) {
        if (!setters[prop]) throw new Error("Cannot set " + String(prop));
        waiting.push(() => setters[prop](value));
        return true;
      },
    });
  }

  function range(row, column, rows, columns) {
    if (row < 1 || column < 1 || rows < 1 || columns < 1) throw new Error("Wrong range");
    const each = (read) => () => Array.from({ length: rows }, (_v, r) => Array.from({ length: columns }, (_w, c) => read(row + r, column + c)));
    const write = (values) => {
      if (values.length !== rows || values.some((line) => line.length !== columns)) throw new Error("The size of the values does not match the range");
      state.writes.push({ row, column, rows, columns });
      values.forEach((line, r) => line.forEach((value, c) => put(row + r, column + c, value)));
    };
    return proxy({
      values: each(valueAt),
      formulas: each((r, c) => { const cell = grid.get(key(r, c)); return cell && cell.formula ? cell.formula : valueAt(r, c); }),
      numberFormat: each((r, c) => formats.get(key(r, c)) || "General"),
      rowIndex: () => row - 1,
      columnIndex: () => column - 1,
      rowCount: () => rows,
      columnCount: () => columns,
      isNullObject: () => false,
    }, { values: write, formulas: write }, {
      getTables: () => proxy({ items: () => state.tables.filter((t) => t.area && row < t.area[0] + t.area[2] && t.area[0] < row + rows && column < t.area[1] + t.area[3] && t.area[1] < column + columns) }),
      area: [row, column, rows, columns],
    });
  }

  const nothing = () => proxy({ isNullObject: () => true });
  const sheet = proxy({ name: () => state.name, isNullObject: () => false }, {}, {
    getRangeByIndexes: (row, column, rows, columns) => range(row + 1, column + 1, rows, columns),
    getUsedRangeOrNullObject() {
      const places = [...grid.keys()].map((one) => one.split(":").map(Number));
      if (!places.length) return nothing();
      const rows = places.map((p) => p[0]);
      const columns = places.map((p) => p[1]);
      const top = Math.min(...rows);
      const left = Math.min(...columns);
      return range(top, left, Math.max(...rows) - top + 1, Math.max(...columns) - left + 1);
    },
  });
  const workbook = {
    worksheets: {
      getActiveWorksheet: () => sheet,
      getItem: () => sheet,
      getItemOrNullObject: (wanted) => (wanted === state.name ? sheet : nothing()),
    },
    getSelectedRange: () => range(...state.selection),
    tables: proxy({ items: () => state.tables }, {}, {
      add(where, hasHeaders) {
        const table = { area: where.area, hasHeaders };
        waiting.push(() => state.tables.push(table));
        return new Proxy(table, { set(_t, prop, value) { waiting.push(() => { table[prop] = value; }); return true; } });
      },
    }),
    settings: {
      add(name_, value) { waiting.push(() => { state.settings[name_] = value; }); },
      getItemOrNullObject: (name_) => (name_ in state.settings ? proxy({ value: () => state.settings[name_], isNullObject: () => false }) : nothing()),
    },
  };
  state.Excel = {
    async run(options, job) {
      if (options.delayForCellEdit !== true) throw new Error("The work must wait while a cell is edited");
      const result = await job({ workbook, async sync() { state.syncs++; const now = waiting; waiting = []; now.forEach((one) => one()); } });
      waiting.splice(0).forEach((one) => one());
      return result;
    },
  };
  return state;
}

module.exports = { fakeExcel };

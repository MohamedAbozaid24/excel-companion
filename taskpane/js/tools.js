/* Office.js tool registry: helpers + core data tools. */
"use strict";

var Tools = (function () {

  var list = [];

  function register(def) { list.push(def); }
  function get(name) {
    for (var i = 0; i < list.length; i++) if (list[i].name === name) return list[i];
    return null;
  }
  function schemas() {
    return list.map(function (t) {
      return { name: t.name, description: t.description, parameters: t.parameters };
    });
  }
  async function execute(name, input) {
    var t = get(name);
    if (!t) return "ERROR: unknown tool \"" + name + "\"";
    try {
      var r = await t.run(input || {});
      var s = typeof r === "string" ? r : JSON.stringify(r);
      return s.length > 4000 ? s.slice(0, 4000) + "\n(truncated)" : s;
    } catch (e) {
      return "ERROR: " + (e && e.message ? e.message : String(e));
    }
  }

  /* ---------- helpers ---------- */

  function colNum(letters) { // "A" -> 1
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n;
  }
  function addrStr(c, r) { // 1-based -> "A1"
    var s = "";
    while (c > 0) {
      var m = (c - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      c = Math.floor((c - 1) / 26);
    }
    return s + r;
  }
  function parseAddr(addr) {
    var m = String(addr || "").toUpperCase().replace(/\s/g, "").match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
    if (!m) throw new Error('Bad address "' + addr + '" (use A1 notation like B2 or B2:D10).');
    return {
      c1: colNum(m[1]), r1: +m[2],
      c2: m[3] ? colNum(m[3]) : colNum(m[1]),
      r2: m[4] ? +m[4] : +m[2]
    };
  }
  function addrOf(p) {
    return p.c1 === p.c2 && p.r1 === p.r2 ? addrStr(p.c1, p.r1) : addrStr(p.c1, p.r1) + ":" + addrStr(p.c2, p.r2);
  }

  async function resolveSheet(ctx, name) {
    if (!name) return ctx.workbook.activeWorksheet;
    var wss = ctx.workbook.worksheets;
    wss.load("items/name");
    await ctx.sync();
    var f = null;
    wss.items.forEach(function (w) { if (w.name.toLowerCase() === String(name).toLowerCase()) f = w; });
    if (!f) throw new Error('Sheet "' + name + '" not found. Available: ' + wss.items.map(function (w) { return w.name; }).join(", "));
    return f;
  }

  /* Run work inside a single Excel.run with the resolved sheet. */
  function withSheet(name, work) {
    return Excel.run(async function (ctx) {
      var ws = await resolveSheet(ctx, name);
      return await work(ctx, ws);
    });
  }

  function norm2D(values) { // ragged -> rectangular
    var cols = 0;
    values.forEach(function (r) { cols = Math.max(cols, r.length); });
    return values.map(function (r) {
      var out = r.slice();
      while (out.length < cols) out.push("");
      return out;
    });
  }

  function cellVal(v) {
    if (v === null || v === undefined) return "";
    if (v instanceof Date) return v; // keep dates as dates
    return v;
  }

  /* ---------- tools ---------- */

  register({
    name: "readRange",
    description: "Read cell values from a range. Returns tab-separated text with column letters and row numbers. Omit sheet for the active sheet.",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string", description: "Sheet name (default: active sheet)" },
        address: { type: "string", description: "A1 notation, e.g. \"A1\" or \"B2:D50\"" }
      },
      required: ["address"]
    },
    run: function (a) {
      return withSheet(a.sheet, async function (ctx, ws) {
        var p = parseAddr(a.address);
        var range = ws.getRange(addrOf(p));
        range.load("values/address");
        await ctx.sync();
        var values = range.values || [];
        var rows = Math.min(values.length, 500);
        var cols = 0;
        for (var i = 0; i < rows; i++) cols = Math.max(cols, values[i] ? values[i].length : 0);
        cols = Math.min(cols, 60);
        var header = "\t";
        for (var c = 0; c < cols; c++) header += addrStr(c + 1, p.r1).replace(/\d+/g, "") + "\t";
        var lines = [header];
        for (var r = 0; r < rows; r++) {
          var line = String(p.r1 + r);
          for (var c2 = 0; c2 < cols; c2++) line += "\t" + WorkbookContext.fmtVal((values[r] || [])[c2]);
          lines.push(line);
        }
        if (values.length > rows) lines.push("(truncated at 500 rows)");
        return "Range " + addrOf(p) + " (" + values.length + " rows):\n" + lines.join("\n");
      });
    }
  });

  register({
    name: "writeValues",
    description: "Write a 2D array of values starting at a cell (top-left origin). Use for data, text and numbers.",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string", description: "Top-left cell in A1 notation, e.g. \"A2\"" },
        values: { type: "array", items: { type: "array" }, description: "Rows of cell values" }
      },
      required: ["address", "values"]
    },
    run: function (a) {
      var p = parseAddr(a.address);
      var grid = norm2D(a.values || []);
      return withSheet(a.sheet, async function (ctx, ws) {
        if (!grid.length) return "Nothing to write.";
        var rows = grid.length, cols = grid[0].length;
        var end = { c1: p.c1, r1: p.r1, c2: p.c1 + cols - 1, r2: p.r1 + rows - 1 };
        var range = ws.getRange(addrOf(end));
        range.load("address");
        await ctx.sync();
        // rectangular match -> single assignment; ragged -> per-cell
        if ((a.values || []).every(function (r) { return r.length === cols; })) {
          range.values = grid.map(function (r) { return r.map(cellVal); });
        } else {
          for (var r = 0; r < rows; r++) {
            for (var c = 0; c < cols; c++) {
              ws.getRange(addrStr(p.c1 + c, p.r1 + r)).values = [[cellVal(grid[r][c])]];
            }
          }
        }
        await ctx.sync();
        return "Wrote " + rows + "x" + cols + " values at " + range.address + ".";
      });
    }
  });

  register({
    name: "writeFormula",
    description: "Write a formula into a range. The same formula string goes into every cell of the range (use $ for absolute refs, or pass formulas as a 2D array via writeValues).",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string", description: "Target cell or range in A1 notation" },
        formula: { type: "string", description: "Formula, with or without leading =" }
      },
      required: ["address", "formula"]
    },
    run: function (a) {
      var p = parseAddr(a.address);
      var f = String(a.formula || "").trim();
      if (!f) throw new Error("Empty formula.");
      if (f.charAt(0) !== "=") f = "=" + f;
      return withSheet(a.sheet, async function (ctx, ws) {
        var range = ws.getRange(addrOf(p));
        var rows = p.r2 - p.r1 + 1, cols = p.c2 - p.c1 + 1;
        var grid = [];
        for (var r = 0; r < rows; r++) {
          var row = [];
          for (var c = 0; c < cols; c++) row.push(f);
          grid.push(row);
        }
        range.formulas = grid;
        await ctx.sync();
        return "Formula set on " + addrOf(p) + ".";
      });
    }
  });

  register({
    name: "formatRange",
    description: "Format a range: bold, italic, font size/color, cell fill color, number format, text wrap, auto-fit columns.",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        fontSize: { type: "number" },
        fontColor: { type: "string", description: "Hex like #FF0000 or a name like red" },
        highlightColor: { type: "string", description: "Fill color, hex or name" },
        numberFormat: { type: "string", description: "e.g. \"#,##0.00\", \"0%\", \"yyyy-mm-dd\"" },
        wrapText: { type: "boolean" },
        autoFitColumns: { type: "boolean", description: "Auto-fit column widths within the range" }
      },
      required: ["address"]
    },
    run: function (a) {
      var p = parseAddr(a.address);
      return withSheet(a.sheet, async function (ctx, ws) {
        var fmt = ws.getRange(addrOf(p)).format;
        if (a.bold !== undefined) fmt.bold = !!a.bold;
        if (a.italic !== undefined) fmt.italic = !!a.italic;
        if (a.fontSize !== undefined) fmt.font.size = a.fontSize;
        if (a.fontColor) fmt.font.color = a.fontColor;
        if (a.highlightColor) fmt.fill.color = a.highlightColor;
        if (a.numberFormat) fmt.numberFormat = a.numberFormat;
        if (a.wrapText !== undefined) fmt.wrapText = !!a.wrapText;
        await ctx.sync();
        if (a.autoFitColumns) {
          try {
            var rangeFmt = ws.getRange(addrOf(p)).format;
            if (typeof rangeFmt.autoFitColumns === "function") rangeFmt.autoFitColumns();
            await ctx.sync();
          } catch (e) { /* autoFit unsupported; ignore */ }
        }
        return "Formatting applied to " + addrOf(p) + ".";
      });
    }
  });

  register({
    name: "clearRange",
    description: "Clear contents and/or formatting of a range.",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        what: { type: "string", enum: ["all", "contents", "formats"], description: "Default: all" }
      },
      required: ["address"]
    },
    run: function (a) {
      var p = parseAddr(a.address);
      return withSheet(a.sheet, async function (ctx, ws) {
        var range = ws.getRange(addrOf(p));
        var what = a.what || "all";
        if (what === "formats") {
          try { range.format.fill.clear(); } catch (e) {}
          range.format.bold = false; range.format.italic = false;
        } else {
          range.values = (function () {
            var g = [];
            for (var r = p.r1; r <= p.r2; r++) {
              var row = [];
              for (var c = p.c1; c <= p.c2; c++) row.push("");
              g.push(row);
            }
            return g;
          })();
          if (what === "all") { try { range.format.fill.clear(); } catch (e) {} }
        }
        await ctx.sync();
        return "Cleared " + addrOf(p) + " (" + what + ").";
      });
    }
  });

  register({
    name: "sortRange",
    description: "Sort the rows of a range by one column (values read, sorted in JS, written back). Column can be an index (0-based within the range) or a letter like \"B\".",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string", description: "Range to sort, e.g. \"A1:D50\"" },
        column: { description: "Column index (0-based within range) or letter" },
        descending: { type: "boolean" },
        hasHeaders: { type: "boolean", description: "Keep first row in place (default false)" }
      },
      required: ["address", "column"]
    },
    run: function (a) {
      var p = parseAddr(a.address);
      var colIdx = (typeof a.column === "number") ? a.column
        : (/^[A-Za-z]+$/.test(String(a.column)) ? colNum(String(a.column).toUpperCase()) - p.c1
        : parseInt(a.column, 10));
      if (isNaN(colIdx)) throw new Error('Bad column "' + a.column + '".');
      return withSheet(a.sheet, async function (ctx, ws) {
        var range = ws.getRange(addrOf(p));
        range.load("values");
        await ctx.sync();
        var values = (range.values || []).map(function (r) { return r.slice(); });
        var head = a.hasHeaders ? values.shift() : null;
        function cmp(x, y) {
          var ex = (x === null || x === undefined || x === "");
          var ey = (y === null || y === undefined || y === "");
          if (ex && ey) return 0;
          if (ex) return 1;
          if (ey) return -1;
          var nx = parseFloat(x), ny = parseFloat(y);
          if (!isNaN(nx) && !isNaN(ny) && typeof x !== "boolean" && typeof y !== "boolean") {
            return nx - ny;
          }
          return String(x).localeCompare(String(y));
        }
        values.sort(function (x, y) {
          var c = cmp(x[colIdx], y[colIdx]);
          return a.descending ? -c : c;
        });
        if (head) values.unshift(head);
        range.values = values;
        await ctx.sync();
        return "Sorted " + addrOf(p) + " by column offset " + colIdx + (a.descending ? " descending" : " ascending") + ".";
      });
    }
  });

  register({
    name: "removeDuplicates",
    description: "Remove duplicate rows from a range, keeping the first occurrence. Columns: list of 0-based column indexes within the range (default: all columns).",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        columns: { type: "array", items: { type: ["number", "string"] }, description: "Columns forming the duplicate key" },
        hasHeaders: { type: "boolean" }
      },
      required: ["address"]
    },
    run: function (a) {
      var p = parseAddr(a.address);
      var keyCols = null;
      if (a.columns && a.columns.length) {
        keyCols = a.columns.map(function (c) {
          return (typeof c === "number") ? c : colNum(String(c).toUpperCase()) - p.c1;
        });
      }
      return withSheet(a.sheet, async function (ctx, ws) {
        var range = ws.getRange(addrOf(p));
        range.load("values");
        await ctx.sync();
        var values = range.values || [];
        var totalRows = values.length;
        var start = a.hasHeaders ? 1 : 0;
        var head = a.hasHeaders ? [values[0]] : [];
        var seen = {};
        var kept = [];
        for (var i = start; i < totalRows; i++) {
          var row = values[i] || [];
          var key = (keyCols || row.map(function (_, c) { return c; }))
            .map(function (c) { return String(row[c] === null || row[c] === undefined ? "" : row[c]); })
            .join("\u0001");
          if (!seen[key]) { seen[key] = true; kept.push(row); }
        }
        var out = head.concat(kept);
        // pad removed rows with empties so the block shrinks visually
        var cols = 0;
        values.forEach(function (r) { cols = Math.max(cols, r.length); });
        while (out.length < totalRows) {
          var er = [];
          for (var c2 = 0; c2 < cols; c2++) er.push("");
          out.push(er);
        }
        range.values = out;
        await ctx.sync();
        return "Removed " + (totalRows - start - kept.length) + " duplicate row(s); " + kept.length + " kept.";
      });
    }
  });

  register({
    name: "transformRange",
    description: "Apply a text operation to every cell of a range: trim, collapseSpaces (trim + squeeze inner runs), upper, lower, proper (Title Case).",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string" },
        operation: { type: "string", enum: ["trim", "collapseSpaces", "upper", "lower", "proper"] }
      },
      required: ["address", "operation"]
    },
    run: function (a) {
      var p = parseAddr(a.address);
      return withSheet(a.sheet, async function (ctx, ws) {
        var range = ws.getRange(addrOf(p));
        range.load("values");
        await ctx.sync();
        var values = range.values || [];
        function apply(s) {
          s = String(s);
          switch (a.operation) {
            case "trim": return s.trim();
            case "collapseSpaces": return s.trim().replace(/\s+/g, " ");
            case "upper": return s.toUpperCase();
            case "lower": return s.toLowerCase();
            case "proper": return s.replace(/\w\S*/g, function (w) { return w.charAt(0).toUpperCase() + w.slice(1).toLowerCase(); });
            default: return s;
          }
        }
        var changed = 0;
        values.forEach(function (row) {
          row.forEach(function (v, i) {
            if (typeof v === "string") {
              var nv = apply(v);
              if (nv !== v) { row[i] = nv; changed++; }
            }
          });
        });
        range.values = values;
        await ctx.sync();
        return "Transformed " + changed + " cell(s) in " + addrOf(p) + " (" + a.operation + ").";
      });
    }
  });

  register({
    name: "addSheet",
    description: "Add a new worksheet.",
    parameters: {
      type: "object",
      properties: {
        name: { type: "string" },
        position: { type: "string", enum: ["start", "end"], description: "Default: end" }
      },
      required: ["name"]
    },
    run: function (a) {
      return Excel.run(async function (ctx) {
        var wss = ctx.workbook.worksheets;
        wss.load("items/name");
        await ctx.sync();
        var exists = wss.items.some(function (w) { return w.name.toLowerCase() === a.name.toLowerCase(); });
        if (exists) throw new Error('Sheet "' + a.name + '" already exists.');
        var ws = wss.add(a.name);
        if (a.position === "start") ws.position = "First";
        await ctx.sync();
        return 'Added sheet "' + ws.name + '".';
      });
    }
  });

  register({
    name: "renameSheet",
    description: "Rename a worksheet.",
    parameters: {
      type: "object",
      properties: { from: { type: "string" }, to: { type: "string" } },
      required: ["from", "to"]
    },
    run: function (a) {
      return Excel.run(async function (ctx) {
        var wss = ctx.workbook.worksheets;
        wss.load("items/name");
        await ctx.sync();
        var ws = null;
        wss.items.forEach(function (w) { if (w.name.toLowerCase() === a.from.toLowerCase()) ws = w; });
        if (!ws) throw new Error('Sheet "' + a.from + '" not found.');
        ws.name = a.to;
        await ctx.sync();
        return 'Renamed "' + a.from + '" to "' + ws.name + '".';
      });
    }
  });

  register({
    name: "deleteSheet",
    description: "Delete a worksheet (not the last remaining sheet).",
    parameters: {
      type: "object",
      properties: { name: { type: "string" } },
      required: ["name"]
    },
    run: function (a) {
      return Excel.run(async function (ctx) {
        var wss = ctx.workbook.worksheets;
        wss.load("items/name");
        await ctx.sync();
        if (wss.items.length <= 1) throw new Error("Cannot delete the only sheet.");
        var ws = null;
        wss.items.forEach(function (w) { if (w.name.toLowerCase() === a.name.toLowerCase()) ws = w; });
        if (!ws) throw new Error('Sheet "' + a.name + '" not found.');
        ws.delete();
        await ctx.sync();
        return 'Deleted sheet "' + a.name + '".';
      });
    }
  });

  return { register: register, get: get, schemas: schemas, execute: execute,
           parseAddr: parseAddr, addrStr: addrStr, colNum: colNum, withSheet: withSheet };
})();

/* Workbook context builder: describes the workbook for the AI system prompt. */
"use strict";

var WorkbookContext = (function () {

  var MAX_ROWS = 50;
  var MAX_COLS = 15;
  var MAX_CELL_LEN = 60;

  function colLetter(n) { // 1-based -> "A"
    var s = "";
    while (n > 0) {
      var m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function fmtVal(v) {
    if (v === null || v === undefined) return "";
    if (v instanceof Date) {
      try { return v.toISOString().slice(0, 10); } catch (e) { return String(v); }
    }
    var s = String(v);
    if (s.length > MAX_CELL_LEN) s = s.slice(0, MAX_CELL_LEN - 1) + "\u2026";
    return s;
  }

  function gridToText(values) {
    var rows = Math.min(values.length, MAX_ROWS);
    var cols = 0;
    for (var i = 0; i < rows; i++) cols = Math.max(cols, values[i] ? values[i].length : 0);
    cols = Math.min(cols, MAX_COLS);

    var header = "\t";
    for (var c = 0; c < cols; c++) header += colLetter(c + 1) + "\t";
    var lines = [header];
    for (var r = 0; r < rows; r++) {
      var row = values[r] || [];
      var line = String(r + 1);
      for (var c2 = 0; c2 < cols; c2++) line += "\t" + fmtVal(row[c2]);
      lines.push(line);
    }
    if (values.length > rows || (rows && Math.max.apply(null, values.map(function (x) { return x ? x.length : 0; })) > cols)) {
      lines.push("(truncated)");
    }
    return lines.join("\n");
  }

  async function describe() {
    return Excel.run(async function (ctx) {
      var wb = ctx.workbook;
      var parts = [];
      var today = new Date().toISOString().slice(0, 10);
      parts.push("Today: " + today);
      parts.push("Workbook: " + wb.name);

      wb.worksheets.load("items/name");
      var activeName = "";
      try {
        var active = wb.activeWorksheet;
        active.load("name");
      } catch (e) { /* older hosts */ }

      await ctx.sync();

      try { activeName = wb.activeWorksheet.name; } catch (e) { /* ignore */ }

      // Load used-range addresses for every sheet
      var used = [];
      wb.worksheets.items.forEach(function (ws) {
        var ur = ws.usedRange;
        if (ur) { ur.load("address"); used.push({ ws: ws, ur: ur }); }
      });
      await ctx.sync();

      parts.push("Sheets (" + wb.worksheets.items.length + "):");
      used.forEach(function (u) {
        parts.push("- " + u.ws.name + "  [data at " + u.ur.address + "]" + (u.ws.name === activeName ? "  (active)" : ""));
      });
      wb.worksheets.items.forEach(function (ws) {
        if (!used.some(function (u) { return u.ws === ws; })) {
          parts.push("- " + ws.name + "  [empty]" + (ws.name === activeName ? "  (active)" : ""));
        }
      });

      // Sample of the active sheet's data
      try {
        var act = wb.activeWorksheet;
        var ur2 = act.usedRange;
        if (ur2) {
          ur2.load("values/address");
          await ctx.sync();
          parts.push("");
          parts.push('Active sheet "' + act.name + '" data (A1-style rows, first cells):');
          parts.push(gridToText(ur2.values || []));
          parts.push("(reference: full used range is " + ur2.address + ")");
        }
      } catch (e) { /* selection/values unavailable; skip sample */ }

      return parts.join("\n");
    });
  }

  return { describe: describe, colLetter: colLetter, gridToText: gridToText, fmtVal: fmtVal };
})();

/* Extra tools: CSV import/export, tables, charts. Registered into Tools. */
"use strict";

(function () {

  /* ---------- CSV ---------- */

  function parseCsv(text, delim) {
    delim = delim || ",";
    var rows = [], row = [], field = "", inQ = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i);
      if (inQ) {
        if (ch === '"') {
          if (text.charAt(i + 1) === '"') { field += '"'; i++; }
          else inQ = false;
        } else field += ch;
      } else if (ch === '"') {
        inQ = true;
      } else if (ch === delim) {
        row.push(field); field = "";
      } else if (ch === "\n" || ch === "\r") {
        if (ch === "\r" && text.charAt(i + 1) === "\n") i++;
        row.push(field); field = "";
        if (row.length > 1 || row[0] !== "") rows.push(row);
        row = [];
      } else field += ch;
    }
    if (field !== "" || row.length) { row.push(field); rows.push(row); }
    return rows;
  }

  function toCsv(values, delim) {
    delim = delim || ",";
    return values.map(function (row) {
      return row.map(function (v) {
        var s = (v === null || v === undefined) ? "" : (v instanceof Date ? v.toISOString().slice(0, 10) : String(v));
        return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
      }).join(delim);
    }).join("\r\n");
  }

  Tools.register({
    name: "exportCsv",
    description: "Export a sheet (or range) to a CSV file download. Returns a preview of the first rows.",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string", description: "Range to export (default: whole used range)" },
        fileName: { type: "string", description: "Without extension" },
        delimiter: { type: "string" }
      },
      required: []
    },
    run: function (a) {
      return Tools.withSheet(a.sheet, async function (ctx, ws) {
        var range;
        if (a.address) {
          range = ws.getRange(a.address);
        } else {
          var ur = ws.usedRange;
          if (!ur) return "Sheet \"" + ws.name + "\" is empty.";
          range = ur;
        }
        range.load("values/address");
        await ctx.sync();
        var values = range.values || [];
        var csv = toCsv(values, a.delimiter);
        var name = (a.fileName || ws.name).replace(/[\\/:*?"<>|]/g, "_") + ".csv";

        try {
          var blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8" });
          var url = URL.createObjectURL(blob);
          var link = document.createElement("a");
          link.href = url;
          link.download = name;
          document.body.appendChild(link);
          link.click();
          setTimeout(function () { document.body.removeChild(link); URL.revokeObjectURL(url); }, 500);
        } catch (e) { /* download may be blocked; preview still returned */ }

        var preview = values.slice(0, 10).map(function (r) {
          return r.map(function (v) { return WorkbookContext.fmtVal(v); }).join(a.delimiter || ",");
        }).join("\n");
        return 'Exported ' + values.length + ' rows to "' + name + '".\nPreview:\n' + preview;
      });
    }
  });

  Tools.register({
    name: "importCsv",
    description: "Import CSV text into the workbook. mode \"replace\" overwrites from A1 (clearing old contents); \"append\" adds below existing data.",
    parameters: {
      type: "object",
      properties: {
        csvText: { type: "string", description: "Raw CSV content" },
        sheet: { type: "string", description: "Target sheet (default: active)" },
        mode: { type: "string", enum: ["replace", "append"] },
        delimiter: { type: "string" }
      },
      required: ["csvText"]
    },
    run: function (a) {
      var rows = parseCsv(a.csvText, a.delimiter);
      if (!rows.length) return "No rows parsed from CSV.";
      return Tools.withSheet(a.sheet, async function (ctx, ws) {
        var startRow = 1;
        if ((a.mode || "replace") === "append") {
          var ur = ws.usedRange;
          if (ur) { ur.load("rowCount"); await ctx.sync(); startRow = ur.rowCount + 1; }
        } else {
          var old = ws.usedRange;
          if (old) {
            old.load("rowCount/columnCount");
            await ctx.sync();
            // clear old contents by overwriting with empties
            var g = [];
            for (var r = 0; r < old.rowCount; r++) {
              var row = [];
              for (var c = 0; c < old.columnCount; c++) row.push("");
              g.push(row);
            }
            ws.getRange("A1").values = g; // origin-based fill from A1
          }
        }
        ws.getRange(Tools.addrStr(1, startRow)).values = rows;
        await ctx.sync();
        return "Imported " + rows.length + " rows into \"" + ws.name + "\" starting at row " + startRow + ".";
      });
    }
  });

  /* ---------- Table & chart ---------- */

  Tools.register({
    name: "createTable",
    description: "Turn a range into an Excel table (with banded rows and filter dropdowns).",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        address: { type: "string", description: "Range including header row, e.g. \"A1:D20\"" },
        name: { type: "string" },
        hasHeaders: { type: "boolean", description: "Default true" }
      },
      required: ["address"]
    },
    run: function (a) {
      return Tools.withSheet(a.sheet, async function (ctx, ws) {
        var table = ws.tables.add(a.address, a.hasHeaders !== false);
        if (a.name) { try { table.name = a.name; } catch (e) { /* invalid name ignored */ } }
        await ctx.sync();
        return 'Created table "' + table.name + '" at ' + table.address + ".";
      });
    }
  });

  var TYPE_MAP = {
    bar: "barClustered", column: "columnClustered", line: "lineMarkers",
    pie: "pie", area: "area", scatter: "scatterOnlyMarkers", doughnut: "doughnut",
    barStacked: "barStacked", columnStacked: "columnStacked", lineSmooth: "line"
  };

  Tools.register({
    name: "createChart",
    description: "Insert a chart from a data range. Data should include headers (first row/col used as series/category names).",
    parameters: {
      type: "object",
      properties: {
        sheet: { type: "string" },
        chartType: { type: "string", enum: ["bar", "column", "line", "pie", "area", "scatter", "doughnut", "barStacked", "columnStacked", "lineSmooth"] },
        dataAddress: { type: "string", description: "Source range in A1 notation, e.g. \"A1:B13\"" },
        title: { type: "string" },
        anchorCell: { type: "string", description: "Where to place the chart, e.g. \"F2\" (default: next to data)" }
      },
      required: ["chartType", "dataAddress"]
    },
    run: function (a) {
      return Tools.withSheet(a.sheet, async function (ctx, ws) {
        var key = TYPE_MAP[a.chartType] || a.chartType;
        var chartType = (window.Excel && Excel.ChartType && Excel.ChartType[key] !== undefined) ? Excel.ChartType[key] : key;
        var dataRange = ws.getRange(a.dataAddress);
        var chart;
        try {
          chart = a.anchorCell ? ws.charts.add(chartType, dataRange, a.anchorCell) : ws.charts.add(chartType, dataRange);
        } catch (e1) {
          chart = ws.charts.add({ chartType: chartType, dataRange: dataRange, anchorCell: a.anchorCell || null });
        }
        if (a.title) {
          try { chart.title.text = a.title; } catch (e2) { /* title unsupported */ }
        }
        await ctx.sync();
        return "Inserted " + a.chartType + " chart from " + a.dataAddress + (a.title ? ' titled "' + a.title + '"' : "") + ".";
      });
    }
  });

})();

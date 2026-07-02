/* global Office, Excel, document */

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById("generate-btn").onclick = generateReport;
  }
});

const STATUS_COLORS = {
  done: "#C6EFCE",
  complete: "#C6EFCE",
  completed: "#C6EFCE",
  "in progress": "#FFEB9C",
  inprogress: "#FFEB9C",
  blocked: "#FFC7CE",
  "at risk": "#FFC7CE",
  "not started": "#F2F2F2",
  unspecified: "#F2F2F2"
};

function normalize(text) {
  return String(text || "").trim().toLowerCase();
}

function statusColor(status) {
  return STATUS_COLORS[normalize(status)] || "#EFEFEF";
}

function findColumn(headers, candidates) {
  for (const candidate of candidates) {
    const idx = headers.indexOf(candidate);
    if (idx !== -1) return idx;
  }
  return -1;
}

function toDate(value) {
  if (value === null || value === undefined || value === "") return null;
  if (value instanceof Date) return value;
  if (typeof value === "number") {
    // Excel serial date -> JS Date
    return new Date(Math.round((value - 25569) * 86400 * 1000));
  }
  const parsed = new Date(value);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function formatDate(value) {
  const d = toDate(value);
  if (!d) return "";
  return d.toLocaleDateString();
}

function setStatus(message, type) {
  const el = document.getElementById("status");
  el.textContent = message;
  el.className = "status visible" + (type ? " " + type : "");
}

function setCell(sheet, row, col, value, opts) {
  const range = sheet.getRangeByIndexes(row, col, 1, 1);
  range.values = [[value === undefined || value === null ? "" : value]];
  if (opts) {
    if (opts.bold) range.format.font.bold = true;
    if (opts.italic) range.format.font.italic = true;
    if (opts.size) range.format.font.size = opts.size;
    if (opts.color) range.format.font.color = opts.color;
    if (opts.fill) range.format.fill.color = opts.fill;
  }
  return range;
}

async function generateReport() {
  const button = document.getElementById("generate-btn");
  button.disabled = true;
  setStatus("Reading selected data…", null);

  try {
    await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load("values, rowCount");
      await context.sync();

      if (!range.values || range.rowCount < 2) {
        setStatus("Select a range with a header row and at least one data row, then try again.", "warn");
        return;
      }

      const values = range.values;
      const headers = values[0].map((h) => normalize(h));

      const colIndex = {
        task: findColumn(headers, ["task name", "task", "name"]),
        status: findColumn(headers, ["status"]),
        owner: findColumn(headers, ["owner", "assignee"]),
        due: findColumn(headers, ["due date", "due", "deadline"]),
        priority: findColumn(headers, ["priority"])
      };

      if (colIndex.status === -1) {
        setStatus("Couldn't find a 'Status' column in the selected range. Add one and try again.", "warn");
        return;
      }

      const dataRows = values.slice(1).filter((r) => r.some((c) => c !== "" && c !== null));
      if (dataRows.length === 0) {
        setStatus("No data rows found below the header.", "warn");
        return;
      }

      const tasks = dataRows.map((r) => ({
        name: colIndex.task !== -1 ? r[colIndex.task] : "",
        status: colIndex.status !== -1 ? String(r[colIndex.status] || "").trim() : "",
        owner: colIndex.owner !== -1 ? r[colIndex.owner] : "",
        due: colIndex.due !== -1 ? r[colIndex.due] : null,
        priority: colIndex.priority !== -1 ? r[colIndex.priority] : ""
      }));

      const total = tasks.length;
      const doneCount = tasks.filter((t) => normalize(t.status) === "done" || normalize(t.status) === "complete" || normalize(t.status) === "completed").length;
      const blockedCount = tasks.filter((t) => normalize(t.status) === "blocked" || normalize(t.status) === "at risk").length;
      const pctComplete = total ? Math.round((doneCount / total) * 100) : 0;

      const today = new Date();
      today.setHours(0, 0, 0, 0);

      const overdueTasks = tasks.filter((t) => {
        const s = normalize(t.status);
        if (s === "done" || s === "complete" || s === "completed") return false;
        const d = toDate(t.due);
        return d && d < today;
      });

      const statusMap = {};
      tasks.forEach((t) => {
        const key = t.status && t.status.trim() ? t.status.trim() : "Unspecified";
        statusMap[key] = (statusMap[key] || 0) + 1;
      });

      const ownerMap = {};
      tasks.forEach((t) => {
        const key = t.owner && String(t.owner).trim() ? String(t.owner).trim() : "Unassigned";
        if (!ownerMap[key]) ownerMap[key] = { total: 0, done: 0 };
        ownerMap[key].total += 1;
        const s = normalize(t.status);
        if (s === "done" || s === "complete" || s === "completed") ownerMap[key].done += 1;
      });

      setStatus("Building report sheet…", null);

      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();

      const existing = sheets.items.find((s) => s.name === "Report");
      if (existing) existing.delete();
      const reportSheet = sheets.add("Report");

      let r = 0;

      setCell(reportSheet, r, 0, "Project Status Report", { bold: true, size: 16 });
      r += 1;
      setCell(reportSheet, r, 0, "Generated: " + new Date().toLocaleString(), { italic: true, color: "#666666" });
      r += 2;

      // Summary
      setCell(reportSheet, r, 0, "Summary", { bold: true, size: 13, fill: "#D9E1F2" });
      r += 1;
      setCell(reportSheet, r, 0, "Total Tasks", { bold: true });
      setCell(reportSheet, r, 1, total);
      r += 1;
      setCell(reportSheet, r, 0, "% Complete", { bold: true });
      setCell(reportSheet, r, 1, pctComplete + "%");
      r += 1;
      setCell(reportSheet, r, 0, "Overdue", { bold: true });
      setCell(reportSheet, r, 1, overdueTasks.length, overdueTasks.length > 0 ? { fill: "#FFC7CE" } : null);
      r += 1;
      setCell(reportSheet, r, 0, "Blocked", { bold: true });
      setCell(reportSheet, r, 1, blockedCount, blockedCount > 0 ? { fill: "#FFEB9C" } : null);
      r += 2;

      // Breakdown by status
      setCell(reportSheet, r, 0, "Breakdown by Status", { bold: true, size: 13, fill: "#D9E1F2" });
      r += 1;
      setCell(reportSheet, r, 0, "Status", { bold: true });
      setCell(reportSheet, r, 1, "Count", { bold: true });
      setCell(reportSheet, r, 2, "% of Total", { bold: true });
      r += 1;
      Object.entries(statusMap).forEach(([status, count]) => {
        setCell(reportSheet, r, 0, status, { fill: statusColor(status) });
        setCell(reportSheet, r, 1, count);
        setCell(reportSheet, r, 2, Math.round((count / total) * 100) + "%");
        r += 1;
      });
      r += 1;

      // Breakdown by owner
      setCell(reportSheet, r, 0, "Breakdown by Owner", { bold: true, size: 13, fill: "#D9E1F2" });
      r += 1;
      setCell(reportSheet, r, 0, "Owner", { bold: true });
      setCell(reportSheet, r, 1, "Tasks", { bold: true });
      setCell(reportSheet, r, 2, "Completion Rate", { bold: true });
      r += 1;
      Object.entries(ownerMap).forEach(([owner, data]) => {
        setCell(reportSheet, r, 0, owner);
        setCell(reportSheet, r, 1, data.total);
        setCell(reportSheet, r, 2, Math.round((data.done / data.total) * 100) + "%");
        r += 1;
      });
      r += 1;

      // Overdue / at-risk
      setCell(reportSheet, r, 0, "Overdue / At-Risk Tasks", { bold: true, size: 13, fill: "#D9E1F2" });
      r += 1;
      if (overdueTasks.length === 0) {
        setCell(reportSheet, r, 0, "None — nice work!");
        r += 1;
      } else {
        setCell(reportSheet, r, 0, "Task", { bold: true });
        setCell(reportSheet, r, 1, "Owner", { bold: true });
        setCell(reportSheet, r, 2, "Due Date", { bold: true });
        setCell(reportSheet, r, 3, "Status", { bold: true });
        r += 1;
        overdueTasks.forEach((t) => {
          setCell(reportSheet, r, 0, t.name, { fill: "#FFC7CE" });
          setCell(reportSheet, r, 1, t.owner, { fill: "#FFC7CE" });
          setCell(reportSheet, r, 2, formatDate(t.due), { fill: "#FFC7CE" });
          setCell(reportSheet, r, 3, t.status, { fill: "#FFC7CE" });
          r += 1;
        });
      }

      reportSheet.getUsedRange().format.autofitColumns();
      reportSheet.activate();

      await context.sync();
      setStatus("Report generated on the \u201cReport\u201d sheet.", "ok");
    });
  } catch (error) {
    setStatus("Error: " + (error && error.message ? error.message : error), "error");
  } finally {
    button.disabled = false;
  }
}

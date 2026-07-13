/* Bug Tracker Dashboard — client-side only. No data leaves the browser. */
(function () {
  "use strict";

  /* ---------------------------------------------------------------------
   * Settings (persisted per-browser in localStorage)
   * ------------------------------------------------------------------- */
  const SETTINGS_KEY = "bugDashboard.settings.v1";
  const THEME_KEY = "bugDashboard.theme";
  const ACCEPTED_BREACHES_KEY = "bugDashboard.acceptedBreaches.v1";

  const DEFAULT_SETTINGS = {
    tat: { High: 2, Medium: 7, Low: 30 },
    closedStatuses: ["closed", "rejected", "bugs treatment"],
    holidays: [], // [{date:'YYYY-MM-DD', label:''}]
  };

  function loadSettings() {
    try {
      const raw = localStorage.getItem(SETTINGS_KEY);
      if (!raw) return structuredClone(DEFAULT_SETTINGS);
      const parsed = JSON.parse(raw);
      return Object.assign(structuredClone(DEFAULT_SETTINGS), parsed);
    } catch (e) {
      return structuredClone(DEFAULT_SETTINGS);
    }
  }

  function saveSettings(s) {
    localStorage.setItem(SETTINGS_KEY, JSON.stringify(s));
  }

  let settings = loadSettings();

  function loadAcceptedBreaches() {
    try {
      return JSON.parse(localStorage.getItem(ACCEPTED_BREACHES_KEY)) || {};
    } catch (e) {
      return {};
    }
  }
  function saveAcceptedBreaches(map) {
    localStorage.setItem(ACCEPTED_BREACHES_KEY, JSON.stringify(map));
  }
  let acceptedBreaches = loadAcceptedBreaches();

  /* ---------------------------------------------------------------------
   * Date helpers
   * ------------------------------------------------------------------- */
  function pad(n) { return String(n).padStart(2, "0"); }
  function dateOnly(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  function toISO(d) { return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
  function formatDMY(d) { return d ? `${pad(d.getDate())}-${pad(d.getMonth() + 1)}-${d.getFullYear()}` : ""; }

  function excelSerialToDate(serial) {
    const epoch = Date.UTC(1899, 11, 30);
    const dt = new Date(epoch + serial * 86400000);
    return new Date(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate());
  }

  function parseDateValue(v) {
    if (v === null || v === undefined || v === "") return null;
    if (v instanceof Date && !isNaN(v.getTime())) return dateOnly(v);
    if (typeof v === "number") return excelSerialToDate(v);
    if (typeof v === "string") {
      const s = v.trim();
      let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
      if (m) return new Date(parseInt(m[3], 10), parseInt(m[2], 10) - 1, parseInt(m[1], 10));
      m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
      if (m) return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
      const d = new Date(s);
      if (!isNaN(d.getTime())) return dateOnly(d);
      return null;
    }
    return null;
  }

  function isNonWorkingDay(d, holidaySet) {
    const dow = d.getDay();
    return dow === 0 || dow === 6 || holidaySet.has(toISO(d));
  }

  function addWorkingDays(start, days, holidaySet) {
    const d = new Date(start.getFullYear(), start.getMonth(), start.getDate());
    let count = 0;
    while (count < days) {
      d.setDate(d.getDate() + 1);
      if (!isNonWorkingDay(d, holidaySet)) count++;
    }
    return d;
  }

  function workingDaysBetween(start, end, holidaySet) {
    if (!start || !end || end.getTime() <= start.getTime()) return 0;
    const d = new Date(start.getFullYear(), start.getMonth(), start.getDate());
    let count = 0;
    while (d.getTime() < end.getTime()) {
      d.setDate(d.getDate() + 1);
      if (!isNonWorkingDay(d, holidaySet)) count++;
    }
    return count;
  }

  /* ---------------------------------------------------------------------
   * Column detection
   * ------------------------------------------------------------------- */
  const FIELD_PATTERNS = {
    id: ["id"],
    subject: ["subject", "title", "summary"],
    status: ["status"],
    priority: ["priority"],
    created: ["created on", "created date", "created"],
    closed: ["closed date", "closed on", "resolution date", "resolved on", "resolved date"],
    updated: ["updated on", "updated date", "updated", "last updated"],
    assignee: ["assignee", "assigned to"],
    project: ["project"],
    category: ["category", "module"],
  };

  const FIELD_LABELS = {
    id: "Bug ID", subject: "Subject / Title", status: "Status", priority: "Priority",
    created: "Created date", closed: "Closed date (optional)", updated: "Updated on (fallback closure date)",
    assignee: "Assignee", project: "Project", category: "Category",
  };

  function detectColumn(headersLower, patterns) {
    for (const p of patterns) {
      const idx = headersLower.indexOf(p);
      if (idx !== -1) return idx;
    }
    for (const p of patterns) {
      const idx = headersLower.findIndex((h) => h.includes(p));
      if (idx !== -1) return idx;
    }
    return -1;
  }

  function autoMapColumns(headers) {
    const lower = headers.map((h) => String(h).toLowerCase().trim());
    const map = {};
    for (const field of Object.keys(FIELD_PATTERNS)) {
      map[field] = detectColumn(lower, FIELD_PATTERNS[field]);
    }
    return map;
  }

  /* ---------------------------------------------------------------------
   * State
   * ------------------------------------------------------------------- */
  let rawHeaders = [];
  let rawRows = [];
  let columnMap = {};
  let bugs = [];
  const charts = {};

  /* ---------------------------------------------------------------------
   * File parsing
   * ------------------------------------------------------------------- */
  // raw:true at the XLSX.read level is deliberate: it stops SheetJS from
  // guessing ambiguous CSV date strings (e.g. "01-07-2026") as MM-DD-YYYY.
  // Dates are left as plain strings/serials and parsed ourselves via
  // parseDateValue(), which knows the sheet is DD-MM-YYYY.
  function parseWorkbookFromArrayBuffer(data) {
    const wb = XLSX.read(data, { type: "array", raw: true });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
    finishParse(aoa);
  }

  function parseWorkbookFromString(text) {
    const wb = XLSX.read(text, { type: "string", raw: true });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
    finishParse(aoa);
  }

  function finishParse(aoa) {
    if (!aoa.length) { alert("The file appears to be empty."); return; }
    rawHeaders = aoa[0].map((h) => String(h).trim());
    rawRows = aoa.slice(1).filter((r) => r.some((c) => c !== "" && c !== null && c !== undefined));
    columnMap = autoMapColumns(rawHeaders);
    openMappingDialog();
  }

  document.getElementById("fileInput").addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (!file) return;
    document.getElementById("fileMeta").textContent = file.name;
    const reader = new FileReader();
    reader.onload = (ev) => parseWorkbookFromArrayBuffer(ev.target.result);
    reader.readAsArrayBuffer(file);
  });

  document.getElementById("loadSampleBtn").addEventListener("click", () => {
    document.getElementById("fileMeta").textContent = "Sample data";
    parseWorkbookFromString(SAMPLE_DATA_CSV);
  });

  /* ---------------------------------------------------------------------
   * Column mapping dialog
   * ------------------------------------------------------------------- */
  const mappingOverlay = document.getElementById("mappingOverlay");
  const mappingFields = document.getElementById("mappingFields");

  function openMappingDialog() {
    mappingFields.innerHTML = "";
    for (const field of Object.keys(FIELD_LABELS)) {
      const wrap = document.createElement("label");
      const select = document.createElement("select");
      select.dataset.field = field;
      const noneOpt = document.createElement("option");
      noneOpt.value = "-1";
      noneOpt.textContent = "— None —";
      select.appendChild(noneOpt);
      rawHeaders.forEach((h, idx) => {
        const opt = document.createElement("option");
        opt.value = String(idx);
        opt.textContent = h || `Column ${idx + 1}`;
        if (columnMap[field] === idx) opt.selected = true;
        select.appendChild(opt);
      });
      if (columnMap[field] === -1 || columnMap[field] === undefined) noneOpt.selected = true;
      wrap.textContent = FIELD_LABELS[field];
      wrap.appendChild(select);
      mappingFields.appendChild(wrap);
    }
    mappingOverlay.classList.remove("hidden");
  }

  document.getElementById("closeMappingBtn").addEventListener("click", () => {
    mappingOverlay.classList.add("hidden");
  });

  document.getElementById("confirmMappingBtn").addEventListener("click", () => {
    mappingFields.querySelectorAll("select").forEach((sel) => {
      columnMap[sel.dataset.field] = parseInt(sel.value, 10);
    });
    mappingOverlay.classList.add("hidden");
    buildBugsAndRender();
  });

  /* ---------------------------------------------------------------------
   * Build bug objects + derived TAT fields
   * ------------------------------------------------------------------- */
  function normalizePriority(raw) {
    const s = String(raw || "").trim().toLowerCase();
    if (s === "high") return "High";
    if (s === "medium") return "Medium";
    if (s === "low") return "Low";
    return "Unknown";
  }

  function getCell(row, field) {
    const idx = columnMap[field];
    if (idx === undefined || idx === -1) return "";
    return row[idx];
  }

  function buildBugs() {
    const built = [];
    rawRows.forEach((row, i) => {
      const idVal = getCell(row, "id");
      const created = parseDateValue(getCell(row, "created"));
      if (!created) return; // created date is mandatory to compute TAT
      let closedDate = parseDateValue(getCell(row, "closed"));
      if (!closedDate) closedDate = parseDateValue(getCell(row, "updated"));
      built.push({
        id: idVal !== "" && idVal !== undefined ? String(idVal) : String(i + 1),
        subject: String(getCell(row, "subject") || "(no subject)"),
        status: String(getCell(row, "status") || "").trim(),
        priority: normalizePriority(getCell(row, "priority")),
        created,
        closedDateRaw: closedDate,
        assignee: String(getCell(row, "assignee") || "").trim(),
        project: String(getCell(row, "project") || "").trim(),
        category: String(getCell(row, "category") || "").trim(),
      });
    });
    return built;
  }

  function computeDerived(list) {
    const holidaySet = new Set(settings.holidays.map((h) => h.date));
    const closedSet = new Set(settings.closedStatuses.map((s) => s.toLowerCase().trim()).filter(Boolean));
    const today = dateOnly(new Date());
    list.forEach((b) => {
      b.isClosed = closedSet.has(b.status.toLowerCase());
      const tatDays = settings.tat[b.priority];
      b.tatApplicable = !!tatDays;
      b.deadline = b.tatApplicable ? addWorkingDays(b.created, tatDays, holidaySet) : null;
      b.withinTAT = null;
      b.breachedActual = false;
      b.closureWorkingDays = null;
      if (b.tatApplicable) {
        if (b.isClosed && b.closedDateRaw) {
          b.withinTAT = b.closedDateRaw.getTime() <= b.deadline.getTime();
          b.closureWorkingDays = workingDaysBetween(b.created, b.closedDateRaw, holidaySet);
        } else if (!b.isClosed) {
          b.breachedActual = today.getTime() > b.deadline.getTime();
        }
      }
      const accepted = acceptedBreaches[b.id];
      b.breachAccepted = !!(accepted && b.breachedActual);
      b.breachAcceptedNote = b.breachAccepted ? accepted.note : "";
      b.breached = b.breachedActual && !b.breachAccepted;
    });
    return list;
  }

  function buildBugsAndRender() {
    bugs = computeDerived(buildBugs());
    document.getElementById("emptyState").classList.add("hidden");
    document.getElementById("dashboard").classList.remove("hidden");
    populateFilterOptions();
    renderAll();
  }

  /* ---------------------------------------------------------------------
   * Filters
   * ------------------------------------------------------------------- */
  const els = {
    dateRange: document.getElementById("filterDateRange"),
    priority: document.getElementById("filterPriority"),
    status: document.getElementById("filterStatus"),
    project: document.getElementById("filterProject"),
    assignee: document.getElementById("filterAssignee"),
    search: document.getElementById("filterSearch"),
  };

  function uniqueSorted(values) {
    return [...new Set(values.filter((v) => v !== "" && v !== undefined))].sort();
  }

  function populateFilterOptions() {
    const priorities = ["High", "Medium", "Low", "Unknown"].filter((p) => bugs.some((b) => b.priority === p));
    els.priority.innerHTML = "";
    priorities.forEach((p) => {
      const opt = document.createElement("option");
      opt.value = p; opt.textContent = p;
      els.priority.appendChild(opt);
    });
    els.priority.size = Math.min(Math.max(priorities.length, 2), 4);

    const statuses = uniqueSorted(bugs.map((b) => b.status));
    els.status.innerHTML = "";
    statuses.forEach((s) => {
      const opt = document.createElement("option");
      opt.value = s; opt.textContent = s;
      els.status.appendChild(opt);
    });
    els.status.size = Math.min(Math.max(statuses.length, 2), 5);

    const projects = uniqueSorted(bugs.map((b) => b.project));
    els.project.innerHTML = '<option value="">All</option>';
    projects.forEach((p) => {
      const opt = document.createElement("option");
      opt.value = p; opt.textContent = p;
      els.project.appendChild(opt);
    });

    const assignees = uniqueSorted(bugs.map((b) => b.assignee));
    els.assignee.innerHTML = '<option value="">All</option>';
    assignees.forEach((a) => {
      const opt = document.createElement("option");
      opt.value = a; opt.textContent = a;
      els.assignee.appendChild(opt);
    });
  }

  function selectedValues(select) {
    return Array.from(select.selectedOptions).map((o) => o.value);
  }

  function applyFilters() {
    const range = els.dateRange.value;
    const priorities = selectedValues(els.priority);
    const statuses = selectedValues(els.status);
    const project = els.project.value;
    const assignee = els.assignee.value;
    const search = els.search.value.trim().toLowerCase();

    let minDate = null;
    const today = dateOnly(new Date());
    if (range === "7" || range === "30" || range === "90") {
      minDate = new Date(today);
      minDate.setDate(minDate.getDate() - parseInt(range, 10));
    } else if (range === "mtd") {
      minDate = new Date(today.getFullYear(), today.getMonth(), 1);
    }

    return bugs.filter((b) => {
      if (minDate && b.created.getTime() < minDate.getTime()) return false;
      if (priorities.length && !priorities.includes(b.priority)) return false;
      if (statuses.length && !statuses.includes(b.status)) return false;
      if (project && b.project !== project) return false;
      if (assignee && b.assignee !== assignee) return false;
      if (search && !(b.id.toLowerCase().includes(search) || b.subject.toLowerCase().includes(search))) return false;
      return true;
    });
  }

  [els.dateRange, els.priority, els.status, els.project, els.assignee].forEach((el) =>
    el.addEventListener("change", renderAll)
  );
  els.search.addEventListener("input", renderAll);

  document.getElementById("resetFiltersBtn").addEventListener("click", () => {
    els.dateRange.value = "all";
    Array.from(els.priority.options).forEach((o) => (o.selected = false));
    Array.from(els.status.options).forEach((o) => (o.selected = false));
    els.project.value = "";
    els.assignee.value = "";
    els.search.value = "";
    renderAll();
  });

  /* ---------------------------------------------------------------------
   * Chart colour roles
   * ------------------------------------------------------------------- */
  function cssVar(name) {
    return getComputedStyle(document.documentElement).getPropertyValue(name).trim();
  }
  const CATEGORICAL_SLOTS = ["--series-1", "--series-2", "--series-3", "--series-4", "--series-5", "--series-6", "--series-7", "--series-8"];

  /* ---------------------------------------------------------------------
   * KPI + chart rendering
   * ------------------------------------------------------------------- */
  function destroyChart(key) {
    if (charts[key]) { charts[key].destroy(); delete charts[key]; }
  }

  function renderAll() {
    const filtered = applyFilters();
    renderKpis(filtered);
    renderPriorityTatChart(filtered);
    renderStatusDistChart(filtered);
    renderTrendChart(filtered);
    renderOpenAgingChart(filtered);
    renderBugTable(filtered);
    renderAllBugsTable(filtered);
  }

  function renderKpis(list) {
    const total = list.length;
    const closed = list.filter((b) => b.isClosed);
    const open = list.filter((b) => !b.isClosed);
    const closedTatApplicable = closed.filter((b) => b.tatApplicable && b.withinTAT !== null);
    const metTat = closedTatApplicable.filter((b) => b.withinTAT).length;
    const closurePct = closedTatApplicable.length ? (metTat / closedTatApplicable.length) * 100 : null;
    const breached = open.filter((b) => b.breached).length;
    const acceptedCount = open.filter((b) => b.breachAccepted).length;
    const closureTimes = closed.filter((b) => b.closureWorkingDays !== null).map((b) => b.closureWorkingDays);
    const avgClosure = closureTimes.length ? (closureTimes.reduce((a, c) => a + c, 0) / closureTimes.length) : null;

    const valueEl = document.getElementById("kpiClosureTatValue");
    const subEl = document.getElementById("kpiClosureTatSub");
    valueEl.textContent = closurePct === null ? "–" : `${closurePct.toFixed(1)}%`;
    subEl.textContent = closedTatApplicable.length
      ? `${metTat} of ${closedTatApplicable.length} closed bugs met TAT`
      : "No closed bugs with a valid priority yet";

    document.getElementById("kpiTotal").textContent = total;
    document.getElementById("kpiOpen").textContent = open.length;
    document.getElementById("kpiClosed").textContent = closed.length;
    document.getElementById("kpiBreachedValue").textContent = breached;
    document.getElementById("kpiBreachedSub").textContent = acceptedCount ? `+${acceptedCount} breach-accepted` : "";
    document.getElementById("kpiAvgClosure").textContent = avgClosure === null ? "–" : avgClosure.toFixed(1);
  }

  function renderPriorityTatChart(list) {
    const priorities = ["High", "Medium", "Low"];
    const met = [], missed = [], counts = [];
    priorities.forEach((p) => {
      const closed = list.filter((b) => b.priority === p && b.isClosed && b.tatApplicable && b.withinTAT !== null);
      const metCount = closed.filter((b) => b.withinTAT).length;
      const missedCount = closed.length - metCount;
      const total = closed.length || 1;
      met.push((metCount / total) * 100);
      missed.push((missedCount / total) * 100);
      counts.push({ metCount, missedCount, total: closed.length });
    });

    destroyChart("priorityTat");
    const ctx = document.getElementById("chartPriorityTat");
    charts.priorityTat = new Chart(ctx, {
      type: "bar",
      data: {
        labels: priorities,
        datasets: [
          { label: "Met TAT", data: met, backgroundColor: cssVar("--status-good"), stack: "s" },
          { label: "Missed TAT", data: missed, backgroundColor: cssVar("--status-critical"), stack: "s" },
        ],
      },
      options: {
        indexAxis: "y",
        responsive: true, maintainAspectRatio: false,
        scales: {
          x: { stacked: true, max: 100, ticks: { callback: (v) => v + "%" }, grid: { color: cssVar("--gridline") } },
          y: { stacked: true, grid: { display: false } },
        },
        plugins: {
          legend: { position: "bottom", labels: { color: cssVar("--text-secondary") } },
          tooltip: {
            callbacks: {
              label: (ctx) => {
                const i = ctx.dataIndex;
                const c = counts[i];
                const which = ctx.dataset.label === "Met TAT" ? c.metCount : c.missedCount;
                return `${ctx.dataset.label}: ${which} bug(s) (${ctx.parsed.x.toFixed(1)}%)`;
              },
            },
          },
        },
      },
    });

    renderTableView("priorityTat", ["Priority", "Closed", "Met TAT", "Missed TAT", "% within TAT"],
      priorities.map((p, i) => [p, counts[i].total, counts[i].metCount, counts[i].missedCount,
        counts[i].total ? ((counts[i].metCount / counts[i].total) * 100).toFixed(1) + "%" : "–"]));
  }

  function renderStatusDistChart(list) {
    const byStatus = {};
    list.forEach((b) => { byStatus[b.status || "(blank)"] = (byStatus[b.status || "(blank)"] || 0) + 1; });
    const entries = Object.entries(byStatus).sort((a, b) => b[1] - a[1]);
    const shown = entries.slice(0, 8);
    const colors = shown.map((_, i) => cssVar(CATEGORICAL_SLOTS[i % CATEGORICAL_SLOTS.length]));

    destroyChart("statusDist");
    const ctx = document.getElementById("chartStatusDist");
    charts.statusDist = new Chart(ctx, {
      type: "bar",
      data: {
        labels: shown.map((e) => e[0]),
        datasets: [{ label: "Bugs", data: shown.map((e) => e[1]), backgroundColor: colors }],
      },
      options: {
        indexAxis: "y",
        responsive: true, maintainAspectRatio: false,
        scales: {
          x: { grid: { color: cssVar("--gridline") }, ticks: { precision: 0 } },
          y: { grid: { display: false } },
        },
        plugins: { legend: { display: false } },
      },
    });

    renderTableView("statusDist", ["Status", "Count"], shown.map((e) => [e[0], e[1]]));
  }

  function renderTrendChart(list) {
    const holidaySet = new Set(settings.holidays.map((h) => h.date));
    const byMonth = {};
    list.filter((b) => b.isClosed && b.tatApplicable && b.withinTAT !== null).forEach((b) => {
      const key = `${b.closedDateRaw.getFullYear()}-${pad(b.closedDateRaw.getMonth() + 1)}`;
      if (!byMonth[key]) byMonth[key] = { met: 0, total: 0 };
      byMonth[key].total++;
      if (b.withinTAT) byMonth[key].met++;
    });
    const months = Object.keys(byMonth).sort();
    const pct = months.map((m) => (byMonth[m].met / byMonth[m].total) * 100);

    destroyChart("trend");
    const ctx = document.getElementById("chartTrend");
    charts.trend = new Chart(ctx, {
      type: "line",
      data: {
        labels: months,
        datasets: [{
          label: "Closure % within TAT",
          data: pct,
          borderColor: cssVar("--series-1"),
          backgroundColor: "color-mix(in srgb, " + cssVar("--series-1") + " 18%, transparent)",
          fill: true,
          tension: 0.25,
          pointRadius: 4,
          pointBackgroundColor: cssVar("--series-1"),
        }],
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        scales: {
          y: { min: 0, max: 100, ticks: { callback: (v) => v + "%" }, grid: { color: cssVar("--gridline") } },
          x: { grid: { display: false } },
        },
        plugins: {
          legend: { display: false },
          tooltip: {
            callbacks: {
              label: (ctx) => {
                const m = months[ctx.dataIndex];
                const d = byMonth[m];
                return `${d.met}/${d.total} met TAT (${ctx.parsed.y.toFixed(1)}%)`;
              },
            },
          },
        },
      },
    });
    void holidaySet;

    renderTableView("trend", ["Month", "Met", "Total", "% within TAT"],
      months.map((m) => [m, byMonth[m].met, byMonth[m].total, ((byMonth[m].met / byMonth[m].total) * 100).toFixed(1) + "%"]));
  }

  function renderOpenAgingChart(list) {
    const priorities = ["High", "Medium", "Low"];
    const onTrack = [], breachedArr = [], acceptedArr = [], counts = [];
    priorities.forEach((p) => {
      const open = list.filter((b) => b.priority === p && !b.isClosed && b.tatApplicable);
      const breachedCount = open.filter((b) => b.breached).length;
      const acceptedCount = open.filter((b) => b.breachAccepted).length;
      const onTrackCount = open.length - breachedCount - acceptedCount;
      onTrack.push(onTrackCount);
      breachedArr.push(breachedCount);
      acceptedArr.push(acceptedCount);
      counts.push({ onTrackCount, breachedCount, acceptedCount });
    });

    destroyChart("openAging");
    const ctx = document.getElementById("chartOpenAging");
    charts.openAging = new Chart(ctx, {
      type: "bar",
      data: {
        labels: priorities,
        datasets: [
          { label: "On track", data: onTrack, backgroundColor: cssVar("--status-good"), stack: "s" },
          { label: "Breached", data: breachedArr, backgroundColor: cssVar("--status-critical"), stack: "s" },
          { label: "Breach accepted", data: acceptedArr, backgroundColor: cssVar("--status-warning"), stack: "s" },
        ],
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        scales: {
          x: { grid: { display: false } },
          y: { stacked: true, ticks: { precision: 0 }, grid: { color: cssVar("--gridline") } },
        },
        plugins: { legend: { position: "bottom", labels: { color: cssVar("--text-secondary") } } },
      },
    });

    renderTableView("openAging", ["Priority", "On track", "Breached", "Breach accepted"],
      priorities.map((p, i) => [p, counts[i].onTrackCount, counts[i].breachedCount, counts[i].acceptedCount]));
  }

  function renderTableView(target, headers, rows) {
    const el = document.getElementById("table-" + target);
    if (!el) return;
    const thead = "<thead><tr>" + headers.map((h) => `<th>${h}</th>`).join("") + "</tr></thead>";
    const tbody = "<tbody>" + rows.map((r) => "<tr>" + r.map((c) => `<td>${c}</td>`).join("") + "</tr>").join("") + "</tbody>";
    el.innerHTML = `<table>${thead}${tbody}</table>`;
  }

  document.querySelectorAll(".table-toggle").forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = btn.dataset.target;
      const canvasWrap = btn.closest(".chart-card").querySelector(".chart-canvas-wrap");
      const tableEl = document.getElementById("table-" + target);
      const showingTable = !tableEl.classList.contains("hidden");
      tableEl.classList.toggle("hidden", showingTable);
      canvasWrap.classList.toggle("hidden", !showingTable);
      btn.textContent = showingTable ? "Table view" : "Chart view";
    });
  });

  /* ---------------------------------------------------------------------
   * Bugs table (open + breached focus)
   * ------------------------------------------------------------------- */
  let sortState = { key: "daysLeft", dir: 1 };

  function renderBugTable(list) {
    const holidaySet = new Set(settings.holidays.map((h) => h.date));
    const today = dateOnly(new Date());
    const rows = list.filter((b) => !b.isClosed).map((b) => {
      let daysLeft = null;
      if (b.tatApplicable) {
        daysLeft = b.breachedActual
          ? -workingDaysBetween(b.deadline, today, holidaySet)
          : workingDaysBetween(today, b.deadline, holidaySet);
      }
      return { ...b, daysLeft };
    });

    rows.sort((a, b) => {
      let av = a[sortState.key], bv = b[sortState.key];
      if (av instanceof Date) av = av.getTime();
      if (bv instanceof Date) bv = bv.getTime();
      if (av === null || av === undefined) av = -Infinity;
      if (bv === null || bv === undefined) bv = -Infinity;
      if (typeof av === "string") return av.localeCompare(bv) * sortState.dir;
      return (av - bv) * sortState.dir;
    });

    document.getElementById("bugTableCount").textContent = `${rows.length} open bug(s)`;
    const tbody = document.getElementById("bugTableBody");
    tbody.innerHTML = rows.map((b) => {
      const priorityTag = `<span class="tag tag-${b.priority.toLowerCase()}">${b.priority}</span>`;
      let daysLabel;
      if (b.daysLeft === null) {
        daysLabel = "–";
      } else if (b.breachAccepted) {
        daysLabel = `<span class="tag tag-accepted">${Math.abs(b.daysLeft)}d overdue</span>`;
      } else if (b.daysLeft < 0) {
        daysLabel = `<span class="tag tag-breached">${Math.abs(b.daysLeft)}d overdue</span>`;
      } else {
        daysLabel = `<span class="tag tag-ontrack">${b.daysLeft}d left</span>`;
      }
      let action = "";
      if (b.breachAccepted) {
        action = `<button class="btn-link" data-action="undo-breach" data-id="${escapeHtml(b.id)}" title="${escapeHtml(b.breachAcceptedNote || "")}">Undo accept</button>`;
      } else if (b.breached) {
        action = `<button class="btn-link" data-action="accept-breach" data-id="${escapeHtml(b.id)}">Accept breach</button>`;
      }
      return `<tr class="${b.breached ? "row-breached" : ""}">
        <td>${b.id}</td>
        <td>${escapeHtml(b.subject)}</td>
        <td>${priorityTag}</td>
        <td>${escapeHtml(b.status)}</td>
        <td>${formatDMY(b.created)}</td>
        <td>${b.deadline ? formatDMY(b.deadline) : "–"}</td>
        <td>${daysLabel}</td>
        <td>${escapeHtml(b.assignee)}</td>
        <td>${action}</td>
      </tr>`;
    }).join("");
  }

  function handleBreachActionClick(e) {
    const btn = e.target.closest("button[data-action]");
    if (!btn) return;
    const id = btn.dataset.id;
    if (btn.dataset.action === "accept-breach") {
      const note = window.prompt("Reason for accepting this breach (optional):", "") || "";
      acceptedBreaches[id] = { note, acceptedOn: toISO(dateOnly(new Date())) };
      saveAcceptedBreaches(acceptedBreaches);
    } else if (btn.dataset.action === "undo-breach") {
      delete acceptedBreaches[id];
      saveAcceptedBreaches(acceptedBreaches);
    }
    bugs = computeDerived(bugs);
    renderAll();
  }
  document.getElementById("bugTableBody").addEventListener("click", handleBreachActionClick);
  document.getElementById("allBugsTableBody").addEventListener("click", handleBreachActionClick);

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  }

  document.querySelectorAll("#bugTable thead th").forEach((th) => {
    const key = th.dataset.sort;
    if (!key) return;
    th.addEventListener("click", () => {
      if (sortState.key === key) sortState.dir *= -1;
      else { sortState.key = key; sortState.dir = 1; }
      renderAll();
    });
  });

  /* ---------------------------------------------------------------------
   * All Bugs table (every bug, closed + open, with TAT result)
   * ------------------------------------------------------------------- */
  let allBugsSortState = { key: "created", dir: -1 };

  function tatResultInfo(b) {
    if (!b.tatApplicable) return { label: "N/A", cls: "tag-na", rank: 5 };
    if (b.isClosed) {
      if (b.withinTAT === true) return { label: "Met TAT", cls: "tag-ontrack", rank: 3 };
      if (b.withinTAT === false) return { label: "Missed TAT", cls: "tag-breached", rank: 0 };
      return { label: "No closure date", cls: "tag-na", rank: 4 };
    }
    if (b.breachAccepted) return { label: "Breach Accepted", cls: "tag-accepted", rank: 1 };
    if (b.breached) return { label: "Breached", cls: "tag-breached", rank: 0 };
    return { label: "On Track", cls: "tag-ontrack", rank: 2 };
  }

  function renderAllBugsTable(list) {
    const rows = list.map((b) => ({ ...b, tatInfo: tatResultInfo(b) }));

    rows.sort((a, b) => {
      let av, bv;
      if (allBugsSortState.key === "tatResultSort") {
        av = a.tatInfo.rank; bv = b.tatInfo.rank;
      } else {
        av = a[allBugsSortState.key]; bv = b[allBugsSortState.key];
      }
      if (av instanceof Date) av = av.getTime();
      if (bv instanceof Date) bv = bv.getTime();
      if (av === null || av === undefined) av = -Infinity;
      if (bv === null || bv === undefined) bv = -Infinity;
      if (typeof av === "string") return av.localeCompare(bv) * allBugsSortState.dir;
      return (av - bv) * allBugsSortState.dir;
    });

    document.getElementById("allBugsCount").textContent = `${rows.length} bug(s)`;
    const tbody = document.getElementById("allBugsTableBody");
    tbody.innerHTML = rows.map((b) => {
      const priorityTag = `<span class="tag tag-${b.priority.toLowerCase()}">${b.priority}</span>`;
      const tatTag = `<span class="tag ${b.tatInfo.cls}">${escapeHtml(b.tatInfo.label)}</span>`;
      let action = "";
      if (!b.isClosed) {
        if (b.breachAccepted) {
          action = `<button class="btn-link" data-action="undo-breach" data-id="${escapeHtml(b.id)}" title="${escapeHtml(b.breachAcceptedNote || "")}">Undo accept</button>`;
        } else if (b.breached) {
          action = `<button class="btn-link" data-action="accept-breach" data-id="${escapeHtml(b.id)}">Accept breach</button>`;
        }
      }
      return `<tr>
        <td>${b.id}</td>
        <td>${escapeHtml(b.subject)}</td>
        <td>${priorityTag}</td>
        <td>${escapeHtml(b.status)}</td>
        <td>${formatDMY(b.created)}</td>
        <td>${b.isClosed && b.closedDateRaw ? formatDMY(b.closedDateRaw) : "–"}</td>
        <td>${b.deadline ? formatDMY(b.deadline) : "–"}</td>
        <td>${tatTag}</td>
        <td>${escapeHtml(b.assignee)}</td>
        <td>${action}</td>
      </tr>`;
    }).join("");
  }

  document.querySelectorAll("#allBugsTable thead th").forEach((th) => {
    const key = th.dataset.sort;
    if (!key) return;
    th.addEventListener("click", () => {
      if (allBugsSortState.key === key) allBugsSortState.dir *= -1;
      else { allBugsSortState.key = key; allBugsSortState.dir = 1; }
      renderAll();
    });
  });

  /* ---------------------------------------------------------------------
   * Settings dialog
   * ------------------------------------------------------------------- */
  const settingsOverlay = document.getElementById("settingsOverlay");
  const holidayListEl = document.getElementById("holidayList");

  function renderHolidayList() {
    holidayListEl.innerHTML = settings.holidays
      .sort((a, b) => a.date.localeCompare(b.date))
      .map((h, i) => `<li>${formatDMY(new Date(h.date))}${h.label ? " — " + escapeHtml(h.label) : ""}
        <button data-idx="${i}" aria-label="Remove holiday">&times;</button></li>`).join("");
    holidayListEl.querySelectorAll("button").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sorted = [...settings.holidays].sort((a, b) => a.date.localeCompare(b.date));
        sorted.splice(parseInt(btn.dataset.idx, 10), 1);
        settings.holidays = sorted;
        renderHolidayList();
      });
    });
  }

  function openSettings() {
    document.getElementById("tatHigh").value = settings.tat.High;
    document.getElementById("tatMedium").value = settings.tat.Medium;
    document.getElementById("tatLow").value = settings.tat.Low;
    document.getElementById("closedStatuses").value = settings.closedStatuses.join(", ");
    renderHolidayList();
    settingsOverlay.classList.remove("hidden");
  }

  document.getElementById("settingsBtn").addEventListener("click", openSettings);
  document.getElementById("closeSettingsBtn").addEventListener("click", () => settingsOverlay.classList.add("hidden"));

  document.getElementById("addHolidayBtn").addEventListener("click", () => {
    const input = document.getElementById("holidayInput");
    const label = document.getElementById("holidayLabel");
    const d = parseDateValue(input.value.trim());
    if (!d) { alert("Enter a valid date as DD-MM-YYYY"); return; }
    settings.holidays.push({ date: toISO(d), label: label.value.trim() });
    input.value = ""; label.value = "";
    renderHolidayList();
  });

  document.getElementById("applySettingsBtn").addEventListener("click", () => {
    settings.tat.High = parseInt(document.getElementById("tatHigh").value, 10) || DEFAULT_SETTINGS.tat.High;
    settings.tat.Medium = parseInt(document.getElementById("tatMedium").value, 10) || DEFAULT_SETTINGS.tat.Medium;
    settings.tat.Low = parseInt(document.getElementById("tatLow").value, 10) || DEFAULT_SETTINGS.tat.Low;
    settings.closedStatuses = document.getElementById("closedStatuses").value
      .split(",").map((s) => s.trim()).filter(Boolean);
    saveSettings(settings);
    settingsOverlay.classList.add("hidden");
    if (bugs.length) { bugs = computeDerived(bugs); renderAll(); }
  });

  /* ---------------------------------------------------------------------
   * Theme toggle
   * ------------------------------------------------------------------- */
  function applyTheme(theme) {
    document.documentElement.setAttribute("data-theme", theme);
    localStorage.setItem(THEME_KEY, theme);
    if (bugs.length) renderAll();
  }
  document.getElementById("themeBtn").addEventListener("click", () => {
    const current = document.documentElement.getAttribute("data-theme") || "light";
    applyTheme(current === "light" ? "dark" : "light");
  });
  applyTheme(localStorage.getItem(THEME_KEY) || "light");
})();

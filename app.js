(function () {
  "use strict";

  // Google Apps Script web app link (see google-script/Code.gs). When set, the page
  // reads the live data from Google Sheets and the Excel file is not needed.
  const DATA_URL = "https://script.google.com/macros/s/AKfycbzJmSVijqnDU8366gkEfQewCaMZUtyqMCRsZQ6444TPRTwM4ZVYy_qnFddGW3a56T5ciA/exec";

  // Sheets in the workbook
  const SHEET_LOG = "AI Connector Tracker";            // summary table + daily automation log (required)
  const SHEET_USAGE = "AI Usage Data";                 // member / task / tool log (required)
  const SHEET_LICENSE = "AI License & Access List";    // PIS ID, PDH, FH, location, department (optional)
  const SHEET_EXTERNAL = "External AI tools and method"; // tools built by other teams (optional)

  // PDH used when a name is not in the license list (this is MECH-007's PDH)
  const DEFAULT_PDH = "Shubham Kataria";
  const MAX_CARDS = 150;

  const els = {
    summary: document.getElementById("summary"),
    connectorTable: document.getElementById("connectorTable"),
    useCase: document.getElementById("useCase"),
    phaseFilter: document.getElementById("phaseFilter"),
    search: document.getElementById("search"),
    status: document.getElementById("status"),
    results: document.getElementById("results"),
  };

  let logs = [];       // daily log records (MECH-007)
  let usage = [];      // AI Usage Data records (MECH-007)
  let external = [];  // tools from other teams
  let people = new Map(); // name (lower case) -> { name, pis, pdh, loc, dept }
  let connectors = []; // summary table rows
  let totals = null;   // overall totals
  let connectorNote = ""; // footnote under the connector table
  let phases = [];        // phase values found in the daily log (e.g. Phase 2, Phase 3)

  // ---------- Small helpers ----------

  function norm(v) {
    return v == null ? "" : String(v).replace(/\s+/g, " ").trim();
  }

  // Works for real numbers ("2.0"), text ("2.0 hrs") and percentages ("64.4%")
  function num(v) {
    if (typeof v === "number") return v;
    const s = norm(v);
    if (!s) return NaN;
    const n = parseFloat(s.replace(/,/g, ""));
    if (isNaN(n)) return NaN;
    return s.includes("%") ? n / 100 : n;
  }

  function esc(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
    })[c]);
  }

  function short(s, n) {
    return s.length > n ? s.slice(0, n - 1) + "…" : s;
  }

  function fmt(n) {
    return isNaN(n) || n == null ? "-" : Number(n).toLocaleString(undefined, { maximumFractionDigits: 1 });
  }

  // Exact value (no rounding to one decimal), for the time-saved figures
  function fmtExact(n) {
    return isNaN(n) || n == null ? "-" : Number(n).toLocaleString(undefined, { maximumFractionDigits: 4 });
  }

  function pct(n) {
    return isNaN(n) || n == null ? "-" : (n * 100).toFixed(0) + "%";
  }

  function setStatus(msg, isError) {
    els.status.textContent = msg;
    els.status.classList.toggle("error", !!isError);
  }

  // Find the first row (within the top 60) that contains every label
  function findHeader(rows, labels) {
    const limit = Math.min(rows.length, 60);
    for (let i = 0; i < limit; i++) {
      const cells = rows[i].map((c) => norm(c).toLowerCase());
      if (labels.every((l) => cells.includes(l))) return i;
    }
    return -1;
  }

  // Names to look for in "Prompt / Tool Used" when the connector is "Other tools".
  // Order matters: the more specific names come first.
  const NAMED_TOOLS = [
    [/pivdc/i, "PiVDC"],
    [/pinavisworks/i, "PiNavisworks"],
    [/pyrevit\s*mep/i, "PyrevitMEP"],
    [/py-?revit/i, "Pyrevit"],
    [/dynamo/i, "Dynamo"],
    [/nonica\s*free/i, "Nonica free"],
    [/navisworks/i, "Navisworks"],
    [/bimlogiq/i, "Bimlogiq"],
  ];

  // Show the real tool name instead of "Other tools"
  function resolveTool(connector, ...texts) {
    const conn = norm(connector);
    if (conn.toLowerCase() !== "other tools") return conn || "Not recorded";
    const text = texts.map(norm).filter(Boolean).join(" ");
    if (/^no\s+(ai\s+)?(tool|automation)/i.test(text)) return "No automation tool";
    for (const [re, name] of NAMED_TOOLS) {
      if (re.test(text)) return name;
    }
    return "Other free tool (not named)";
  }

  // Excel date (serial number) or text date -> milliseconds, 0 if unknown
  function toDateMs(v) {
    if (typeof v === "number") return (v - 25569) * 86400000;
    const t = Date.parse(norm(v));
    return isNaN(t) ? 0 : t;
  }

  function fmtDate(ms) {
    return ms ? new Date(ms).toLocaleDateString() : "";
  }

  // Column index whose header exactly matches the label
  function colExact(headerRow, label) {
    return headerRow.findIndex((c) => norm(c).toLowerCase() === label);
  }

  // Column index whose header starts with the prefix
  function colOf(headerRow, prefix) {
    return headerRow.findIndex((c) => norm(c).toLowerCase().startsWith(prefix));
  }

  // ---------- Reading the workbook (read-only) ----------

  // Shared by the Excel file and the Google link: names = tab names, getRows(tab) = rows
  function loadFromRows(names, getRows) {
    const missing = [SHEET_LOG, SHEET_USAGE].filter((s) => !names.includes(s));
    if (missing.length) {
      throw new Error('Sheet not found: "' + missing.join('", "') + '". Found: ' + names.join(", "));
    }

    const rowsOf = (s) => (names.includes(s) ? getRows(s) : []);
    const logRows = rowsOf(SHEET_LOG);
    const usageRows = rowsOf(SHEET_USAGE);
    const licenseRows = rowsOf(SHEET_LICENSE);
    const externalRows = rowsOf(SHEET_EXTERNAL);

    parseSummary(logRows);
    buildPeople(licenseRows);   // license list first: it is the main source for PIS ID and PDH
    logs = parseLog(logRows);   // then fills any PIS IDs missing from the list
    usage = parseUsage(usageRows);
    external = parseExternal(externalRows);

    if (!logs.length && !usage.length) {
      throw new Error("No tasks found. Check that the header rows still say 'Automation By' and 'Task Description'.");
    }

    buildUI();
    const extNote = names.includes(SHEET_EXTERNAL)
      ? (external.length ? external.length + " external tools" : "external tools sheet is empty")
      : "no external tools sheet";
    setStatus(logs.length + " log tasks, " + usage.length + " usage entries loaded (" + extNote + ").");
  }

  // Summary: totals row (labels then values) and the connector table at the top
  function parseSummary(rows) {
    totals = { manual: NaN, ai: NaN, saved: NaN, eff: NaN };
    const labels = {
      "total manual time": "manual",
      "total ai time": "ai",
      "net time saved": "saved",
      "overall efficiency": "eff",
    };
    rows.forEach((r, i) => {
      r.forEach((c, col) => {
        const key = labels[norm(c).toLowerCase()];
        if (key && rows[i + 1]) totals[key] = num(rows[i + 1][col]);
      });
    });

    connectors = [];
    const h = findHeader(rows, ["ai connector", "tasks completed"]);
    if (h < 0) return;
    const head = rows[h];
    const nameCol = colExact(head, "ai connector");
    const tasksCol = colOf(head, "tasks completed");
    const manualCol = colOf(head, "manual time");
    const aiCol = colOf(head, "ai time");
    const savedCol = colOf(head, "time saved");
    const effCol = colOf(head, "efficiency");

    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i];
      const name = norm(r[nameCol]);
      if (!name) break;                    // table ends at first blank row
      if (name.toLowerCase() === "total") continue;
      // Footnote beside the row, e.g. what "Other tools" stands for
      const note = norm(r[effCol + 1]);
      if (note) connectorNote = note;
      connectors.push({
        name,
        tasks: num(r[tasksCol]),
        manual: num(r[manualCol]),
        ai: num(r[aiCol]),
        saved: num(r[savedCol]),
        eff: num(r[effCol]),
      });
    }
  }

  // Daily log: header has "Automation By" and "Task Description"
  function parseLog(rows) {
    const h = findHeader(rows, ["automation by", "task description"]);
    if (h < 0) return [];
    const head = rows[h];
    const c = {
      pis: colOf(head, "pis id"),
      by: colOf(head, "automation by"),
      connector: colOf(head, "ai connector"),
      discipline: colOf(head, "discipline"),
      task: colOf(head, "task description"),
      status: colOf(head, "status"),
      prompt: colOf(head, "prompt"),
      remarks: colOf(head, "remarks"),
      manual: colOf(head, "manual time"),
      ai: colOf(head, "ai time"),
      saved: colOf(head, "time saved"),
      date: colOf(head, "date"),
      phase: colOf(head, "phase"),
    };
    const get = (r, k) => (c[k] < 0 ? "" : norm(r[c[k]]));

    const out = [];
    rows.slice(h + 1).forEach((r) => {
      const by = get(r, "by");
      const task = get(r, "task");
      if (!by || !task) return; // skip blank rows and notes
      // The log also gives a PIS ID for each person; remember it for name lookups
      if (get(r, "pis")) addPerson(by, { pis: get(r, "pis") });
      out.push({
        source: "log",
        contact: null, // filled in after people are known
        rawName: by,
        rawPdh: "",
        task,
        taskKey: task.toLowerCase(),
        tool: resolveTool(get(r, "connector"), get(r, "prompt"), get(r, "remarks")),
        type: "",
        discipline: get(r, "discipline"),
        status: get(r, "status"),
        method: get(r, "prompt"),
        remarks: get(r, "remarks"),
        extra: {},
        manual: c.manual < 0 ? NaN : num(r[c.manual]),
        ai: c.ai < 0 ? NaN : num(r[c.ai]),
        saved: c.saved < 0 ? NaN : num(r[c.saved]),
        dateMs: c.date < 0 ? 0 : toDateMs(r[c.date]),
        phase: get(r, "phase"),
        connector: get(r, "connector"),
      });
    });
    return out;
  }

  // Second sheet: Member name / Task / Tool Used
  function parseUsage(rows) {
    const h = findHeader(rows, ["member name", "task"]);
    if (h < 0) return [];
    const head = rows[h];
    const c = {
      member: colOf(head, "member name"),
      task: colOf(head, "task"),
      tool: colOf(head, "tool used"),
      challenges: colOf(head, "challenges"),
      finding: colOf(head, "positive finding"),
      remarks: colOf(head, "remarks"),
    };
    const get = (r, k) => (c[k] < 0 ? "" : norm(r[c[k]]));

    const out = [];
    rows.slice(h + 1).forEach((r) => {
      const member = get(r, "member");
      const task = get(r, "task");
      if (!member || !task) return;
      out.push({
        source: "usage",
        contact: null,
        rawName: member,
        rawPdh: "",
        task,
        taskKey: task.toLowerCase(),
        tool: get(r, "tool") || "Not recorded",
        type: "",
        discipline: "",
        status: "",
        method: get(r, "tool"),
        remarks: [get(r, "finding"), get(r, "remarks"), get(r, "challenges")].filter(Boolean).join(" / "),
        extra: {},
      });
    });
    return out;
  }

  // Other teams' tools. Any extra column (e.g. Floor, Location) is shown automatically.
  function parseExternal(rows) {
    const h = findHeader(rows, ["task", "tools name"]);
    if (h < 0) return [];
    const head = rows[h];
    const c = {
      task: colExact(head, "task"),
      type: colExact(head, "type of task"),
      tool: colExact(head, "tools name"),
      member: colExact(head, "inventing member"),
      pis: colExact(head, "pis id"),
      pdh: colExact(head, "pdh"),
    };
    const used = Object.values(c);
    const extraCols = head
      .map((hd, i) => ({ label: norm(hd), i }))
      .filter((x) => x.label && !used.includes(x.i) && !/^sr\s*no/i.test(x.label));

    const get = (r, k) => (c[k] < 0 ? "" : norm(r[c[k]]));
    const out = [];
    rows.slice(h + 1).forEach((r) => {
      const task = get(r, "task");
      if (!task) return;
      const extra = {};
      extraCols.forEach((x) => {
        const v = norm(r[x.i]);
        if (v) extra[x.label] = v;
      });
      const tool = get(r, "tool") || "Not recorded";
      out.push({
        source: "external",
        contact: contactOf(get(r, "member"), get(r, "pdh"), get(r, "pis")),
        rawName: get(r, "member"),
        rawPdh: get(r, "pdh"),
        task,
        taskKey: task.toLowerCase(),
        tool,
        type: get(r, "type"),
        discipline: "",
        status: "",
        method: "",
        remarks: "",
        extra,
      });
    });
    return out;
  }

  // ---------- People: PIS ID and PDH ----------

  function addPerson(name, info) {
    const n = norm(name);
    if (!n) return;
    const k = n.toLowerCase();
    const cur = people.get(k) || { name: n, pis: "", pdh: "", loc: "", dept: "" };
    if (info.pis && !cur.pis) cur.pis = info.pis;
    if (info.pdh && !cur.pdh) cur.pdh = info.pdh;
    if (info.loc && !cur.loc) cur.loc = info.loc;
    if (info.dept && !cur.dept) cur.dept = info.dept;
    people.set(k, cur);
  }

  // License list is the main source for PIS ID and PDH
  function buildPeople(rows) {
    const h = findHeader(rows, ["name", "pis id"]);
    if (h >= 0) {
      const head = rows[h];
      const c = {
        name: colExact(head, "name"),
        pis: colExact(head, "pis id"),
        pdh: colExact(head, "pdh"),
        loc: colExact(head, "location"),
        dept: colExact(head, "department"),
      };
      const get = (r, k) => (c[k] < 0 ? "" : norm(r[c[k]]));
      rows.slice(h + 1).forEach((r) => {
        addPerson(get(r, "name"), {
          pis: get(r, "pis"),
          pdh: get(r, "pdh"),
          loc: get(r, "loc"),
          dept: get(r, "dept"),
        });
      });
    }
  }

  // Build a contact with PIS ID and PDH so that people with the same name stay distinct
  function contactOf(name, pdhOverride, pisOverride) {
    const n = norm(name);
    const p = people.get(n.toLowerCase()) || {};
    const pis = norm(pisOverride) || p.pis || "not listed";
    const pdh = norm(pdhOverride) || p.pdh || DEFAULT_PDH;
    const meta = [p.loc, p.dept].filter(Boolean).join(" · ");
    return {
      name: n,
      pis,
      pdh,
      meta,
      key: n.toLowerCase() + "|" + pis.toLowerCase() + "|" + pdh.toLowerCase(),
      label: n + " (PIS " + pis + ", PDH " + pdh + ")",
    };
  }

  // Fill contacts on internal records now that people are known
  function resolveInternal(list) {
    list.forEach((u) => {
      u.contact = contactOf(u.rawName, u.rawPdh);
      u.text = [u.contact.name, u.contact.pis, u.contact.pdh, u.task, u.tool, u.type, u.discipline,
        u.status, u.method, u.remarks].join(" ").toLowerCase();
    });
    return list;
  }

  // ---------- Building the page ----------

  function allInternal() {
    return logs.concat(usage);
  }

  function buildUI() {
    logs = resolveInternal(logs);
    usage = resolveInternal(usage);
    external.forEach((e) => {
      e.text = [e.contact.name, e.contact.pis, e.contact.pdh, e.task, e.tool, e.type,
        Object.values(e.extra).join(" ")].join(" ").toLowerCase();
    });

    renderSummary();
    renderConnectors();

    const counts = new Map();
    const titles = new Map();
    allInternal().forEach((u) => {
      counts.set(u.taskKey, (counts.get(u.taskKey) || 0) + 1);
      if (!titles.has(u.taskKey)) titles.set(u.taskKey, u.task);
    });
    const keys = [...counts.keys()].sort((a, b) => counts.get(b) - counts.get(a) || a.localeCompare(b));

    els.useCase.innerHTML = '<option value="">All use cases</option>';
    keys.forEach((k) => {
      const o = document.createElement("option");
      o.value = k;
      o.textContent = short(titles.get(k), 110) + " (" + counts.get(k) + ")";
      o.title = titles.get(k);
      els.useCase.appendChild(o);
    });

    // Phase dropdown: one option per phase found in the daily log
    // Phase 2 and Phase 3 always show; any other phase found in the sheet is added too
    phases = [...new Set(["Phase 2", "Phase 3", ...logs.map((l) => l.phase).filter(Boolean)])].sort();
    els.phaseFilter.innerHTML =
      '<option value="">All phases</option>' +
      phases.map((p) => '<option value="' + esc(p) + '">' + esc(p) + "</option>").join("");
    els.phaseFilter.disabled = phases.length === 0;

    els.useCase.disabled = false;
    els.search.disabled = false;
    render();
  }

  function renderSummary() {
    // With a phase chosen, the totals are worked out from that phase's log rows
    const t = logs.length ? phaseTotals(logsInPhase()) : totals; // always summed from the log rows, so All phases includes every phase
    if (!t) return;
    const stat = (label, value) =>
      '<div class="stat"><b>' + esc(value) + "</b><span>" + esc(label) + "</span></div>";
    els.summary.innerHTML =
      stat("Manual hours", fmt(t.manual)) +
      stat("AI hours", fmt(t.ai)) +
      stat("Hours saved", fmt(t.saved)) +
      stat("Overall efficiency", pct(t.eff));
  }

  function renderConnectors() {
    if (!connectors.length) {
      els.connectorTable.textContent = "No connector summary found in " + SHEET_LOG + ".";
      return;
    }
    const rows = connectors.map((c) =>
      "<tr><td>" + esc(c.name) + "</td><td>" + fmt(c.tasks) + "</td><td>" + fmt(c.manual) +
      "</td><td>" + fmt(c.ai) + "</td><td>" + fmt(c.saved) + "</td><td>" + pct(c.eff) + "</td></tr>"
    ).join("");
    els.connectorTable.innerHTML =
      "<table><thead><tr><th>AI connector</th><th>Tasks</th><th>Manual h</th><th>AI h</th><th>Saved h</th><th>Efficiency</th></tr></thead><tbody>" +
      rows + "</tbody></table>" +
      (connectorNote ? '<div class="meta">' + esc(connectorNote) + "</div>" : "");
  }

  // ---------- Phase filter ----------

  function selectedPhase() {
    return els.phaseFilter.value;
  }

  // Daily log rows for the chosen phase (all rows when no phase is chosen)
  function logsInPhase() {
    const p = selectedPhase();
    return p ? logs.filter((l) => l.phase === p) : logs;
  }

  function phaseTotals(list) {
    const sum = (k) => list.reduce((s, e) => s + (isNaN(e[k]) ? 0 : e[k]), 0);
    const manual = sum("manual");
    const ai = sum("ai");
    const saved = sum("saved");
    return { manual, ai, saved, eff: manual ? saved / manual : NaN };
  }

  // ---------- Searching ----------

  function terms() {
    return els.search.value.toLowerCase().split(/\s+/).filter(Boolean);
  }

  function matches(text, ts) {
    return ts.every((t) => text.includes(t));
  }

  function filteredInternal() {
    const key = els.useCase.value;
    const ts = terms();
    return allInternal().filter((u) => (!key || u.taskKey === key) && matches(u.text, ts));
  }

  function filteredExternal() {
    const ts = terms();
    return external.filter((e) => matches(e.text, ts));
  }

  // One card per use case, grouped by person (name + PIS ID + PDH)
  function groupByUseCase(list) {
    const groups = new Map();
    list.forEach((u) => {
      if (!groups.has(u.taskKey)) groups.set(u.taskKey, { title: u.task, entries: [] });
      groups.get(u.taskKey).entries.push(u);
    });

    const out = [...groups.values()];
    out.forEach((g) => {
      const people = new Map();
      const tools = new Map();
      const statuses = new Map();
      g.entries.forEach((e) => {
        const c = e.contact;
        if (!people.has(c.key)) people.set(c.key, { contact: c, count: 0 });
        people.get(c.key).count++;
        tools.set(e.tool, (tools.get(e.tool) || 0) + 1);
        if (e.status) statuses.set(e.status, (statuses.get(e.status) || 0) + 1);
      });
      g.people = [...people.values()].sort((a, b) => b.count - a.count);
      g.tools = [...tools.entries()].sort((a, b) => b[1] - a[1]);
      g.statuses = [...statuses.entries()];
      g.notes = g.entries
        .map((e) => e.method || e.remarks)
        .filter(Boolean)
        .filter((x, i, a) => a.indexOf(x) === i)
        .slice(0, 2);
    });
    // Most hours saved first (maximum saved hours of any entry in the use case)
    out.forEach((g) => {
      g.maxSaved = Math.max(0, ...g.entries.map((e) => (isNaN(e.saved) ? 0 : e.saved)));
    });
    out.sort((a, b) => b.maxSaved - a.maxSaved || b.entries.length - a.entries.length || a.title.localeCompare(b.title));
    return out;
  }

  // A card: the heading always shows; the details open when it is clicked
  function collapsibleCard(badge, title, body, extraClass) {
    return (
      '<details class="card' + (extraClass ? " " + extraClass : "") + '">' +
        "<summary>" + badge + " <strong>" + esc(short(title, 240)) + "</strong></summary>" +
        '<div class="card-body">' + body + "</div>" +
      "</details>"
    );
  }

  // Default view: top 3 log entries by hours saved (date is not used)
  function renderNews() {
    const top = logs
      .filter((e) => !isNaN(e.saved))
      .sort((a, b) => b.saved - a.saved)
      .slice(0, 3);

    if (!top.length) {
      els.results.innerHTML = '<div class="empty">Choose a use case or type keywords to search.</div>';
      setStatus("Nothing selected.");
      return;
    }

    els.results.innerHTML =
      '<h2 class="news-title">Top time-savers</h2>' +
      top.map((e, i) => {
        const extra = e.status ? "<dt>Status</dt><dd>" + esc(e.status) + "</dd>" : "";
        const body =
          '<div class="contact">Ask <strong>' + esc(e.contact.label) + "</strong> for help with this" +
            (e.contact.meta ? '<div class="meta">' + esc(e.contact.meta) + "</div>" : "") +
          "</div>" +
          "<dl>" +
            "<dt>Tool</dt><dd>" + esc(e.tool) + "</dd>" +
            "<dt>Time</dt><dd>" + fmtExact(e.manual) + " hrs manual → " + fmtExact(e.ai) + " hrs with AI</dd>" +
            extra +
          "</dl>";
        return collapsibleCard(
          '<span class="badge">#' + (i + 1) + " · saved " + fmtExact(e.saved) + " hrs</span>",
          e.task,
          body,
          "news"
        );
      }).join("") +
      '<div class="empty">Pick a use case or type keywords to see everything.</div>';
    setStatus("Showing the top 3 tasks by time saved. Pick a use case or search for more.");
  }

  function render() {
    if (!allInternal().length && !external.length) return;

    // Nothing chosen and nothing typed: show the news board
    if (!els.useCase.value && !terms().length) {
      renderNews();
      return;
    }

    const groups = groupByUseCase(filteredInternal());
    if (groups.length) {
      renderInternal(groups);
      return;
    }

    // Nothing in MECH-007: search the external tools sheet
    if (!terms().length && !els.useCase.value) {
      els.results.innerHTML = '<div class="empty">Choose a use case or type keywords to search.</div>';
      setStatus("Nothing selected.");
      return;
    }
    renderExternal();
  }

  function renderInternal(groups) {
    const shown = groups.slice(0, MAX_CARDS);
    els.results.innerHTML = shown.map((g, i) => {
      const main = g.people[0].contact;
      const others = g.people.slice(1).map((p) => esc(p.contact.label)).join("<br>");
      const tools = g.tools.map((t) => esc(t[0]) + " (" + t[1] + ")").join("; ");
      const statuses = g.statuses.map((s) => esc(s[0]) + " ×" + s[1]).join(", ");
      const notes = g.notes.map((x) => "<li>" + esc(short(x, 240)) + "</li>").join("");
      const body =
        '<div class="contact">Ask <strong>' + esc(main.label) + "</strong> for help with this" +
          (main.meta ? '<div class="meta">' + esc(main.meta) + "</div>" : "") +
          (others ? '<div class="meta">Also done by: ' + others + "</div>" : "") +
        "</div>" +
        "<dl>" +
          "<dt>AI connector / tool</dt><dd>" + tools + "</dd>" +
          (statuses ? "<dt>Status</dt><dd>" + statuses + "</dd>" : "") +
        "</dl>" +
        (notes ? '<div class="meta">How it was done / notes:</div><ul>' + notes + "</ul>" : "");
      return collapsibleCard(
        '<span class="badge">#' + (i + 1) + " · saved " + fmtExact(g.maxSaved) + " hrs</span>",
        g.title,
        body
      );
    }).join("") + (groups.length > MAX_CARDS
      ? '<div class="empty">Showing ' + MAX_CARDS + " of " + groups.length + " use cases. Add keywords to narrow down.</div>"
      : "");
    setStatus(groups.length + " use case(s) found.");
  }

  function renderExternal() {
    const hits = filteredExternal();
    if (!hits.length) {
      els.results.innerHTML =
        '<div class="empty">No entries found.<br><button type="button" id="addTaskBtn">Raise Query for assistance</button></div>';
      document.getElementById("addTaskBtn").addEventListener("click", () => {
        els.search.value = "";
        els.search.dispatchEvent(new Event("input")); // clears the search and re-enables the use-case list
        openTaskForm("");
      });
      setStatus("0 matches.");
      return;
    }

    const shown = hits.slice(0, MAX_CARDS);
    els.results.innerHTML =
      '<div class="empty">No match in MECH-007. Showing tools from other teams.</div>' +
      shown.map((e) => {
        const extras = Object.entries(e.extra)
          .map(([k, v]) => "<dt>" + esc(k) + "</dt><dd>" + esc(v) + "</dd>").join("");
        return (
          '<article class="card">' +
            '<span class="badge">Other team</span>' +
            "<h2>" + esc(short(e.task, 240)) + "</h2>" +
            '<div class="contact">Ask <strong>' + esc(e.contact.label) + "</strong> for help with this" +
              (e.contact.meta ? '<div class="meta">' + esc(e.contact.meta) + "</div>" : "") +
            "</div>" +
            "<dl>" +
              "<dt>Tool</dt><dd>" + esc(e.tool) + "</dd>" +
              (e.type ? "<dt>Type of task</dt><dd>" + esc(e.type) + "</dd>" : "") +
              extras +
            "</dl>" +
          "</article>"
        );
      }).join("") +
      (hits.length > MAX_CARDS
        ? '<div class="empty">Showing ' + MAX_CARDS + " of " + hits.length + " matches.</div>"
        : "");
    setStatus(hits.length + " match(es) in " + SHEET_EXTERNAL + ".");
  }

  // ---------- Add a new task (form in a pop-up) ----------

  let taskTypes = []; // options of the "Type of task" dropdown, read from the sheet

  function openTaskForm(prefill) {
    const form = document.getElementById("taskForm");
    form.reset();
    form.type.innerHTML =
      '<option value="">Choose...</option>' +
      taskTypes.map((t) => '<option value="' + esc(t) + '">' + esc(t) + "</option>").join("");
    form.task.value = prefill || "";
    document.getElementById("taskMsg").textContent = "";
    document.getElementById("taskModal").hidden = false;
    form.member.focus();
  }

  function closeTaskForm() {
    document.getElementById("taskModal").hidden = true;
  }

  function setupTaskForm() {
    const form = document.getElementById("taskForm");
    const msg = document.getElementById("taskMsg");
    const submit = document.getElementById("taskSubmit");

    document.getElementById("taskCancel").addEventListener("click", closeTaskForm);
    document.getElementById("taskModal").addEventListener("click", (e) => {
      if (e.target.id === "taskModal") closeTaskForm();
    });

    form.addEventListener("submit", async (e) => {
      e.preventDefault();
      const payload = {
        member: form.member.value.trim(),
        type: form.type.value,
        task: form.task.value.trim(),
        pis: form.pis.value.trim(),
        pdh: form.pdh.value.trim(),
      };
      if (!payload.member || !payload.task) {
        msg.textContent = "Please enter the member name and the task description.";
        return;
      }
      if (!DATA_URL) {
        msg.textContent = "The save link is not set up yet.";
        return;
      }

      msg.textContent = "Saving...";
      submit.disabled = true;
      try {
        // text/plain avoids a browser pre-check that Google Apps Script cannot answer
        const res = await fetch(DATA_URL, {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify(payload),
        });
        const out = await res.json();
        if (!out.ok) throw new Error(out.error || "save failed");
        msg.textContent = "Saved. Thank you!";
        setTimeout(closeTaskForm, 1200);
      } catch (err) {
        msg.textContent = "Could not confirm the save (" + err.message + "). Please check the sheet and try again.";
      } finally {
        submit.disabled = false;
      }
    });
  }

  // ---------- Add a usage log (form in a grey box above Use case) ----------

  let connectorOptions = []; // options of the AI Connector dropdown, read from the sheet

  function fillConnector() {
    const sel = document.getElementById("usageConnector");
    sel.innerHTML =
      '<option value="">Choose...</option>' +
      connectorOptions.map((c) => '<option value="' + esc(c) + '">' + esc(c) + "</option>").join("");
  }

  let statusOptions = []; // options of the Status dropdown, read from the sheet

  function fillStatus() {
    const sel = document.getElementById("usageStatus");
    sel.innerHTML =
      '<option value="">Choose...</option>' +
      statusOptions.map((s) => '<option value="' + esc(s) + '">' + esc(s) + "</option>").join("");
  }

  // After a successful save: green tick, thank you, and the saved details (read-only)
  function showUsageSuccess(form, out) {
    const v = (n) => form.elements[n].value.trim();
    const hours = out && out.hoursBenefit !== undefined && out.hoursBenefit !== "" ? out.hoursBenefit : "";
    document.getElementById("tY_tool").textContent = v("connector") + ": " + v("task");
    document.getElementById("tY_challenges").textContent = v("challenges");
    document.getElementById("tY_claude").textContent = v("claude");
    document.getElementById("tY_hours").textContent = hours;
    document.getElementById("tY_positive").textContent = v("positive");
    document.getElementById("thankModal").hidden = false;
  }
  function setupUsageForm() {
    const form = document.getElementById("usageForm");
    const msg = document.getElementById("usageMsg");
    const submit = document.getElementById("usageSubmit");

    document.getElementById("thankClose").addEventListener("click", () => {
      document.getElementById("usageBox").open = false; // close the usage log box
      location.reload(); // reset the website
    });

    // default the date to today (local time)
    const now = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    form.date.value = now.getFullYear() + "-" + pad(now.getMonth() + 1) + "-" + pad(now.getDate());

    // Yesterday / Today button: fills the date with yesterday, or back to today
    const fmtDay = (d) => d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
    const todayStr = fmtDay(now);
    const yesterdayStr = fmtDay(new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1));
    const toggle = document.getElementById("dateToggle");
    let showingYesterday = false;
    toggle.addEventListener("click", () => {
      showingYesterday = !showingYesterday;
      form.date.value = showingYesterday ? yesterdayStr : todayStr;
      toggle.textContent = showingYesterday ? "Today" : "Yesterday";
    });

    form.addEventListener("submit", async (e) => {
      e.preventDefault();
      const v = (n) => form.elements[n].value.trim();
      const payload = {
        kind: "usage",
        name: v("name"),
        pis: v("pis").toUpperCase(),
        date: v("date"),
        project: v("project"),
        connector: v("connector"),
        task: v("task"),
        manual: v("manual"),
        ai: v("ai"),
        status: v("status"),
        tool: v("tool"),
        challenges: v("challenges"),
        claude: v("claude"),
        positive: v("positive"),
      };
      if (!payload.name || !payload.task || !payload.date) {
        msg.textContent = "Please fill in the name, date and task description.";
        return;
      }
      if (!DATA_URL) {
        msg.textContent = "The save link is not set up yet.";
        return;
      }

      msg.textContent = "Saving...";
      submit.disabled = true;
      try {
        const res = await fetch(DATA_URL, {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify(payload),
        });
        const out = await res.json();
        if (!out.ok) throw new Error(out.error || "save failed");
        msg.textContent = "";
        const keepDate = form.date.value;
        showUsageSuccess(form, out);
        form.reset();
        form.date.value = keepDate;
      } catch (err) {
        msg.textContent = "Could not confirm the save (" + err.message + "). Please check the sheets and try again.";
      } finally {
        submit.disabled = false;
      }
    });
  }

  // ---------- Loading ----------

  function showLoader(show) {
    document.getElementById("loader").hidden = !show;
  }

  async function loadDefault() {
    showLoader(true);
    setStatus("Loading data...");
    // Give up after 20 seconds so the loader can never stay on screen
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 20000);
    try {
      if (DATA_URL) {
        const res = await fetch(DATA_URL, { signal: ctrl.signal });
        if (!res.ok) throw new Error("Google link returned " + res.status);
        const data = await res.json();
        if (data.error) throw new Error(data.error);
        taskTypes = Array.isArray(data.__taskTypes) ? data.__taskTypes : [];
        statusOptions = Array.isArray(data.__statusOptions) ? data.__statusOptions : [];
        connectorOptions = Array.isArray(data.__connectorOptions) ? data.__connectorOptions : [];
        fillConnector();
        fillStatus();
        loadFromRows(Object.keys(data), (s) => data[s] || []);
        return;
      }
      throw new Error("no data link is set");
    } catch (err) {
      setStatus("Could not load the data (" + err.message + ").", true);
    } finally {
      clearTimeout(timer);
      showLoader(false);
    }
  }

  // ---------- Events ----------

  let timer = null;
  els.search.addEventListener("input", () => {
    // Typing a search turns the use-case dropdown off; clearing the search turns it back on
    els.useCase.disabled = els.search.value.trim() !== "";
    if (els.useCase.disabled) els.useCase.value = "";
    clearTimeout(timer);
    timer = setTimeout(render, 120);
  });
  els.useCase.addEventListener("change", () => {
    // Choosing a use case turns the search off; "All use cases" turns it back on
    els.search.disabled = els.useCase.value !== "";
    if (els.search.disabled) els.search.value = "";
    render();
  });
  els.phaseFilter.addEventListener("change", renderSummary);

  loadDefault();
  setupTaskForm();
  setupUsageForm();
})();

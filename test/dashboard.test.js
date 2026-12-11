const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const model = require("../procurement-model.js");
const source = require("../procurement-source.js");

function dashboard({ signedIn = true, badSite = false, denied = false } = {}) {
  const nodes = new Map();
  const defaults = {
    tableWorkUnitFilter: "ALL", workUnitFilter: "ALL", tableStatusFilter: "ALL_STATUSES",
    statusFilter: "ALL_STATUSES", timePeriodFilter: "ALL_FISCAL_YEARS", tableReceivedSort: "RECEIVED_NEWEST"
  };
  class Element {
    constructor(id) {
      this.id = id;
      this.value = defaults[id] || "";
      this.options = [{ value: this.value }];
      this.dataset = {};
      this.hidden = false;
      this.style = {};
      this.classList = { add() {}, remove() {}, toggle() {}, contains() { return false; } };
      this.listeners = {};
      this.innerHTML = "";
      this.textContent = "";
      this.clientWidth = 220;
    }
    get scrollWidth() {
      const fontSize = parseFloat(this.style.fontSize) || 28;
      const contentWidth = Math.ceil(this.textContent.length * fontSize * 0.6);
      return this.style.whiteSpace === "normal" ? Math.min(contentWidth, this.clientWidth) : Math.max(contentWidth, this.clientWidth);
    }
    addEventListener(name, callback) { this.listeners[name] = callback; }
    setAttribute() {}
    replaceChildren(...children) { this.options = children; this.value = children[0]?.value || ""; this.innerHTML = ""; this.textContent = ""; }
    querySelectorAll() { return []; }
    contains() { return false; }
  }
  const document = {
    getElementById(id) { if (!nodes.has(id)) nodes.set(id, new Element(id)); return nodes.get(id); },
    addEventListener() {},
    body: new Element("body"),
    documentElement: { clientWidth: 1024 }
  };
  const history = { replaceState() {} };
  const config = { clientId: "client", tenantId: "tenant", authority: "https://login.example", redirectUri: "https://dashboard.example/", scopes: ["User.Read", "Sites.Read.All"] };
  const calls = [];
  const account = { username: "test@example.invalid" };
  const loginCalls = [];
  const tokenCalls = [];
  const downloads = [];
  let resizeObserver;
  const site = { id: "ilgov.sharepoint.com,ce704da6-6d94-4156-a828-4553989618f1,56820fe1-3a1b-476e-8632-8484ef007e9f", webUrl: badSite ? "https://ilgov.sharepoint.com/teams/Other" : "https://ilgov.sharepoint.com/teams/ISP-Procurement" };
  const list = { id: "249135c6-410d-4305-934e-09fa25cf0f45", displayName: "ISP Procurement Form Tracker", webUrl: "https://ilgov.sharepoint.com/teams/ISP-Procurement/Lists/ISP%20Procurement%20Form%20Tracker" };
  const items = [
    { id: "1", fields: { Request_x0020_Title: "<img src=x onerror=alert(1)>", Division: ["Patrol", "Forensics"], ProcurementStatusQuick: ["Complete", "Pending Vendor", "Liaison reviewing documents submitted", "Questions for Procurement"], InProgress_x002f_Complete: "In Progress", Overdue: "Overdue", Days_x0020_Left: 4, Amount: 0 } },
    { id: "2", fields: { Request_x0020_Title: "Second", Division: "Patrol", ProcurementStatusQuick: "Pending Liaison", InProgress_x002f_Complete: "Complete", Overdue: "", Amount: 10.75 } }
  ];
  class Msal {
    async initialize() {}
    async handleRedirectPromise() { return null; }
    getActiveAccount() { return signedIn ? account : null; }
    getAllAccounts() { return signedIn ? [account] : []; }
    setActiveAccount() {}
    async acquireTokenSilent(request) { tokenCalls.push(request); return { accessToken: "test-token" }; }
    async loginRedirect(request) { loginCalls.push(request); }
    async logoutRedirect() {}
  }
  const window = {
    PROCUREMENT_MODEL: model, PROCUREMENT_SOURCE: source, GRAPH_CONFIG: config,
    msal: { PublicClientApplication: Msal },
    location: { search: "", pathname: "/", hash: "" }, history,
    addEventListener() {}, removeEventListener() {}, innerHeight: 768,
    getComputedStyle: () => ({ fontSize: "28px" }),
    ResizeObserver: class {
      constructor(callback) { resizeObserver = callback; }
      observe() {}
    },
    XLSX: {
      utils: {
        book_new: () => ({ sheets: [] }),
        aoa_to_sheet: (rows) => ({ rows, "!ref": "A1:B2" }),
        encode_cell: ({ r, c }) => `${r}:${c}`,
        book_append_sheet: (book, sheet, name) => book.sheets.push({ name, sheet })
      },
      writeFile: (book, filename) => downloads.push({ book, filename })
    }
  };
  const context = vm.createContext({
    window, document, URL, URLSearchParams, AbortController, DOMException,
    sessionStorage: { getItem() { return null; }, setItem() {}, removeItem() {} },
    Option: class { constructor(text, value) { this.text = text; this.value = value; } },
    setTimeout, clearTimeout, setInterval() { return 1; }, clearInterval() {},
    fetch: async (url, options) => {
      calls.push({ url, options });
      if (denied && url.includes("/items")) return { ok: false, status: 403, headers: { get() { return null; } } };
      let payload;
      if (url.includes("/columns")) payload = { value: model.fieldNames.map((name) => ({
        name,
        ...(name === "Division" ? { choice: { choices: ["Patrol", "Forensics", "Justice Services"] } } : {}),
        ...(name === "ProcurementStatusQuick" ? { choice: { choices: ["Complete", "Pending Vendor", "Pending Evaluation"] } } : {})
      })) };
      else if (url.includes("/items")) payload = { value: items };
      else if (url.includes("/lists/")) payload = list;
      else payload = site;
      return { ok: true, status: 200, json: async () => payload };
    },
    console: { error() {}, info() {}, log() {}, warn() {} }
  });
  const app = fs.readFileSync(require.resolve("../app.js"), "utf8").replace("\ninitialize();", "\n");
  vm.runInContext(`${app}
    globalThis.dashboardTest = { initialize, render, state, exportData, signOut };`, context);
  return { api: context.dashboardTest, nodes, calls, tokenCalls, loginCalls, config, window, downloads, resize: () => resizeObserver() };
}

test("existing MSAL sign-in and delegated data retrieval render independent source fields", async () => {
  const app = dashboard();
  await app.api.initialize();
  assert.equal(app.tokenCalls.length, 1);
  assert.deepEqual(Array.from(app.tokenCalls[0].scopes), app.config.scopes);
  assert.equal(app.calls.length, 4);
  assert.ok(app.calls.every((call) => call.options.headers.Authorization === "Bearer test-token"));
  assert.equal(app.nodes.get("kpiStatusNew").textContent, "1");
  assert.equal(app.nodes.get("kpiStatusCompleted").textContent, "1");
  assert.equal(app.nodes.get("kpiOverdue").textContent, "1");
  assert.equal(app.nodes.get("kpiStatusInProgress").textContent, "1");
  assert.equal(app.nodes.get("kpiStatusPendingRedactions").textContent, "1");
  assert.equal(app.nodes.get("kpiDue10").textContent, "1");
  assert.equal(app.nodes.get("kpiDue5").textContent, "$10.75");
  assert.equal(app.nodes.get("kpiAvgDaysInProgress").textContent, "0");
  assert.match(app.nodes.get("procurementTableBody").innerHTML, /&lt;img src=x onerror=alert\(1\)&gt;/);
  assert.doesNotMatch(app.nodes.get("procurementTableBody").innerHTML, /<img/);
  assert.match(app.nodes.get("detailContent").innerHTML, /Days Left/);
  assert.match(app.nodes.get("trendTableBody").innerHTML, /No trend data/);
  assert.equal(app.nodes.get("dashboardShell").hidden, false);
  assert.ok(app.nodes.get("statusFilter").options.some((option) => option.value === "Pending Evaluation"));
  assert.ok(app.nodes.get("tableWorkUnitFilter").options.some((option) => option.value === "Justice Services"));
});

test("division and multi-choice status are display filters only", async () => {
  const app = dashboard();
  await app.api.initialize();
  app.nodes.get("tableWorkUnitFilter").value = "Forensics";
  app.nodes.get("statusFilter").value = "Pending Vendor";
  app.api.render();
  assert.equal(app.api.state.filtered.length, 1);
  assert.equal(app.api.state.filtered[0].id, "1");
  assert.equal(app.nodes.get("kpiStatusNew").textContent, "1");
  assert.equal(app.nodes.get("kpiStatusCompleted").textContent, "0");
  assert.equal(app.nodes.get("kpiStatusInProgress").textContent, "1");
  assert.equal(app.nodes.get("kpiStatusPendingRedactions").textContent, "1");
  assert.equal(app.nodes.get("kpiDue10").textContent, "1");
  assert.equal(app.nodes.get("kpiDue5").textContent, "$0.00");
  assert.equal(app.nodes.get("kpiAvgDaysInProgress").textContent, "0");
  assert.equal(app.nodes.get("kpiScopeSummary").textContent, "Showing 1 requests across current procurement filters.");
  assert.equal(app.api.state.records.length, 2);
});

test("average days open and empty KPI counts follow the current filters", async () => {
  const app = dashboard();
  await app.api.initialize();
  const day = (offset) => {
    const value = new Date();
    value.setDate(value.getDate() - offset);
    return `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2, "0")}-${String(value.getDate()).padStart(2, "0")}`;
  };
  app.api.state.records[0].submissionDay = day(3);
  app.api.state.records[1].progress = "In Progress";
  app.api.state.records[1].submissionDay = day(2);
  app.api.render();
  assert.equal(app.nodes.get("kpiAvgDaysInProgress").textContent, "2.5");
  app.nodes.get("tableWorkUnitFilter").value = "Forensics";
  app.api.render();
  assert.equal(app.nodes.get("kpiAvgDaysInProgress").textContent, "3");
  app.api.exportData("executive");
  const exported = Object.fromEntries(app.downloads[0].book.sheets[0].sheet.rows.slice(1));
  assert.equal(exported["Average Days Open"], 3);
  app.nodes.get("tableWorkUnitFilter").value = "Justice Services";
  app.api.render();
  for (const id of ["kpiStatusInProgress", "kpiStatusPendingRedactions", "kpiDue10", "kpiAvgDaysInProgress"]) {
    assert.equal(app.nodes.get(id).textContent, "0");
  }
  assert.equal(app.nodes.get("kpiDue5").textContent, "$0.00");
});

test("currency card fits filtered amounts and resizes without truncating", async () => {
  const app = dashboard();
  await app.api.initialize();
  app.api.state.records[0].amount = 123456789.27;
  app.api.state.records[1].amount = 0;
  const currency = app.nodes.get("kpiDue5");
  currency.clientWidth = 150;
  app.api.render();
  assert.equal(currency.textContent, "$123,456,789.27");
  assert.ok(parseFloat(currency.style.fontSize) < 28);
  assert.ok(currency.scrollWidth <= currency.clientWidth);
  currency.clientWidth = 300;
  app.resize();
  assert.equal(currency.style.fontSize, "");
  assert.ok(currency.scrollWidth <= currency.clientWidth);
  currency.clientWidth = 50;
  app.resize();
  assert.equal(currency.style.whiteSpace, "normal");
  assert.equal(currency.textContent, "$123,456,789.27");
  currency.clientWidth = 150;
  app.nodes.get("tableWorkUnitFilter").value = "Patrol";
  app.nodes.get("statusFilter").value = "Pending Liaison";
  app.api.render();
  assert.equal(currency.textContent, "$0.00");
  assert.equal(currency.style.fontSize, "");
});

test("monthly table and executive export use unique submissions and current completion status", async () => {
  const app = dashboard();
  await app.api.initialize();
  const record = (id, division, submission, progress, modified) => model.mapItem({
    id, fields: {
      Division: division, Submission_x0020_Date: submission,
      InProgress_x002f_Complete: progress, Modified: modified
    }
  });
  const first = record("1", "Forensics", "2025-01-05T10:00:00Z", "Complete", "2025-06-01T10:00:00Z");
  app.api.state.records = [
    first, first,
    record("2", "Patrol", "2025-01-08T10:00:00Z", "In Progress", "2025-07-01T10:00:00Z"),
    record("3", "Patrol", "2025-02-01T10:00:00Z", "In Progress", ""),
    record("4", "Patrol", "invalid", "Complete", "2025-02-01T10:00:00Z")
  ];
  app.api.render();
  assert.equal(app.nodes.get("trendTableBody").innerHTML,
    "<tr><td>2025-01</td><td>2</td><td>1</td></tr><tr><td>2025-02</td><td>1</td><td>0</td></tr>");
  app.nodes.get("tableWorkUnitFilter").value = "Patrol";
  app.api.render();
  assert.equal(app.nodes.get("trendTableBody").innerHTML,
    "<tr><td>2025-01</td><td>1</td><td>0</td></tr><tr><td>2025-02</td><td>1</td><td>0</td></tr>");
  app.api.exportData("executive");
  const rows = app.downloads[0].book.sheets.find((sheet) => sheet.name === "Submitted vs Completed").sheet.rows;
  assert.equal(JSON.stringify(rows), JSON.stringify([["Period", "Submitted", "Completed"], ["2025-01", 1, 0], ["2025-02", 1, 0]]));
});

test("no account invokes the existing MSAL redirect without requesting Graph data", async () => {
  const app = dashboard({ signedIn: false });
  await app.api.initialize();
  assert.equal(app.loginCalls.length, 1);
  assert.deepEqual(Array.from(app.loginCalls[0].scopes), app.config.scopes);
  assert.equal(app.loginCalls[0].prompt, "select_account");
  assert.equal(app.calls.length, 0);
});

test("exports filtered, all, work-unit and executive workbooks", async () => {
  const app = dashboard();
  await app.api.initialize();
  app.nodes.get("tableWorkUnitFilter").value = "Forensics";
  app.api.render();
  ["current", "all", "work-unit", "executive"].forEach((action) => app.api.exportData(action));
  assert.equal(app.downloads.length, 4);
  assert.equal(app.downloads[0].book.sheets[0].sheet.rows.length, 2);
  assert.equal(app.downloads[1].book.sheets[0].sheet.rows.length, 3);
  const executive = app.downloads[3].book.sheets;
  assert.deepEqual(executive.map((sheet) => sheet.name), [
    "Executive Summary", "Work Unit Summary", "Submitted vs Completed", "Overdue Requests", "Upcoming Deadlines"
  ]);
  assert.equal(executive[3].sheet.rows.length, 2);
  assert.equal(executive[4].sheet.rows[1][0], "N/A: no definition provided");
  const metrics = Object.fromEntries(executive[0].sheet.rows.slice(1));
  assert.equal(metrics["Pending Liaison Review"], 1);
  assert.equal(metrics["Awaiting Procurement"], 1);
  assert.equal(metrics["Awaiting Vendor"], 1);
  assert.equal(metrics["Total Dollar Amount"], 0);
  assert.equal(metrics["Average Days Open"], 0);
});

test("does not fetch or display records when preflight fails or delegated access is denied", async () => {
  const invalid = dashboard({ badSite: true });
  await invalid.api.initialize();
  assert.equal(invalid.calls.length, 1);
  assert.equal(invalid.nodes.get("dashboardShell").hidden, true);
  assert.match(invalid.nodes.get("authPrimaryMessage").textContent, /not the expected procurement site/);
  const denied = dashboard({ denied: true });
  await denied.api.initialize();
  assert.equal(denied.nodes.get("dashboardShell").hidden, true);
  assert.match(denied.nodes.get("authPrimaryMessage").textContent, /does not have permission/);
  assert.equal(denied.api.state.records.length, 0);
});

test("sign-out clears rendered procurement data and user-entered search", async () => {
  const app = dashboard();
  await app.api.initialize();
  app.nodes.get("searchInput").value = "sensitive search";
  await app.api.signOut();
  assert.equal(app.api.state.records.length, 0);
  assert.equal(app.nodes.get("procurementTableBody").innerHTML, "");
  assert.equal(app.nodes.get("detailContent").innerHTML, "");
  assert.equal(app.nodes.get("searchInput").value, "");
  assert.equal(app.nodes.get("dashboardShell").hidden, true);
});

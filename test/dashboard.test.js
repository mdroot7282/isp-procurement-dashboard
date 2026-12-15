const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const model = require("../procurement-model.js");
const source = require("../procurement-source.js");

function dashboard({
  signedIn = true, badSite = false, denied = false, empty = false,
  activeAccount, cachedAccounts, redirectAccount, tokenResult = {}, tokenError,
  itemPages, graphFailure, failItemPage = 0, graphIdentity, identityFailure, search = "", normalize = model.mapItem
} = {}) {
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
  const account = { username: "test@example.invalid", tenantId: "tenant", homeAccountId: "user.tenant", localAccountId: "user" };
  let selectedAccount = activeAccount === undefined ? signedIn ? account : null : activeAccount;
  const loginCalls = [];
  const tokenCalls = [];
  const downloads = [];
  const logs = [];
  let itemPage = 0;
  let resizeObserver;
  const site = { id: "ilgov.sharepoint.com,ce704da6-6d94-4156-a828-4553989618f1,56820fe1-3a1b-476e-8632-8484ef007e9f", webUrl: badSite ? "https://ilgov.sharepoint.com/teams/Other" : "https://ilgov.sharepoint.com/teams/ISP-Procurement" };
  const list = { id: "249135c6-410d-4305-934e-09fa25cf0f45", displayName: "ISP Procurement Form Tracker", webUrl: "https://ilgov.sharepoint.com/teams/ISP-Procurement/Lists/ISP%20Procurement%20Form%20Tracker" };
  const items = [
    { id: "1", fields: { Request_x0020_Title: "<img src=x onerror=alert(1)>", Division: ["Patrol", "Forensics"], ProcurementStatusQuick: ["Complete", "Pending Vendor", "Liaison reviewing documents submitted", "Questions for Procurement"], InProgress_x002f_Complete: "In Progress", Overdue: "Overdue", Days_x0020_Left: 4, Amount: 0 } },
    { id: "2", fields: { Request_x0020_Title: "Second", Division: "Patrol", ProcurementStatusQuick: "Pending Liaison", InProgress_x002f_Complete: "Complete", Overdue: "", Amount: 10.75 } }
  ];
  class Msal {
    async initialize() {}
    async handleRedirectPromise() { return redirectAccount ? { account: redirectAccount } : null; }
    getActiveAccount() { return selectedAccount; }
    getAllAccounts() { return cachedAccounts || (signedIn ? [account] : []); }
    setActiveAccount(value) { selectedAccount = value; }
    async acquireTokenSilent(request) {
      tokenCalls.push(request);
      if (tokenError) throw tokenError;
      return { accessToken: "test-token", account: selectedAccount, tenantId: "tenant", scopes: request.scopes, fromCache: true, ...tokenResult };
    }
    async loginRedirect(request) { loginCalls.push(request); }
    async logoutRedirect() {}
  }
  const window = {
    PROCUREMENT_MODEL: { ...model, mapItem: normalize }, PROCUREMENT_SOURCE: source, GRAPH_CONFIG: config,
    msal: { PublicClientApplication: Msal },
    location: { search, pathname: "/", hash: "" }, history,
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
      if (identityFailure && new URL(url).pathname === "/v1.0/me") {
        return {
          ok: false, status: identityFailure.status, headers: { get() { return null; } },
          json: async () => ({ error: { code: identityFailure.code, message: identityFailure.message } })
        };
      }
      if (url.includes("/items") && ((denied && itemPage === 0) || (graphFailure && itemPage === failItemPage))) {
        return {
          ok: false, status: graphFailure?.status || 403, headers: { get() { return null; } },
          json: async () => ({ error: { code: graphFailure?.code || "accessDenied", message: graphFailure?.message || "Graph denied this request." } })
        };
      }
      let payload;
      const columns = model.fieldNames.map((name) => ({
        name,
        ...(name === "Division" ? { choice: { choices: ["Patrol", "Forensics", "Justice Services"] } } : {}),
        ...(name === "ProcurementStatusQuick" ? { choice: { choices: ["Complete", "Pending Vendor", "Pending Evaluation"] } } : {})
      }));
      if (new URL(url).pathname === "/v1.0/me") payload = graphIdentity || { id: selectedAccount.localAccountId, userPrincipalName: selectedAccount.username };
      else if (url.includes("/columns")) payload = { value: columns };
      else if (url.includes("/items")) payload = itemPages ? itemPages[itemPage++] : { value: empty ? [] : items };
      else if (url.includes("/lists/")) payload = list;
      else payload = site;
      return { ok: true, status: 200, json: async () => payload };
    },
    console: { error: (...args) => logs.push(args), info() {}, log() {}, warn() {} }
  });
  const app = fs.readFileSync(require.resolve("../app.js"), "utf8").replace("\ninitialize();", "\n");
  vm.runInContext(`${app}
    globalThis.dashboardTest = { initialize, refresh, render, state, exportData, signOut };`, context);
  return { api: context.dashboardTest, nodes, calls, tokenCalls, loginCalls, config, window, downloads, logs, resize: () => resizeObserver() };
}

test("existing MSAL sign-in and delegated data retrieval render independent source fields", async () => {
  const app = dashboard();
  await app.api.initialize();
  assert.equal(app.tokenCalls.length, 1);
  assert.deepEqual(Array.from(app.tokenCalls[0].scopes), app.config.scopes);
  assert.equal(app.calls.length, 5);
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

test("empty live responses warn that full data access is not confirmed", async () => {
  const app = dashboard({ empty: true });
  await app.api.initialize();
  assert.equal(app.nodes.get("dashboardShell").hidden, false);
  assert.match(app.nodes.get("connectionStatusMessage").textContent, /zero procurement records.*Full data access is not confirmed/);
  assert.equal(app.nodes.get("connectionStatusMessage").className, "connection-status warning");
  assert.equal(app.nodes.get("diagLiveItemsLoaded").textContent, "0");
  assert.equal(app.api.state.records.length, 0);
  assert.equal(app.nodes.get("diagGraphStatus").textContent, "HTTP 200 (items)");
  assert.equal(app.nodes.get("diagItemPages").textContent, "1");
  assert.match(app.nodes.get("diagOutcome").textContent, /returned zero raw items/);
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
  assert.equal(invalid.calls.length, 2);
  assert.equal(invalid.nodes.get("dashboardShell").hidden, true);
  assert.match(invalid.nodes.get("authPrimaryMessage").textContent, /not the expected procurement site/);
  const denied = dashboard({ denied: true });
  await denied.api.initialize();
  assert.equal(denied.nodes.get("dashboardShell").hidden, true);
  assert.match(denied.nodes.get("authPrimaryMessage").textContent, /Graph denied this request/);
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
  assert.equal(app.nodes.get("diagSignedInUser").textContent, "N/A");
  assert.equal(app.nodes.get("diagRawRecords").textContent, "0");
  assert.equal(app.nodes.get("diagGraphRequests").textContent, "None");
});

test("redirect account wins, ambiguous cached accounts require selection, and foreign tenants never request Graph", async () => {
  const first = { username: "first@example.invalid", tenantId: "tenant", homeAccountId: "first.tenant", localAccountId: "first" };
  const second = { username: "second@example.invalid", tenantId: "tenant", homeAccountId: "second.tenant", localAccountId: "second" };
  const redirect = dashboard({ activeAccount: first, cachedAccounts: [first, second], redirectAccount: second });
  await redirect.api.initialize();
  assert.equal(redirect.api.state.account, second);
  assert.equal(redirect.tokenCalls[0].account, second);
  assert.equal(redirect.nodes.get("diagSignedInUser").textContent, second.username);

  const ambiguous = dashboard({ activeAccount: null, cachedAccounts: [first, second] });
  await ambiguous.api.initialize();
  assert.equal(ambiguous.loginCalls.length, 1);
  assert.equal(ambiguous.loginCalls[0].prompt, "select_account");
  assert.equal(ambiguous.tokenCalls.length, 0);
  assert.equal(ambiguous.calls.length, 0);

  const single = dashboard({ activeAccount: null, cachedAccounts: [second] });
  await single.api.initialize();
  assert.equal(single.tokenCalls[0].account, second);

  const foreign = dashboard({ activeAccount: { ...first, tenantId: "other-tenant" } });
  await foreign.api.initialize();
  assert.equal(foreign.calls.length, 0);
  assert.equal(foreign.tokenCalls.length, 0);
  assert.equal(foreign.nodes.get("diagGraphErrorCode").textContent, "account_tenant_mismatch");
});

test("token/account mismatches and consent failures stop before list retrieval and do not log authentication payloads", async () => {
  const differentAccount = { username: "other@example.invalid", tenantId: "tenant", homeAccountId: "other.tenant", localAccountId: "other" };
  for (const tokenResult of [{ account: differentAccount }, { tenantId: "other-tenant" }]) {
    const app = dashboard({ tokenResult });
    await app.api.initialize();
    assert.equal(app.calls.length, 0);
    assert.equal(app.api.state.records.length, 0);
    assert.equal(app.nodes.get("diagStage").textContent, "Access token acquisition");
    assert.equal(app.nodes.get("diagRawRecords").textContent, "0");
    assert.doesNotMatch(JSON.stringify(app.logs), /test-token/);
  }
  const error = new Error("Do not display this synthetic-access-token or client_secret=synthetic-secret");
  error.errorCode = "consent_required";
  const failed = dashboard({ tokenError: error });
  await failed.api.initialize();
  assert.equal(failed.calls.length, 0);
  assert.equal(failed.nodes.get("diagGraphErrorCode").textContent, "consent_required");
  assert.equal(failed.nodes.get("loginSignInButton").dataset.action, "continue");
  assert.doesNotMatch(JSON.stringify([...failed.nodes.values()].map((node) => node.textContent)), /synthetic-access-token|synthetic-secret/);
  assert.doesNotMatch(JSON.stringify(failed.logs), /synthetic-access-token|synthetic-secret/);
});

test("Graph verifies the token audience and actual user without local JWT decoding or scope-based data restrictions", async () => {
  const app = dashboard();
  await app.api.initialize();
  assert.equal(new URL(app.calls[0].url).pathname, "/v1.0/me");
  assert.match(app.nodes.get("diagGraphAudience").textContent, /Accepted by Microsoft Graph/);
  assert.match(app.nodes.get("diagGraphIdentity").textContent, /test@example.invalid/);
  const mismatched = dashboard({ graphIdentity: { id: "another-user", userPrincipalName: "other@example.invalid" } });
  await mismatched.api.initialize();
  assert.equal(mismatched.calls.length, 1);
  assert.equal(mismatched.nodes.get("diagGraphErrorCode").textContent, "graph_account_mismatch");
  assert.equal(mismatched.nodes.get("diagStage").textContent, "Graph identity verification");
  assert.equal(mismatched.api.state.records.length, 0);

  const rejected = dashboard({ identityFailure: {
    status: 401, code: "InvalidAuthenticationToken", message: "Access token validation failure. Invalid audience."
  } });
  await rejected.api.initialize();
  assert.equal(rejected.calls.length, 1);
  assert.equal(rejected.nodes.get("diagGraphStatus").textContent, "HTTP 401 (identity)");
  assert.match(rejected.nodes.get("diagGraphErrorMessage").textContent, /Invalid audience/);
  assert.equal(rejected.nodes.get("loginSignInButton").dataset.action, "continue");
  assert.equal(rejected.api.state.records.length, 0);

  const broaderScope = dashboard({ tokenResult: { scopes: ["User.Read", "Sites.ReadWrite.All"] } });
  await broaderScope.api.initialize();
  assert.equal(broaderScope.api.state.records.length, 2);
  assert.match(broaderScope.nodes.get("diagScopes").textContent, /Sites.ReadWrite.All/);
});

test("diagnostics trace all 130 unique records through pagination, deduplication, normalization and filtering", async () => {
  const items = Array.from({ length: 130 }, (_, index) => ({ id: String(index + 1), fields: { Title: `Synthetic ${index + 1}` } }));
  const next = "https://graph.microsoft.com/v1.0/sites/ilgov.sharepoint.com%2Cce704da6-6d94-4156-a828-4553989618f1%2C56820fe1-3a1b-476e-8632-8484ef007e9f/lists/249135c6-410d-4305-934e-09fa25cf0f45/items?$skiptoken=synthetic-private-cursor";
  const app = dashboard({ itemPages: [
    { value: items.slice(0, 100), "@odata.nextLink": next },
    { value: [items[0], ...items.slice(100)] }
  ] });
  await app.api.initialize();
  assert.equal(app.nodes.get("diagRawRecords").textContent, "131");
  assert.equal(app.nodes.get("diagUniqueRecords").textContent, "130");
  assert.equal(app.nodes.get("diagNormalizedRecords").textContent, "130");
  assert.equal(app.nodes.get("diagFilteredRecords").textContent, "130");
  assert.equal(app.nodes.get("diagItemPages").textContent, "2");
  assert.equal(app.nodes.get("diagMetadataPages").textContent, "1");
  assert.equal(app.nodes.get("diagSiteResolved").textContent, "Verified");
  assert.equal(app.nodes.get("diagListResolved").textContent, "Verified");
  assert.equal(app.nodes.get("diagGraphStatus").textContent, "HTTP 200 (items)");
  assert.match(app.nodes.get("diagOutcome").textContent, /130 normalized.*1 repeated item IDs/);
  assert.doesNotMatch(app.nodes.get("diagGraphRequests").textContent, /test-token|synthetic-private-cursor/);
  assert.equal(app.api.state.records.length, 130);
  assert.ok(app.calls.every(({ options }) => options.cache === "no-store" && options.credentials === "omit"));
  assert.ok(app.calls.every(({ url }) => !new URL(url).searchParams.has("$filter")));
});

test("diagnostics expose a URL status filter hiding records and Clear Filters restores them without refetching", async () => {
  const app = dashboard({ search: "?status=Pending%20Evaluation" });
  await app.api.initialize();
  assert.equal(app.nodes.get("diagRawRecords").textContent, "2");
  assert.equal(app.nodes.get("diagNormalizedRecords").textContent, "2");
  assert.equal(app.nodes.get("diagFilteredRecords").textContent, "0");
  assert.match(app.nodes.get("diagActiveFilters").textContent, /Status \(may come from URL\)/);
  assert.match(app.nodes.get("diagOutcome").textContent, /Display filters exclude 2/);
  assert.equal(app.api.state.records.length, 2);
  const requests = app.calls.length;
  app.nodes.get("clearFiltersButton").listeners.click();
  assert.equal(app.nodes.get("diagFilteredRecords").textContent, "2");
  assert.equal(app.nodes.get("diagActiveFilters").textContent, "None");
  assert.equal(app.calls.length, requests);
});

test("later-page Graph errors retain HTTP evidence and partial raw counts without displaying partial records or secrets", async () => {
  const next = "https://graph.microsoft.com/v1.0/sites/ilgov.sharepoint.com%2Cce704da6-6d94-4156-a828-4553989618f1%2C56820fe1-3a1b-476e-8632-8484ef007e9f/lists/249135c6-410d-4305-934e-09fa25cf0f45/items?$skiptoken=next";
  const app = dashboard({
    itemPages: [{ value: [{ id: "1", fields: { Title: "Synthetic only" } }], "@odata.nextLink": next }],
    graphFailure: { status: 403, code: "accessDenied", message: "Access denied; Bearer test-token; client_secret=synthetic-secret" },
    failItemPage: 1
  });
  await app.api.initialize();
  assert.equal(app.nodes.get("diagGraphStatus").textContent, "HTTP 403 (items)");
  assert.equal(app.nodes.get("diagGraphErrorCode").textContent, "accessDenied");
  assert.match(app.nodes.get("diagGraphErrorMessage").textContent, /Access denied/);
  assert.equal(app.nodes.get("diagSiteResolved").textContent, "Verified");
  assert.equal(app.nodes.get("diagListResolved").textContent, "Verified");
  assert.equal(app.nodes.get("diagItemPages").textContent, "1");
  assert.equal(app.nodes.get("diagRawRecords").textContent, "1");
  assert.equal(app.nodes.get("diagNormalizedRecords").textContent, "0");
  assert.equal(app.nodes.get("diagFilteredRecords").textContent, "0");
  assert.match(app.nodes.get("diagOutcome").textContent, /Stopped during Item retrieval/);
  assert.equal(app.api.state.records.length, 0);
  assert.equal(app.nodes.get("dashboardShell").hidden, true);
  assert.doesNotMatch(JSON.stringify([...app.nodes.values()].map((node) => node.textContent)), /test-token|synthetic-secret|Synthetic only/);
  assert.doesNotMatch(JSON.stringify(app.logs), /test-token|synthetic-secret|Synthetic only/);
});

test("normalization failures and malformed Graph payloads are not reported as successful empty datasets", async () => {
  const app = dashboard({ normalize: (item) => {
    if (item.id === "2") throw new Error("Synthetic normalization failure");
    return model.mapItem(item);
  } });
  await app.api.initialize();
  assert.equal(app.nodes.get("diagRawRecords").textContent, "2");
  assert.equal(app.nodes.get("diagUniqueRecords").textContent, "2");
  assert.equal(app.nodes.get("diagNormalizedRecords").textContent, "1");
  assert.equal(app.nodes.get("diagFilteredRecords").textContent, "0");
  assert.match(app.nodes.get("diagOutcome").textContent, /Stopped during Data normalization/);
  assert.equal(app.api.state.records.length, 0);

  const malformed = dashboard({ itemPages: [{}] });
  await malformed.api.initialize();
  assert.equal(malformed.nodes.get("diagGraphStatus").textContent, "HTTP 200 (items)");
  assert.match(malformed.nodes.get("diagOutcome").textContent, /Stopped during Item retrieval/);
  assert.equal(malformed.nodes.get("dashboardShell").hidden, true);
});

test("manual refresh bypasses the token cache while preserving the explicit account and delegated scopes", async () => {
  const app = dashboard();
  await app.api.initialize();
  assert.equal(app.tokenCalls[0].forceRefresh, false);
  await app.api.refresh({ forceRefresh: true });
  assert.equal(app.tokenCalls[1].forceRefresh, true);
  assert.equal(app.tokenCalls[1].account, app.api.state.account);
  assert.deepEqual(Array.from(app.tokenCalls[1].scopes), app.config.scopes);
  assert.match(app.nodes.get("diagTokenStatus").textContent, /MSAL cache/);
});

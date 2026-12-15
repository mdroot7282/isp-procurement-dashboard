const model = window.PROCUREMENT_MODEL;
const source = window.PROCUREMENT_SOURCE;
const config = window.GRAPH_CONFIG;
const byId = (id) => document.getElementById(id);
const elements = Object.fromEntries([
  "authShell", "dashboardShell", "authStateHeading", "authPrimaryMessage", "authSecondaryMessage",
  "authSpinner", "loginSignInButton", "authSecondaryButton", "signOutButton", "darkModeToggle",
  "refreshNowButton", "connectionStatusMessage", "lastUpdatedValue", "exportMenuButton", "exportMenu",
  "exportStatusMessage", "tableWorkUnitFilter", "workUnitFilter", "tableStatusFilter", "statusFilter",
  "timePeriodFilter", "customStartDate", "customEndDate", "searchInput", "clearFiltersButton",
  "tableReceivedSort", "kpiScopeSummary", "kpiStatusNew", "kpiStatusInProgress",
  "kpiStatusPendingRedactions", "kpiDue10", "kpiStatusCompleted", "kpiOverdue", "kpiDue5",
  "kpiAvgDaysInProgress", "divisionChartList", "statusChartList", "liaisonChartList", "trendTableBody",
  "procurementTableBody", "detailContent", "diagAuthStatus", "diagSignedInUser", "diagSiteResolved",
  "diagListResolved", "diagLiveItemsLoaded", "diagDataSource", "diagLastUpdated",
  "diagGraphStatus", "diagRawRecords", "diagUniqueRecords", "diagNormalizedRecords", "diagFilteredRecords",
  "diagItemPages", "diagMetadataPages", "diagGraphErrorCode", "diagGraphErrorMessage",
  "diagStage", "diagOutcome", "diagActiveFilters", "diagGraphRequests", "diagScopes",
  "diagTokenStatus", "diagTokenAccount", "diagRevision", "diagGraphIdentity", "diagGraphAudience",
  "diagTenant", "diagClientId", "diagRequestedScopes"
].map((id) => [id, byId(id)]));

function newAudit() {
  return {
    stage: "Not started", failed: false, complete: false, site: false, list: false,
    raw: 0, unique: 0, normalized: 0, filtered: 0, itemPages: 0, metadataPages: 0,
    graphStatus: "Not requested", errorCode: "None", errorMessage: "None",
    tokenStatus: "Not acquired", tokenAccount: "N/A", scopes: "Not acquired",
    graphIdentity: "Not verified", graphAudience: "Not verified by Graph", tokenTenant: "Not acquired", requests: []
  };
}

const state = { records: [], filtered: [], statusChoices: [], divisionChoices: [], selectedId: "", account: null, msal: null, timer: null, controller: null, loading: null, audit: newAudit() };
const redirectKey = "authenticationRedirectPending";
const refreshInterval = 5 * 60 * 1000;
const all = { division: "ALL", workUnit: "ALL", liaison: "ALL_STATUSES", status: "ALL_STATUSES", year: "ALL_FISCAL_YEARS" };
let menuHome = null;
let menuNextSibling = null;

function escapeHtml(value) {
  return String(value ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;")
    .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}

function setView(view, options = {}) {
  const dashboard = view === "dashboard";
  elements.authShell.hidden = dashboard;
  elements.dashboardShell.hidden = !dashboard;
  elements.authStateHeading.textContent = options.heading || (view === "loading" ? "Loading Live Procurement Data..." : "Secure Access Required");
  elements.authPrimaryMessage.textContent = options.primary || "";
  elements.authSecondaryMessage.textContent = options.secondary || "";
  elements.authSpinner.hidden = view !== "loading";
  elements.loginSignInButton.hidden = !options.action;
  elements.loginSignInButton.textContent = options.actionLabel || "Sign in with Microsoft";
  elements.loginSignInButton.dataset.action = options.action || "";
  elements.loginSignInButton.disabled = false;
  elements.authSecondaryButton.hidden = !options.signOut;
  elements.authSecondaryButton.textContent = "Sign Out";
  elements.authSecondaryButton.dataset.action = "signout";
}

function activeFilters() {
  return [
    ["Division", elements.tableWorkUnitFilter.value !== all.division],
    ["Work unit", elements.workUnitFilter.value !== all.workUnit],
    ["Liaison", elements.tableStatusFilter.value !== all.liaison],
    ["Status (may come from URL)", elements.statusFilter.value !== all.status],
    ["Fiscal year", elements.timePeriodFilter.value !== all.year],
    ["Submission date", Boolean(elements.customStartDate.value)],
    ["Need-by date", Boolean(elements.customEndDate.value)],
    ["Search", Boolean(elements.searchInput.value)]
  ].filter(([, enabled]) => enabled).map(([label]) => label).join(", ") || "None";
}

function diagnostics(auth = state.account ? "Signed in" : "Not signed in", updated) {
  const audit = state.audit;
  elements.diagAuthStatus.textContent = audit.failed && ["Microsoft session initialization", "Access token acquisition"].includes(audit.stage)
    ? "Authentication or token validation failed" : auth;
  elements.diagSignedInUser.textContent = state.account?.username || state.account?.name || "N/A";
  elements.diagSiteResolved.textContent = audit.site ? "Verified" : "Not verified";
  elements.diagListResolved.textContent = audit.list ? "Verified" : "Not verified";
  elements.diagLiveItemsLoaded.textContent = String(state.records.length);
  elements.diagDataSource.textContent = "Delegated Microsoft Graph";
  if (updated !== undefined) {
    elements.diagLastUpdated.textContent = updated || "Never";
    elements.lastUpdatedValue.textContent = updated || "Never";
  }
  elements.diagGraphStatus.textContent = audit.graphStatus;
  elements.diagRawRecords.textContent = String(audit.raw);
  elements.diagUniqueRecords.textContent = String(audit.unique);
  elements.diagNormalizedRecords.textContent = String(audit.normalized);
  elements.diagFilteredRecords.textContent = String(audit.filtered);
  elements.diagItemPages.textContent = String(audit.itemPages);
  elements.diagMetadataPages.textContent = String(audit.metadataPages);
  elements.diagGraphErrorCode.textContent = audit.errorCode;
  elements.diagGraphErrorMessage.textContent = audit.errorMessage;
  elements.diagStage.textContent = audit.stage;
  elements.diagScopes.textContent = audit.scopes;
  elements.diagTokenStatus.textContent = audit.tokenStatus;
  elements.diagTokenAccount.textContent = audit.tokenAccount;
  elements.diagTenant.textContent = `Configured: ${config?.tenantId || "unavailable"}; account: ${state.account?.tenantId || "unavailable"}; token metadata: ${audit.tokenTenant}`;
  elements.diagClientId.textContent = config?.clientId || "Unavailable";
  elements.diagRequestedScopes.textContent = config?.scopes?.join(", ") || "Unavailable";
  elements.diagGraphIdentity.textContent = audit.graphIdentity;
  elements.diagGraphAudience.textContent = audit.graphAudience;
  elements.diagRevision.textContent = `delegated-audit-2026-12-15; MSAL ${window.msal?.version || "version unavailable"}`;
  elements.diagActiveFilters.textContent = activeFilters();
  elements.diagGraphRequests.textContent = audit.requests.length
    ? audit.requests.slice(-20).map((entry) =>
      `${entry.kind}: ${entry.status}${entry.count === null ? "" : `; raw page count ${entry.count}`}${entry.requestId ? `; request-id ${entry.requestId}` : ""}\n${entry.url}`).join("\n\n")
    : "None";
  elements.diagOutcome.textContent = audit.failed
    ? `Stopped during ${audit.stage}. No partial records are displayed; counts describe this attempt before clearing the display.`
    : !audit.complete ? `In progress: ${audit.stage}.`
      : audit.raw === 0 ? "The data source returned zero raw items. No records reached normalization."
        : audit.normalized > audit.filtered ? `Display filters exclude ${audit.normalized - audit.filtered} normalized records. Use Clear Filters to show all loaded records.`
          : `All ${audit.normalized} normalized records are displayed.${audit.raw > audit.unique ? ` ${audit.raw - audit.unique} repeated item IDs were deduplicated.` : ""}`;
}

function diagnosticText(value, secret = "") {
  if (typeof value !== "string") return "";
  const text = secret ? value.split(secret).join("[redacted]") : value;
  return text.replace(/Bearer\s+\S+/gi, "Bearer [redacted]")
    .replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, "[redacted]")
    .replace(/((?:access_token|refresh_token|id_token|client_secret|password|authorization)\s*[:=]\s*)("[^"]*"|'[^']*'|[^\s&,;]+)/gi, "$1[redacted]")
    .slice(0, 800);
}

function reportFailure(error, message) {
  state.audit.failed = true;
  state.audit.errorCode = error.graphCode || (/^[a-z][a-z0-9_]{0,80}$/.test(error.errorCode || "") ? error.errorCode : error.name === "AbortError" ? "request_timeout" : "dashboard_error");
  state.audit.errorMessage = error.graphMessage || (error.procurementSourceVerificationFailed ? diagnosticText(error.message) : message);
  diagnostics();
  console.error(message, { code: state.audit.errorCode, httpStatus: error.graphStatus || null });
}

function sourceProgress(event) {
  const audit = state.audit;
  audit.stage = { site: "Site verification", list: "List verification", columns: "Column metadata", items: "Item retrieval" }[event.stage];
  if (event.stage === "site") audit.site = event.verified;
  if (event.stage === "list") audit.list = event.verified;
  if (event.metadataPages !== undefined) audit.metadataPages = event.metadataPages;
  if (event.itemPages !== undefined) audit.itemPages = event.itemPages;
  if (event.rawCount !== undefined) audit.raw = event.rawCount;
  if (event.uniqueCount !== undefined) audit.unique = event.uniqueCount;
  diagnostics();
}

async function initialize() {
  attachEvents();
  setView("loading", { secondary: "Verifying your Microsoft session before loading the procurement dashboard." });
  state.audit.stage = "Microsoft session initialization";
  diagnostics("Not signed in", "");
  try {
    if (!window.msal?.PublicClientApplication || !config?.clientId || !config?.tenantId || !config?.authority || !config?.redirectUri) {
      throw new Error("Microsoft Entra configuration or MSAL is unavailable.");
    }
    state.msal = new window.msal.PublicClientApplication({
      auth: {
        clientId: config.clientId,
        authority: config.authority,
        redirectUri: config.redirectUri,
        postLogoutRedirectUri: config.redirectUri,
        navigateToLoginRequestUrl: false
      },
      cache: { cacheLocation: "sessionStorage", storeAuthStateInCookie: false }
    });
    if (typeof state.msal.initialize === "function") await state.msal.initialize();
    let result;
    try {
      result = await state.msal.handleRedirectPromise();
    } finally {
      sessionStorage.removeItem(redirectKey);
    }
    state.account = result?.account || state.msal.getActiveAccount();
    if (!state.account) {
      const accounts = state.msal.getAllAccounts().filter((account) => account.tenantId?.toLowerCase() === config.tenantId.toLowerCase());
      if (accounts.length === 1) state.account = accounts[0];
    }
    if (!state.account) {
      await signIn();
      return;
    }
    if (state.account.tenantId?.toLowerCase() !== config.tenantId.toLowerCase()) {
      const error = new Error("Choose an account from the configured organizational tenant.");
      error.errorCode = "account_tenant_mismatch";
      throw error;
    }
    state.msal.setActiveAccount(state.account);
    diagnostics("Signed in");
    const status = new URLSearchParams(window.location.search).get("status");
    if (status && status !== "All Statuses") elements.statusFilter.dataset.initial = status;
    await refresh();
  } catch (error) {
    reportFailure(error, "Microsoft session initialization failed. Check the selected organizational account.");
    setView("error", { heading: "Authentication Unavailable", primary: "Microsoft authentication could not be initialized. Choose the same organizational account used in SharePoint.", action: "signin", signOut: Boolean(state.account) });
  }
}

async function signIn() {
  if (sessionStorage.getItem(redirectKey) === "true") {
    setView("loading", { heading: "Microsoft Sign-In In Progress", secondary: "Complete sign-in in this browser window." });
    return;
  }
  try {
    state.audit.stage = "Microsoft account selection";
    diagnostics("Selecting account");
    setView("loading", { secondary: "Redirecting to Microsoft sign-in." });
    sessionStorage.setItem(redirectKey, "true");
    await state.msal.loginRedirect({ scopes: config.scopes, redirectStartPage: config.redirectUri, prompt: "select_account" });
  } catch (error) {
    sessionStorage.removeItem(redirectKey);
    reportFailure(error, "Microsoft sign-in failed.");
    setView("error", { heading: "Authentication Unavailable", primary: "Microsoft sign-in failed.", action: "signin" });
  }
}

async function continueSignIn() {
  try {
    setView("loading", { secondary: "Redirecting to Microsoft sign-in." });
    sessionStorage.setItem(redirectKey, "true");
    await state.msal.acquireTokenRedirect({ scopes: config.scopes, account: state.account || undefined, redirectStartPage: config.redirectUri });
  } catch (error) {
    sessionStorage.removeItem(redirectKey);
    reportFailure(error, "Microsoft sign-in could not continue.");
    setView("error", { heading: "Authentication Unavailable", primary: "Microsoft sign-in could not continue.", action: "continue", actionLabel: "Continue Microsoft Sign-In", signOut: Boolean(state.account) });
  }
}

async function signOut() {
  if (state.timer) clearInterval(state.timer);
  state.timer = null;
  if (state.controller) state.controller.abort();
  clearRecords(true);
  const account = state.account || state.msal.getActiveAccount();
  state.account = null;
  state.audit = newAudit();
  diagnostics("Not signed in", "");
  setView("loading", { secondary: "Signing out." });
  try {
    await state.msal.logoutRedirect({ account, postLogoutRedirectUri: config.redirectUri });
  } catch (error) {
    reportFailure(error, "Microsoft sign-out failed.");
    setView("error", { heading: "Sign Out Failed", primary: "Microsoft sign-out did not complete.", action: "signout", actionLabel: "Retry Sign Out" });
  }
}

function wait(ms, signal) {
  return new Promise((resolve, reject) => {
    if (signal.aborted) {
      reject(new DOMException("Request aborted", "AbortError"));
      return;
    }
    const id = setTimeout(() => {
      signal.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    function onAbort() {
      clearTimeout(id);
      reject(new DOMException("Request aborted", "AbortError"));
    }
    signal.addEventListener("abort", onAbort, { once: true });
  });
}

async function graphFetch(token, url, signal) {
  const target = new URL(url);
  const safeUrl = new URL(url);
  for (const key of [...safeUrl.searchParams.keys()]) {
    if (!["$select", "$expand"].includes(key)) safeUrl.searchParams.set(key, "[redacted]");
  }
  const kind = /\/me$/.test(target.pathname) ? "identity" : /\/items$/.test(target.pathname) ? "items" : /\/columns$/.test(target.pathname) ? "columns" : /\/lists\//.test(target.pathname) ? "list" : "site";
  for (let attempt = 0; attempt < 3; attempt += 1) {
    let response;
    let data;
    if (signal.aborted) throw new DOMException("Request aborted", "AbortError");
    const entry = { kind, url: safeUrl.href, status: "Pending", count: null, requestId: "" };
    state.audit.requests.push(entry);
    state.audit.graphStatus = `Requesting ${kind}`;
    diagnostics();
    const request = new AbortController();
    const abort = () => request.abort();
    signal.addEventListener("abort", abort, { once: true });
    const timeout = setTimeout(abort, 45000);
    try {
      response = await fetch(url, {
        signal: request.signal, redirect: "error", cache: "no-store", credentials: "omit",
        headers: { Authorization: `Bearer ${token}`, Accept: "application/json" }
      });
      entry.status = `HTTP ${response.status}`;
      state.audit.graphStatus = `${entry.status} (${kind})`;
      const requestId = response.headers?.get("request-id");
      if (/^[\w.-]{1,128}$/.test(requestId || "")) entry.requestId = requestId;
      try {
        data = await response.json();
      } catch {
        const error = new Error("Microsoft Graph returned a non-JSON response.");
        error.graphStatus = response.status;
        error.graphCode = "invalid_graph_response";
        error.graphMessage = error.message;
        throw error;
      }
      entry.count = Array.isArray(data?.value) ? data.value.length : null;
    } catch (error) {
      if (signal.aborted) throw error;
      if (!response) {
        entry.status = "No HTTP response (network, CORS or timeout)";
        state.audit.graphStatus = `${entry.status} (${kind})`;
      }
      diagnostics();
      if (attempt === 2) throw error;
      await wait(1000 * (2 ** attempt), signal);
      continue;
    } finally {
      clearTimeout(timeout);
      signal.removeEventListener("abort", abort);
    }
    if ([429, 500, 502, 503, 504].includes(response.status) && attempt < 2) {
      const retryAfter = response.headers.get("Retry-After");
      const seconds = Number(retryAfter);
      const dateDelay = retryAfter ? Date.parse(retryAfter) - Date.now() : 0;
      const delay = retryAfter && Number.isFinite(seconds) ? seconds * 1000 : Math.max(0, dateDelay || 0);
      await wait(Math.max(delay, 1000 * (2 ** attempt)), signal);
      continue;
    }
    if (!response.ok) {
      const error = new Error(`Microsoft Graph request failed (${response.status}).`);
      error.graphStatus = response.status;
      error.graphCode = diagnosticText(data?.error?.code, token) || `HTTP_${response.status}`;
      error.graphMessage = diagnosticText(data?.error?.message, token) || error.message;
      throw error;
    }
    if (data?.error) {
      const error = new Error("Microsoft Graph returned an error payload.");
      error.graphStatus = response.status;
      error.graphCode = diagnosticText(data.error.code, token) || "graph_error_payload";
      error.graphMessage = diagnosticText(data.error.message, token) || error.message;
      throw error;
    }
    diagnostics();
    return { data };
  }
  throw new Error("Microsoft Graph retry limit reached.");
}

async function refresh({ forceRefresh = false } = {}) {
  if (state.loading) return state.loading;
  const controller = new AbortController();
  state.controller = controller;
  elements.refreshNowButton.disabled = true;
  elements.refreshNowButton.textContent = "Refreshing...";
  state.audit = newAudit();
  state.audit.stage = "Access token acquisition";
  diagnostics();
  state.loading = (async () => {
    try {
      const token = await state.msal.acquireTokenSilent({ scopes: config.scopes, account: state.account, forceRefresh });
      if (controller.signal.aborted) throw new DOMException("Request aborted", "AbortError");
      state.audit.tokenStatus = token.fromCache === true ? "Acquired from MSAL cache" : token.fromCache === false ? "Acquired from Microsoft Entra" : "Acquired (cache metadata unavailable)";
      state.audit.tokenAccount = token.account?.username || "Account metadata unavailable";
      state.audit.tokenTenant = token.tenantId || "Tenant metadata unavailable";
      state.audit.scopes = Array.isArray(token.scopes) ? token.scopes.map((scope) => diagnosticText(scope, token.accessToken)).join(", ") : "Scope metadata unavailable";
      if (!token.accessToken
        || (token.tenantId && token.tenantId.toLowerCase() !== config.tenantId.toLowerCase())
        || (token.account && (token.account.tenantId?.toLowerCase() !== config.tenantId.toLowerCase()
          || token.account.homeAccountId !== state.account.homeAccountId
          || token.account.localAccountId !== state.account.localAccountId))) {
        const error = new Error("The access token does not match the selected organizational account.");
        error.errorCode = "token_account_mismatch";
        throw error;
      }
      diagnostics();
      state.audit.stage = "Graph identity verification";
      const identity = (await graphFetch(token.accessToken, "https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName", controller.signal)).data;
      state.audit.graphAudience = "Accepted by Microsoft Graph (/me HTTP 200; token not decoded)";
      state.audit.graphIdentity = typeof identity?.id === "string"
        ? `${identity.userPrincipalName || "UPN not returned"} (${identity.id})` : "Graph returned no user object ID";
      if (typeof identity?.id !== "string" || identity.id.toLowerCase() !== state.account.localAccountId?.toLowerCase()) {
        const error = new Error("The Microsoft Graph user does not match the selected organizational account.");
        error.errorCode = "graph_account_mismatch";
        throw error;
      }
      const result = await source.read((url) => graphFetch(token.accessToken, url, controller.signal), model.fieldNames, { onProgress: sourceProgress });
      if (controller.signal.aborted || !state.account) return;
      state.audit.stage = "Data normalization";
      const records = [];
      for (const item of result.items) {
        records.push(model.mapItem(item));
        state.audit.normalized = records.length;
      }
      state.records = records;
      state.statusChoices = model.choices(result.columns.find((column) => column.name === "ProcurementStatusQuick")?.choice?.choices);
      state.divisionChoices = model.choices(result.columns.find((column) => column.name === "Division")?.choice?.choices);
      const updated = new Date().toLocaleString();
      elements.connectionStatusMessage.textContent = state.records.length === 0
        ? "Authenticated request completed, but zero procurement records were returned. Full data access is not confirmed; contact the administrator."
        : `Live SharePoint: ${state.records.length} records loaded for the verified Microsoft account.`;
      elements.connectionStatusMessage.className = state.records.length ? "connection-status live" : "connection-status warning";
      updateFilters();
      state.audit.stage = "Display filtering and rendering";
      render();
      state.audit.complete = true;
      state.audit.stage = "Complete";
      diagnostics("Signed in", updated);
      setView("dashboard");
      fitCurrency();
      if (!state.timer) state.timer = setInterval(() => { void refresh(); }, refreshInterval);
    } catch (error) {
      if (!state.account) return;
      clearRecords();
      state.audit.filtered = 0;
      elements.connectionStatusMessage.textContent = "Live procurement data is unavailable. Access could not be confirmed.";
      elements.connectionStatusMessage.className = "connection-status error";
      reportFailure(error, "Procurement retrieval failed. See the diagnostic stage, HTTP status and error code.");
      const interaction = Boolean(window.msal.InteractionRequiredAuthError && error instanceof window.msal.InteractionRequiredAuthError)
        || /interaction|consent|login/i.test(error.errorCode || "");
      let message = "Live procurement data could not be loaded. Contact the administrator or try again.";
      if (error.procurementSourceVerificationFailed) message = error.message;
      else if (["token_account_mismatch", "graph_account_mismatch"].includes(error.errorCode)) message = "The token or Graph account does not match the selected organizational account. Sign out and choose the account used in SharePoint.";
      else if (error.graphStatus === 403) message = "Microsoft Graph denied this request. Check the diagnostic Graph error and delegated consent; SharePoint browser access is a separate session.";
      else if (error.name === "AbortError") message = "The procurement data request timed out.";
      const needsSignIn = interaction || error.graphStatus === 401;
      if (needsSignIn && state.timer) {
        clearInterval(state.timer);
        state.timer = null;
      }
      setView("error", {
        heading: "Unable to Retrieve Live Procurement Data",
        primary: message,
        action: needsSignIn ? "continue" : "retry",
        actionLabel: needsSignIn ? "Continue Microsoft Sign-In" : "Try Again",
        signOut: true
      });
    } finally {
      elements.refreshNowButton.disabled = false;
      elements.refreshNowButton.textContent = "Refresh Now";
      state.controller = null;
      state.loading = null;
    }
  })();
  return state.loading;
}

function clearRecords(resetInputs = false) {
  state.records = [];
  state.filtered = [];
  state.statusChoices = [];
  state.divisionChoices = [];
  state.selectedId = "";
  for (const element of [
    elements.procurementTableBody, elements.detailContent, elements.trendTableBody,
    elements.divisionChartList, elements.statusChartList, elements.liaisonChartList
  ]) element.replaceChildren();
  for (const element of [
    elements.kpiStatusNew, elements.kpiStatusInProgress, elements.kpiStatusPendingRedactions,
    elements.kpiDue10, elements.kpiStatusCompleted, elements.kpiOverdue, elements.kpiDue5,
    elements.kpiAvgDaysInProgress, elements.kpiScopeSummary
  ]) element.textContent = "";
  updateFilters();
  if (resetInputs) {
    elements.searchInput.value = "";
    elements.customStartDate.value = "";
    elements.customEndDate.value = "";
    elements.exportStatusMessage.textContent = "";
    elements.exportStatusMessage.hidden = true;
  }
}

function updateSelect(element, values, placeholder, initial, preserveOrder = false) {
  const previous = initial || element.value;
  const options = [...new Set(values.filter((value) => typeof value === "string" && value !== ""))];
  if (!preserveOrder) options.sort((a, b) => a.localeCompare(b));
  const defaultValue = element.options[0]?.value || "";
  element.replaceChildren(new Option(placeholder, defaultValue), ...options.map((value) => new Option(value, value)));
  element.value = options.includes(previous) ? previous : defaultValue;
}

function updateFilters() {
  const records = state.records;
  updateSelect(elements.tableWorkUnitFilter, [...state.divisionChoices, ...records.flatMap((record) => record.divisions)], "All Requesting Divisions", undefined, true);
  updateSelect(elements.workUnitFilter, records.map((record) => record.workUnit), "All Requesting Work Units");
  updateSelect(elements.tableStatusFilter, records.map((record) => record.liaison), "All Liaisons");
  updateSelect(elements.statusFilter, [...state.statusChoices, ...records.flatMap((record) => record.statuses)], "All Statuses", elements.statusFilter.dataset.initial, true);
  delete elements.statusFilter.dataset.initial;
  updateSelect(elements.timePeriodFilter, records.map((record) => record.fiscalYear), "All Fiscal Years");
}

function filterRecords() {
  const division = elements.tableWorkUnitFilter.value;
  const workUnit = elements.workUnitFilter.value;
  const liaison = elements.tableStatusFilter.value;
  const status = elements.statusFilter.value;
  const year = elements.timePeriodFilter.value;
  const start = elements.customStartDate.value;
  const end = elements.customEndDate.value;
  const search = elements.searchInput.value.toLocaleLowerCase();
  const filtered = state.records.filter((record) =>
    (division === all.division || record.divisions.includes(division))
    && (workUnit === all.workUnit || record.workUnit === workUnit)
    && (liaison === all.liaison || record.liaison === liaison)
    && (status === all.status || record.statuses.includes(status))
    && (year === all.year || record.fiscalYear === year)
    && (!start || (record.submissionDay && record.submissionDay >= start))
    && (!end || (record.needByDay && record.needByDay <= end))
    && (!search || [record.id, record.title, record.requestTitle, record.requisition, ...record.divisions, record.workUnit, record.liaison, ...record.statuses]
      .some((value) => value.toLocaleLowerCase().includes(search)))
  );
  const direction = elements.tableReceivedSort.value === "RECEIVED_OLDEST" ? 1 : -1;
  return filtered.sort((a, b) => {
    if (!a.submissionDay) return b.submissionDay ? 1 : 0;
    if (!b.submissionDay) return -1;
    return direction * a.submissionDay.localeCompare(b.submissionDay);
  });
}

function render() {
  state.filtered = filterRecords();
  state.audit.filtered = state.filtered.length;
  diagnostics();
  if (!state.filtered.some((record) => record.id === state.selectedId)) state.selectedId = state.filtered[0]?.id || "";
  const metrics = model.metrics(state.filtered);
  elements.kpiStatusNew.textContent = String(metrics.active);
  elements.kpiStatusInProgress.textContent = String(metrics.pendingLiaison);
  elements.kpiStatusPendingRedactions.textContent = String(metrics.awaitingProcurement);
  elements.kpiDue10.textContent = String(metrics.awaitingVendor);
  elements.kpiStatusCompleted.textContent = String(metrics.completed);
  elements.kpiOverdue.textContent = String(metrics.overdue);
  elements.kpiDue5.textContent = currency(metrics.amount);
  elements.kpiDue5.title = currency(metrics.amount);
  fitCurrency();
  elements.kpiAvgDaysInProgress.textContent = metrics.averageDaysOpen.toLocaleString("en-US", { maximumFractionDigits: 2 });
  elements.kpiScopeSummary.textContent = `Showing ${metrics.total} requests across current procurement filters.`;
  renderChart(elements.divisionChartList, state.filtered, (record) => record.divisions);
  renderChart(elements.statusChartList, state.filtered, (record) => record.statuses);
  renderChart(elements.liaisonChartList, state.filtered, (record) => record.liaison ? [record.liaison] : []);
  renderTrend();
  renderTable();
  renderDetail();
  const params = new URLSearchParams(window.location.search);
  params.set("status", elements.statusFilter.value === all.status ? "All Statuses" : elements.statusFilter.value);
  window.history.replaceState({}, "", `${window.location.pathname}?${params}${window.location.hash}`);
}

function renderChart(target, records, select) {
  const counts = new Map();
  records.forEach((record) => [...new Set(select(record))].forEach((value) => counts.set(value, (counts.get(value) || 0) + 1)));
  const rows = [...counts].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
  if (!rows.length) {
    target.innerHTML = '<li class="placeholder">No data available for current filters.</li>';
    return;
  }
  const max = rows[0][1];
  target.innerHTML = rows.map(([label, count]) => `<li class="mini-chart-item"><div class="mini-chart-label">${escapeHtml(label)}</div><div class="mini-chart-track"><span class="mini-chart-bar" style="width:${Math.max(6, Math.round(count * 100 / max))}%"></span></div><div class="mini-chart-value">${count}</div></li>`).join("");
}

function trendRows(records) {
  const counts = new Map();
  const uniqueRecords = new Map(records.map((record) => [record.id, record]));
  uniqueRecords.forEach((record) => {
    if (record.submissionDay) {
      const month = record.submissionDay.slice(0, 7);
      if (!counts.has(month)) counts.set(month, { month, submitted: 0, completed: 0 });
      const row = counts.get(month);
      row.submitted += 1;
      if (record.progress === "Complete") row.completed += 1;
    }
  });
  return [...counts.values()].sort((a, b) => a.month.localeCompare(b.month));
}

function renderTrend() {
  const rows = trendRows(state.filtered);
  elements.trendTableBody.innerHTML = rows.length
    ? rows.map((row) => `<tr><td>${escapeHtml(row.month)}</td><td>${row.submitted}</td><td>${row.completed}</td></tr>`).join("")
    : '<tr><td colspan="3">No trend data available for current filters.</td></tr>';
}

function currency(value) {
  return value === null ? "" : value.toLocaleString("en-US", {
    style: "currency", currency: "USD", minimumFractionDigits: 2, maximumFractionDigits: 2
  });
}

function fitCurrency() {
  const element = elements.kpiDue5;
  element.style.fontSize = "";
  element.style.whiteSpace = "";
  const width = element.clientWidth;
  if (!width || element.scrollWidth <= width) return;
  const baseSize = parseFloat(window.getComputedStyle(element).fontSize);
  element.style.fontSize = `${Math.max(12, baseSize * width / element.scrollWidth * 0.98)}px`;
  if (element.scrollWidth > width) element.style.whiteSpace = "normal";
}

function renderTable() {
  if (!state.filtered.length) {
    elements.procurementTableBody.innerHTML = '<tr><td colspan="8">No procurement records match your search.</td></tr>';
    return;
  }
  elements.procurementTableBody.innerHTML = state.filtered.map((record) => `<tr data-record-id="${escapeHtml(record.id)}" class="${record.id === state.selectedId ? "selected" : ""}" tabindex="0">
    <td>${escapeHtml(record.requestTitle)}</td><td>${escapeHtml(record.divisions.join(", "))}</td>
    <td>${escapeHtml(record.workUnit)}</td><td>${escapeHtml(record.liaison)}</td>
    <td>${escapeHtml(record.submissionDate)}</td><td>${escapeHtml(record.needByDate)}</td>
    <td>${record.statuses.map((status) => `<span class="status-chip">${escapeHtml(status)}</span>`).join(" ")}</td>
    <td>${escapeHtml(currency(record.amount))}</td></tr>`).join("");
  elements.procurementTableBody.querySelectorAll("tr[data-record-id]").forEach((row) => {
    const select = () => { state.selectedId = row.dataset.recordId; renderTable(); renderDetail(); };
    row.addEventListener("click", select);
    row.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") { event.preventDefault(); select(); }
    });
  });
}

function renderDetail() {
  const record = state.filtered.find((item) => item.id === state.selectedId);
  if (!record) {
    elements.detailContent.innerHTML = '<p class="placeholder">Select a procurement request to view detailed information.</p>';
    return;
  }
  const details = [
    ["ID", record.id], ["Title", record.title], ["Request Title", record.requestTitle],
    ["Division", record.divisions.join(", ")], ["Bureau/Section/Troop/Zone/Lab/Work Unit", record.workUnit],
    ["Assigned Liaison", record.liaison], ["Procurement Status", record.statuses.join(", ")],
    ["In Progress/Complete", record.progress], ["Submission Date", record.submissionDate],
    ["Need by Date", record.needByDate], ["Overdue", record.overdue],
    ["Days Left", record.daysLeft === null ? "" : record.daysLeft], ["Fiscal Year", record.fiscalYear],
    ["Amount", currency(record.amount)], ["Address for Delivery or Use", record.deliveryAddress],
    ["Procurement Purpose", record.purpose], ["Request Description", record.description],
    ["Additional Aspects", record.additionalAspects], ["Requisition Number", record.requisition],
    ["SAP Number", record.sap], ["EMF Number", record.emf], ["Notes/Comments", record.notes], ["Modified", record.modified]
  ];
  elements.detailContent.innerHTML = `<h3>${escapeHtml(record.requestTitle)}</h3><div class="detail-grid">${details.map(([label, value]) => `<span class="detail-label">${escapeHtml(label)}</span><span>${escapeHtml(value)}</span>`).join("")}</div>`;
}

function attachEvents() {
  if (window.ResizeObserver) new window.ResizeObserver(fitCurrency).observe(elements.kpiDue5);
  window.addEventListener("resize", fitCurrency);
  if (document.fonts) document.fonts.ready.then(fitCurrency);
  const actions = { signin: signIn, continue: continueSignIn, retry: () => refresh({ forceRefresh: true }), signout: signOut };
  [elements.loginSignInButton, elements.authSecondaryButton].forEach((button) => button.addEventListener("click", () => {
    if (actions[button.dataset.action]) void actions[button.dataset.action]();
  }));
  elements.signOutButton.addEventListener("click", () => { void signOut(); });
  elements.refreshNowButton.addEventListener("click", () => { void refresh({ forceRefresh: true }); });
  elements.darkModeToggle.addEventListener("click", () => {
    document.body.classList.toggle("dark");
    const dark = document.body.classList.contains("dark");
    elements.darkModeToggle.setAttribute("aria-pressed", String(dark));
    elements.darkModeToggle.textContent = dark ? "Light Mode" : "Dark Mode";
  });
  [elements.tableWorkUnitFilter, elements.workUnitFilter, elements.tableStatusFilter, elements.statusFilter,
    elements.timePeriodFilter, elements.customStartDate, elements.customEndDate, elements.tableReceivedSort].forEach((element) => element.addEventListener("change", render));
  elements.searchInput.addEventListener("input", render);
  elements.clearFiltersButton.addEventListener("click", () => {
    elements.tableWorkUnitFilter.value = all.division;
    elements.workUnitFilter.value = all.workUnit;
    elements.tableStatusFilter.value = all.liaison;
    elements.statusFilter.value = all.status;
    elements.timePeriodFilter.value = all.year;
    elements.customStartDate.value = "";
    elements.customEndDate.value = "";
    elements.searchInput.value = "";
    render();
  });
  elements.exportMenuButton.addEventListener("click", () => setMenuOpen(elements.exportMenu.hidden));
  elements.exportMenuButton.addEventListener("keydown", (event) => {
    if (["ArrowDown", "Enter", " "].includes(event.key)) { event.preventDefault(); setMenuOpen(true, true); }
  });
  elements.exportMenu.addEventListener("click", (event) => {
    const button = event.target.closest(".export-menu-item");
    if (button) { setMenuOpen(false); exportData(button.dataset.exportAction); }
  });
  elements.exportMenu.addEventListener("keydown", (event) => {
    const items = [...elements.exportMenu.querySelectorAll(".export-menu-item")];
    if (event.key === "Escape") { event.preventDefault(); setMenuOpen(false); elements.exportMenuButton.focus(); return; }
    if (!["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key) || !items.length) return;
    event.preventDefault();
    const current = items.indexOf(document.activeElement);
    const index = event.key === "Home" ? 0 : event.key === "End" ? items.length - 1
      : (current + (event.key === "ArrowDown" ? 1 : -1) + items.length) % items.length;
    items[index].focus();
  });
  document.addEventListener("click", (event) => {
    if (!elements.exportMenu.hidden && !elements.exportMenu.contains(event.target) && !elements.exportMenuButton.contains(event.target)) setMenuOpen(false);
  });
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && !elements.exportMenu.hidden) { setMenuOpen(false); elements.exportMenuButton.focus(); }
  });
}

function positionMenu() {
  const rect = elements.exportMenuButton.getBoundingClientRect();
  const width = elements.exportMenu.offsetWidth || 228;
  const height = elements.exportMenu.offsetHeight;
  elements.exportMenu.style.left = `${Math.max(8, Math.min(rect.right - width, document.documentElement.clientWidth - width - 8))}px`;
  elements.exportMenu.style.top = `${rect.bottom + height + 4 > window.innerHeight - 8 ? Math.max(8, rect.top - height - 4) : rect.bottom + 4}px`;
}

function setMenuOpen(open, focus = false) {
  if (open) {
    menuHome = elements.exportMenu.parentElement;
    menuNextSibling = elements.exportMenu.nextSibling;
    document.body.appendChild(elements.exportMenu);
    elements.exportMenu.classList.add("export-menu--floating");
  }
  elements.exportMenu.hidden = !open;
  elements.exportMenuButton.setAttribute("aria-expanded", String(open));
  if (open) {
    positionMenu();
    window.addEventListener("resize", positionMenu);
    window.addEventListener("scroll", positionMenu, true);
    if (focus) elements.exportMenu.querySelector(".export-menu-item")?.focus();
  } else {
    window.removeEventListener("resize", positionMenu);
    window.removeEventListener("scroll", positionMenu, true);
    elements.exportMenu.classList.remove("export-menu--floating");
    if (menuHome) menuHome.insertBefore(elements.exportMenu, menuNextSibling?.parentNode === menuHome ? menuNextSibling : null);
  }
}

const exportColumns = [
  ["ID", (r) => r.id], ["Title", (r) => r.title], ["Request Title", (r) => r.requestTitle],
  ["Division", (r) => r.divisions.join(", ")], ["Work Unit", (r) => r.workUnit], ["Assigned Liaison", (r) => r.liaison],
  ["Submission Date", (r) => r.submissionDate], ["Need by Date", (r) => r.needByDate],
  ["Procurement Status", (r) => r.statuses.join(", ")], ["In Progress/Complete", (r) => r.progress],
  ["Overdue", (r) => r.overdue], ["Days Left", (r) => r.daysLeft], ["Fiscal Year", (r) => r.fiscalYear],
  ["Amount", (r) => r.amount], ["Requisition Number", (r) => r.requisition], ["SAP Number", (r) => r.sap],
  ["EMF Number", (r) => r.emf], ["Notes/Comments", (r) => r.notes]
];

function appendSheet(workbook, name, rows, used) {
  let base = String(name).replace(/[\\/?*[\]:]/g, " ").replace(/^'+|'+$/g, "").trim() || "Sheet";
  base = base.slice(0, 31);
  let candidate = base;
  let index = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${index++})`;
    candidate = base.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(candidate.toLowerCase());
  const sheet = window.XLSX.utils.aoa_to_sheet(rows);
  sheet["!autofilter"] = { ref: sheet["!ref"] };
  sheet["!freeze"] = { xSplit: 0, ySplit: 1, topLeftCell: "A2", activePane: "bottomLeft", state: "frozen" };
  sheet["!cols"] = (rows[0] || []).map((_, index) => ({
    wch: Math.max(10, Math.min(58, rows.reduce((width, row) => Math.max(width, String(row[index] ?? "").length + 2), 0)))
  }));
  (rows[0] || []).forEach((_, index) => {
    const cell = sheet[window.XLSX.utils.encode_cell({ r: 0, c: index })];
    if (cell) cell.s = {
      fill: { patternType: "solid", fgColor: { rgb: "0B2C4A" } },
      font: { color: { rgb: "FFFFFF" }, bold: true },
      border: { bottom: { style: "medium", color: { rgb: "B38728" } } },
      alignment: { horizontal: "left", vertical: "center" }
    };
  });
  window.XLSX.utils.book_append_sheet(workbook, sheet, candidate);
}

function exportData(action) {
  try {
    if (!window.XLSX?.utils) throw new Error("Excel export library is unavailable.");
    const workbook = window.XLSX.utils.book_new();
    const used = new Set();
    const dataRows = (records) => [exportColumns.map(([label]) => label), ...records.map((record) => exportColumns.map(([, select]) => select(record) ?? ""))];
    if (action === "current" || action === "all") {
      appendSheet(workbook, action === "all" ? "All Procurements" : "Filtered Procurements", dataRows(action === "all" ? state.records : state.filtered), used);
    } else if (action === "work-unit") {
      const groups = new Map();
      state.records.forEach((record) => {
        const key = record.workUnit;
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(record);
      });
      appendSheet(workbook, "Work Unit Summary", [["Work Unit", "Total Requests"], ...[...groups].map(([key, records]) => [key, records.length])], used);
      groups.forEach((records, unit) => appendSheet(workbook, unit || "Blank Work Unit", dataRows(records), used));
    } else if (action === "executive") {
      const metrics = model.metrics(state.filtered);
      appendSheet(workbook, "Executive Summary", [
        ["Metric", "Value"], ["Total Requests", metrics.total], ["Active Requests", metrics.active],
        ["Completed Requests", metrics.completed], ["Overdue Requests", metrics.overdue],
        ["Total Dollar Amount", metrics.amount], ["Pending Liaison Review", metrics.pendingLiaison],
        ["Awaiting Procurement", metrics.awaitingProcurement], ["Awaiting Vendor", metrics.awaitingVendor],
        ["Average Days Open", metrics.averageDaysOpen]
      ], used);
      const groups = new Map();
      state.filtered.forEach((record) => {
        if (!groups.has(record.workUnit)) groups.set(record.workUnit, []);
        groups.get(record.workUnit).push(record);
      });
      appendSheet(workbook, "Work Unit Summary", [
        ["Work Unit", "Total Requests", "Active Requests", "Completed Requests", "Overdue Requests"],
        ...[...groups].map(([unit, records]) => {
          const unitMetrics = model.metrics(records);
          return [unit, unitMetrics.total, unitMetrics.active, unitMetrics.completed, unitMetrics.overdue];
        })
      ], used);
      appendSheet(workbook, "Submitted vs Completed", [["Period", "Submitted", "Completed"], ...trendRows(state.filtered).map((row) => [row.month, row.submitted, row.completed])], used);
      appendSheet(workbook, "Overdue Requests", dataRows(state.filtered.filter((record) => record.overdue === "Overdue")), used);
      appendSheet(workbook, "Upcoming Deadlines", [["Upcoming Deadlines"], ["N/A: no definition provided"]], used);
    } else {
      throw new Error("Unsupported export action.");
    }
    const filename = `ISP_Procurement_Dashboard_${action}_${new Date().toISOString().slice(0, 10)}.xlsx`;
    window.XLSX.writeFile(workbook, filename, { compression: true });
    elements.exportStatusMessage.textContent = `Export complete: ${filename}`;
    elements.exportStatusMessage.className = "export-status success";
  } catch (error) {
    console.error("Export generation failed.", error);
    elements.exportStatusMessage.textContent = `Export failed: ${error.message}`;
    elements.exportStatusMessage.className = "export-status error";
  }
  elements.exportStatusMessage.hidden = false;
}

initialize();

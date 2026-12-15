(function registerProcurementSource(globalScope) {
  const graphRoot = "https://graph.microsoft.com/v1.0";
  const siteUrl = "https://ilgov.sharepoint.com/teams/ISP-Procurement";
  const expectedSiteId = "ilgov.sharepoint.com,ce704da6-6d94-4156-a828-4553989618f1,56820fe1-3a1b-476e-8632-8484ef007e9f";
  const sitePath = "/teams/ISP-Procurement";
  const listId = "249135c6-410d-4305-934e-09fa25cf0f45";
  const listName = "ISP Procurement Form Tracker";
  const listUrl = `${siteUrl}/Lists/ISP%20Procurement%20Form%20Tracker`;

  function verificationError(message) {
    const error = new Error(message);
    error.procurementSourceVerificationFailed = true;
    return error;
  }

  function normalizedUrl(value) {
    let url;
    try {
      url = new URL(value);
    } catch {
      throw verificationError("SharePoint metadata contains an invalid URL.");
    }
    if (url.protocol !== "https:" || url.username || url.password || url.search || url.hash) {
      throw verificationError("SharePoint metadata contains an invalid URL.");
    }
    let path;
    try {
      path = decodeURIComponent(url.pathname);
    } catch {
      throw verificationError("SharePoint metadata contains an invalid URL.");
    }
    return `${url.origin.toLowerCase()}${path.replace(/\/+$/, "").toLowerCase()}`;
  }

  async function inspect(fetchGraph, { onProgress } = {}) {
    onProgress?.({ stage: "site", verified: false });
    const site = (await fetchGraph(`${graphRoot}/sites/ilgov.sharepoint.com:${sitePath}?$select=id,webUrl`)).data;
    if (String(site?.id || "").toLowerCase() !== expectedSiteId
      || normalizedUrl(site.webUrl) !== normalizedUrl(siteUrl)) {
      throw verificationError("The resolved SharePoint site is not the expected procurement site.");
    }
    onProgress?.({ stage: "site", verified: true });

    const siteId = encodeURIComponent(site.id);
    const listEndpoint = `${graphRoot}/sites/${siteId}/lists/${listId}`;
    onProgress?.({ stage: "list", verified: false });
    const list = (await fetchGraph(`${listEndpoint}?$select=id,displayName,webUrl`)).data;
    if (String(list?.id || "").toLowerCase() !== listId
      || list?.displayName !== listName
      || normalizedUrl(list.webUrl) !== normalizedUrl(listUrl)) {
      throw verificationError("The resolved SharePoint list is not the expected procurement list.");
    }
    onProgress?.({ stage: "list", verified: true });

    const columns = [];
    const seen = new Set();
    const expectedPath = decodeURIComponent(new URL(`${listEndpoint}/columns`).pathname).toLowerCase();
    let nextUrl = `${listEndpoint}/columns?$select=id,name,displayName,hidden,readOnly,required,text,choice,currency,dateTime,personOrGroup,lookup,boolean,number`;

    onProgress?.({ stage: "columns", metadataPages: 0 });
    while (nextUrl) {
      let url;
      try {
        url = new URL(nextUrl);
      } catch {
        throw verificationError("The SharePoint column metadata pagination link is invalid.");
      }
      if (url.origin !== "https://graph.microsoft.com"
        || decodeURIComponent(url.pathname).toLowerCase() !== expectedPath
        || url.username || url.password || url.hash || seen.has(url.href) || seen.size >= 1000) {
        throw verificationError("The SharePoint column metadata pagination link is invalid.");
      }
      seen.add(url.href);
      const page = (await fetchGraph(url.href)).data;
      if (!Array.isArray(page?.value)) {
        throw verificationError("SharePoint column metadata is incomplete.");
      }
      columns.push(...page.value);
      onProgress?.({ stage: "columns", metadataPages: seen.size });
      nextUrl = page["@odata.nextLink"] || null;
    }
    if (!columns.length || columns.some((column) => !column.name)) {
      throw verificationError("SharePoint column metadata is incomplete.");
    }
    return { site, list, columns };
  }

  async function read(fetchGraph, fieldNames, options) {
    if (!Array.isArray(fieldNames) || !fieldNames.length || fieldNames.some((name) => !/^[A-Za-z0-9_]+$/.test(name))) {
      throw new Error("The requested procurement field configuration is invalid.");
    }
    const { site, list, columns } = await inspect(fetchGraph, options);
    const available = new Set(columns.map((column) => column.name));
    const missing = fieldNames.filter((name) => !available.has(name));
    if (missing.length) {
      throw verificationError(`The procurement list is missing required columns: ${missing.join(", ")}.`);
    }
    for (const name of ["Division", "ProcurementStatusQuick"]) {
      const column = columns.find((entry) => entry.name === name);
      if (!Array.isArray(column?.choice?.choices)) {
        throw verificationError(`The procurement list is missing choice metadata for ${name}.`);
      }
    }

    const endpoint = `${graphRoot}/sites/${encodeURIComponent(site.id)}/lists/${listId}/items`;
    const expectedPath = decodeURIComponent(new URL(endpoint).pathname).toLowerCase();
    const seenPages = new Set();
    const items = new Map();
    let rawCount = 0;
    let nextUrl = `${endpoint}?$select=id&$expand=fields($select=${fieldNames.join(",")})`;

    options?.onProgress?.({ stage: "items", itemPages: 0, rawCount: 0, uniqueCount: 0 });
    while (nextUrl) {
      let url;
      try {
        url = new URL(nextUrl);
      } catch {
        throw verificationError("The SharePoint item pagination link is invalid.");
      }
      if (url.origin !== "https://graph.microsoft.com"
        || decodeURIComponent(url.pathname).toLowerCase() !== expectedPath
        || url.username || url.password || url.hash || seenPages.has(url.href)) {
        throw verificationError("The SharePoint item pagination link is invalid.");
      }
      seenPages.add(url.href);
      const page = (await fetchGraph(url.href)).data;
      if (!Array.isArray(page?.value)) {
        throw new Error("SharePoint item data is incomplete.");
      }
      rawCount += page.value.length;
      options?.onProgress?.({ stage: "items", itemPages: seenPages.size, rawCount, uniqueCount: items.size });
      for (const item of page.value) {
        if (typeof item?.id !== "string" || !item.id || !item.fields || typeof item.fields !== "object") {
          throw new Error("A SharePoint list item is missing its ID or fields.");
        }
        if (items.has(item.id) && JSON.stringify(items.get(item.id).fields) !== JSON.stringify(item.fields)) {
          throw new Error("SharePoint returned conflicting versions of the same list item. Retry the refresh.");
        }
        items.set(item.id, item);
      }
      options?.onProgress?.({ stage: "items", itemPages: seenPages.size, rawCount, uniqueCount: items.size });
      nextUrl = page["@odata.nextLink"] || null;
    }
    return { site, list, columns, items: [...items.values()] };
  }

  const source = { inspect, read };
  if (typeof module !== "undefined" && module.exports) {
    module.exports = source;
  } else {
    globalScope.PROCUREMENT_SOURCE = source;
  }
})(typeof window !== "undefined" ? window : globalThis);

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const source = require("../procurement-source.js");
const mappings = require("../procurementFieldMappings.js");
const model = require("../procurement-model.js");

const site = {
  id: "ilgov.sharepoint.com,ce704da6-6d94-4156-a828-4553989618f1,56820fe1-3a1b-476e-8632-8484ef007e9f",
  webUrl: "https://ilgov.sharepoint.com/teams/ISP-Procurement"
};
const siteId = encodeURIComponent(site.id);
const list = {
  id: "249135c6-410d-4305-934e-09fa25cf0f45",
  displayName: "ISP Procurement Form Tracker",
  webUrl: "https://ilgov.sharepoint.com/teams/ISP-Procurement/Lists/ISP%20Procurement%20Form%20Tracker"
};
const columns = [{ name: "Title", displayName: "Title" }];
const requiredColumns = model.fieldNames.map((name) => ({
  name,
  ...(["Division", "ProcurementStatusQuick"].includes(name) ? { choice: { choices: [] } } : {})
}));

function graph(responses, calls = []) {
  return async (url) => {
    calls.push(url);
    assert.ok(responses.length, `Unexpected request: ${url}`);
    return { data: responses.shift() };
  };
}

test("inspects the intended site, list and all metadata pages without requesting items", async () => {
  const calls = [];
  const next = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${list.id}/columns?$skiptoken=next`;
  const result = await source.inspect(graph([
    site, list,
    { value: columns, "@odata.nextLink": next },
    { value: [{ name: "ActualInternalName", displayName: "Request Title" }] }
  ], calls));
  assert.deepEqual(result.columns.map((column) => column.name), ["Title", "ActualInternalName"]);
  assert.equal(calls.length, 4);
  assert.ok(calls.every((url) => !url.includes("/items")));
});

test("refuses a different site before requesting list metadata", async () => {
  for (const altered of [
    { ...site, webUrl: "https://ilgov.sharepoint.com/teams/another-site" },
    { ...site, id: "different-site-id" }
  ]) {
    const calls = [];
    await assert.rejects(source.inspect(graph([altered], calls)), /not the expected procurement site/);
    assert.equal(calls.length, 1);
  }
});

test("refuses mismatched list identity and list URLs outside the site", async () => {
  for (const altered of [
    { ...list, id: "another-id" },
    { ...list, displayName: "Another list" },
    { ...list, webUrl: "https://ilgov.sharepoint.com/teams/ISP-Procurement/Lists/Another" },
    { ...list, webUrl: "https://ilgov.sharepoint.com/teams/ISP-Procurement-other/Lists/Tracker" },
    { ...list, webUrl: "https://other.example/teams/ISP-Procurement/Lists/Tracker" }
  ]) {
    const calls = [];
    await assert.rejects(source.inspect(graph([site, altered], calls)), /not the expected procurement list/);
    assert.equal(calls.length, 2);
  }
});

test("refuses malformed metadata and untrusted or repeating pagination links", async () => {
  const ownPage = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${list.id}/columns?$skiptoken=next`;
  for (const page of [
    {},
    { value: [] },
    { value: columns, "@odata.nextLink": "https://other.example/columns" },
    { value: columns, "@odata.nextLink": `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${list.id}/items` },
    { value: columns, "@odata.nextLink": ownPage }
  ]) {
    const responses = [site, list, page];
    if (page["@odata.nextLink"] === ownPage) {
      responses.push(page);
    }
    await assert.rejects(source.inspect(graph(responses)), /metadata|pagination/i);
  }
});

test("uses verified internal names for procurement fields and excludes legacy and personal mappings", () => {
  assert.equal(mappings.fields.submissionDate.internalName, "Submission_x0020_Date");
  assert.equal(mappings.fields.division.dataType, "multiChoice");
  assert.equal(mappings.fields.workUnit.internalName, "Bureau_x002f_Section_x002f_Troop");
  assert.equal(mappings.fields.status.internalName, "ProcurementStatusQuick");
  assert.equal(mappings.fields.status.dataType, "multiChoice");
  assert.equal(mappings.fields.progress.internalName, "InProgress_x002f_Complete");
  assert.equal(mappings.fields.assignedLiaison.dataType, "choice");
  const definitions = JSON.stringify(mappings);
  assert.doesNotMatch(definitions, /FOIA|FOIR|DCI|Audience|Email|Full_x0020_Name/i);
});

test("dashboard source and configuration contain no legacy data dependencies", () => {
  for (const file of ["app.js", "index.html", "style.css", "procurement-source.js", "procurement-model.js", "procurementFieldMappings.js", "graph-config.js"]) {
    const contents = fs.readFileSync(path.join(__dirname, "..", file), "utf8");
    assert.doesNotMatch(contents, /foia|foir|\bdci\b/i, `${file} contains a legacy reference`);
  }
});

test("retrieves only selected procurement fields, follows item pagination and counts IDs once", async () => {
  const calls = [];
  const item1 = { id: "1", fields: { Title: "One" } };
  const item2 = { id: "2", fields: { Title: "Two" } };
  const next = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${list.id}/items?$skiptoken=next`;
  const result = await source.read(graph([
    site, list, { value: requiredColumns },
    { value: [item1], "@odata.nextLink": next },
    { value: [item1, item2] }
  ], calls), model.fieldNames);
  assert.deepEqual(result.items.map((item) => item.id), ["1", "2"]);
  const firstItemUrl = decodeURIComponent(calls[3]);
  assert.match(firstItemUrl, /\$expand=fields\(\$select=/);
  assert.ok(model.fieldNames.every((name) => firstItemUrl.includes(name)));
  assert.doesNotMatch(firstItemUrl, /Audience|Email|Full_x0020_Name/i);
});

test("does not retrieve items if a verified field is missing", async () => {
  const calls = [];
  await assert.rejects(source.read(graph([site, list, { value: columns }], calls), model.fieldNames), /missing required columns/);
  assert.equal(calls.length, 3);
});

test("does not retrieve items when multi-choice metadata is unavailable", async () => {
  const calls = [];
  await assert.rejects(source.read(graph([
    site, list, { value: model.fieldNames.map((name) => ({ name })) }
  ], calls), model.fieldNames), /missing choice metadata/);
  assert.equal(calls.length, 3);
});

test("rejects untrusted item pagination and conflicting duplicate IDs", async () => {
  const metadata = { value: requiredColumns };
  await assert.rejects(source.read(graph([
    site, list, metadata, { value: [], "@odata.nextLink": "https://other.example/items" }
  ]), model.fieldNames), /pagination link is invalid/);
  const next = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${list.id}/items?$skiptoken=next`;
  await assert.rejects(source.read(graph([
    site, list, metadata,
    { value: [{ id: "1", fields: { Title: "A" } }], "@odata.nextLink": next },
    { value: [{ id: "1", fields: { Title: "B" } }] }
  ]), model.fieldNames), /conflicting versions/);
});

test("progress reports verified metadata and raw item counts without publishing record bodies", async () => {
  const progress = [];
  const next = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${list.id}/items?$skiptoken=next`;
  const item = { id: "1", fields: { Title: "Synthetic record body" } };
  await source.read(graph([
    site, list, { value: requiredColumns },
    { value: [item], "@odata.nextLink": next },
    { value: [item] }
  ]), model.fieldNames, { onProgress: (event) => progress.push(event) });
  assert.ok(progress.some((event) => event.stage === "site" && event.verified));
  assert.ok(progress.some((event) => event.stage === "list" && event.verified));
  assert.ok(progress.some((event) => event.stage === "columns" && event.metadataPages === 1));
  assert.deepEqual(progress.at(-1), { stage: "items", itemPages: 2, rawCount: 2, uniqueCount: 1 });
  assert.doesNotMatch(JSON.stringify(progress), /Synthetic record body|fields|skiptoken/);
});

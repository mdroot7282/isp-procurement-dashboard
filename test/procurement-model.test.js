const test = require("node:test");
const assert = require("node:assert/strict");
const model = require("../procurement-model.js");
const mappings = require("../procurementFieldMappings.js");

test("maps verified fields without overriding conflicting statuses or progress", () => {
  const record = model.mapItem({
    id: "1",
    fields: {
      Request_x0020_Title: "<img src=x onerror=alert(1)>",
      Division: ["Patrol", "Forensics"],
      ProcurementStatusQuick: ["Complete", "Pending Vendor"],
      InProgress_x002f_Complete: "In Progress",
      Overdue: "Overdue",
      Days_x0020_Left: "-3",
      Amount: 0,
      Submission_x0020_Date: "2025-02-28T15:15:00Z",
      Need_x0020_by_x0020_Date: "2025-02-29"
    }
  });
  assert.deepEqual(record.divisions, ["Patrol", "Forensics"]);
  assert.deepEqual(record.statuses, ["Complete", "Pending Vendor"]);
  assert.equal(record.progress, "In Progress");
  assert.equal(record.daysLeft, -3);
  assert.equal(record.amount, 0);
  assert.equal(record.submissionDate, "2025-02-28T15:15:00Z");
  assert.equal(record.submissionDay, "2025-02-28");
  assert.equal(record.needByDate, "2025-02-29");
  assert.equal(record.needByDay, "");
  assert.equal(record.requestTitle, "<img src=x onerror=alert(1)>");
  assert.deepEqual(model.metrics([record]), { total: 1, active: 1, completed: 0, overdue: 1, amount: 0 });
});

test("handles scalar choices, missing values, invalid numbers and exact overdue values", () => {
  const active = model.mapItem({ id: "1", fields: { Division: "Patrol", ProcurementStatusQuick: "Pending Vendor", InProgress_x002f_Complete: "Complete", Overdue: "overdue", Amount: "invalid" } });
  const empty = model.mapItem({ id: "2", fields: {} });
  assert.deepEqual(active.divisions, ["Patrol"]);
  assert.deepEqual(active.statuses, ["Pending Vendor"]);
  assert.deepEqual(empty.statuses, []);
  assert.equal(empty.progress, "");
  assert.equal(empty.daysLeft, null);
  assert.equal(active.amount, null);
  assert.deepEqual(model.metrics([active, empty]), { total: 2, active: 0, completed: 1, overdue: 0, amount: null });
  assert.equal(model.number("12abc"), null);
  assert.equal(model.number(""), null);
  assert.equal(model.date("2025-02-30"), "");
});

test("only requests mapped, non-personal, dashboard fields", () => {
  const known = new Set(Object.values(mappings.fields).map((field) => field.internalName));
  assert.ok(model.fieldNames.every((name) => known.has(name)));
  assert.doesNotMatch(model.fieldNames.join(","), /Audience|Email|Full_x0020_Name|upload/i);
});

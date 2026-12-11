(function registerProcurementModel(globalScope) {
  const fieldNames = [
    "Title", "Submission_x0020_Date", "Division", "Bureau_x002f_Section_x002f_Troop",
    "Need_x0020_by_x0020_Date", "Which_x0020_fiscal_x0020_year_x0",
    "Address_x0020_for_x0020_Delivery", "What_x0020_is_x0020_the_x0020_pr",
    "Request_x0020_Title", "Please_x0020_describe_x0020_what",
    "Are_x0020_there_x0020_additional", "Assigned_x0020_Liaison",
    "Requisition_x0020_Number", "SAP_x0020_Number", "EMF_x0020_Number",
    "Overdue", "Days_x0020_Left", "Notes_x002f_Comments", "Amount",
    "ProcurementStatusQuick", "InProgress_x002f_Complete", "Modified"
  ];

  function text(value) {
    return typeof value === "string" ? value : "";
  }

  function choices(value) {
    const values = Array.isArray(value) ? value : Array.isArray(value?.results) ? value.results : [value];
    return values.filter((entry) => typeof entry === "string" && entry !== "");
  }

  function number(value) {
    if (typeof value === "number") {
      return Number.isFinite(value) ? value : null;
    }
    if (typeof value !== "string" || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(value.trim())) {
      return null;
    }
    const result = Number(value);
    return Number.isFinite(result) ? result : null;
  }

  function date(value) {
    if (typeof value !== "string") {
      return "";
    }
    const match = /^(\d{4})-(\d{2})-(\d{2})(?:T.*)?$/.exec(value);
    if (!match) {
      return "";
    }
    const [year, month, day] = match.slice(1).map(Number);
    const parsed = new Date(Date.UTC(year, month - 1, day));
    if (parsed.getUTCFullYear() !== year || parsed.getUTCMonth() !== month - 1 || parsed.getUTCDate() !== day
      || (value.includes("T") && !Number.isFinite(Date.parse(value)))) {
      return "";
    }
    return `${match[1]}-${match[2]}-${match[3]}`;
  }

  function mapItem(item) {
    if (typeof item?.id !== "string" || !item.id || !item.fields || typeof item.fields !== "object") {
      throw new Error("A SharePoint list item is missing its ID or fields.");
    }
    const f = item.fields;
    return {
      id: item.id,
      title: text(f.Title),
      submissionDate: text(f.Submission_x0020_Date),
      submissionDay: date(f.Submission_x0020_Date),
      divisions: choices(f.Division),
      workUnit: text(f.Bureau_x002f_Section_x002f_Troop),
      needByDate: text(f.Need_x0020_by_x0020_Date),
      needByDay: date(f.Need_x0020_by_x0020_Date),
      fiscalYear: text(f.Which_x0020_fiscal_x0020_year_x0),
      deliveryAddress: text(f.Address_x0020_for_x0020_Delivery),
      purpose: text(f.What_x0020_is_x0020_the_x0020_pr),
      requestTitle: text(f.Request_x0020_Title),
      description: text(f.Please_x0020_describe_x0020_what),
      additionalAspects: text(f.Are_x0020_there_x0020_additional),
      liaison: text(f.Assigned_x0020_Liaison),
      requisition: text(f.Requisition_x0020_Number),
      sap: text(f.SAP_x0020_Number),
      emf: text(f.EMF_x0020_Number),
      overdue: text(f.Overdue),
      daysLeft: number(f.Days_x0020_Left),
      notes: text(f.Notes_x002f_Comments),
      amount: number(f.Amount),
      statuses: choices(f.ProcurementStatusQuick),
      progress: text(f.InProgress_x002f_Complete),
      modified: text(f.Modified)
    };
  }

  function metrics(records, today = new Date()) {
    const uniqueRecords = [...new Map(records.map((record) => [record.id, record])).values()];
    const todayUtc = Date.UTC(today.getFullYear(), today.getMonth(), today.getDate());
    const daysOpen = uniqueRecords
      .filter((record) => record.progress === "In Progress" && date(record.submissionDay))
      .map((record) => (todayUtc - Date.parse(`${record.submissionDay}T00:00:00Z`)) / 86400000);
    const countStatus = (status) => uniqueRecords.filter((record) => record.statuses.includes(status)).length;

    return {
      total: uniqueRecords.length,
      active: uniqueRecords.filter((record) => record.progress === "In Progress").length,
      completed: uniqueRecords.filter((record) => record.progress === "Complete").length,
      overdue: uniqueRecords.filter((record) => record.overdue === "Overdue").length,
      pendingLiaison: countStatus("Liaison reviewing documents submitted"),
      awaitingProcurement: countStatus("Questions for Procurement"),
      awaitingVendor: countStatus("Pending Vendor"),
      amount: uniqueRecords.reduce((sum, record) => sum + (Number.isFinite(record.amount) ? record.amount : 0), 0),
      averageDaysOpen: daysOpen.length ? daysOpen.reduce((sum, days) => sum + days, 0) / daysOpen.length : 0
    };
  }

  const model = { fieldNames, choices, number, date, mapItem, metrics };
  if (typeof module !== "undefined" && module.exports) {
    module.exports = model;
  } else {
    globalScope.PROCUREMENT_MODEL = model;
  }
})(typeof window !== "undefined" ? window : globalThis);

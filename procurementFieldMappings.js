(function registerProcurementFieldMappings(globalScope) {
  const mappings = {
    fields: {
      title: {
        displayName: "Title",
        internalName: "TODO_TITLE",
        dataType: "text",
        aliases: ["Title"]
      },
      submissionDate: {
        displayName: "Submission Date",
        internalName: "TODO_SUBMISSION_DATE",
        dataType: "dateTime",
        aliases: ["DATE DCI RECEIVED", "Date DCI Received", "Created"]
      },
      email: {
        displayName: "Email",
        internalName: "TODO_EMAIL",
        dataType: "text",
        aliases: ["Email"]
      },
      fullName: {
        displayName: "Full Name",
        internalName: "TODO_FULL_NAME",
        dataType: "text",
        aliases: ["Full Name", "Name"]
      },
      division: {
        displayName: "Division",
        internalName: "TODO_DIVISION",
        dataType: "choice",
        aliases: ["DIVISION", "Division"]
      },
      workUnit: {
        displayName: "Bureau/Section/Troop/Lab/Work Unit",
        internalName: "Bureau_x002f_Section_x002f_Troop",
        dataType: "choice",
        aliases: ["DCI WORK UNIT", "DCI Work Unit", "Work Unit"]
      },
      needByDate: {
        displayName: "Need By Date",
        internalName: "TODO_NEED_BY_DATE",
        dataType: "dateTime",
        aliases: ["DUE DATE", "DATE DUE", "DueDate", "due_date"]
      },
      fiscalYear: {
        displayName: "Fiscal Year",
        internalName: "TODO_FISCAL_YEAR",
        dataType: "choice",
        aliases: ["Fiscal Year"]
      },
      deliveryAddress: {
        displayName: "Address for Delivery or Use",
        internalName: "TODO_DELIVERY_ADDRESS",
        dataType: "text",
        aliases: ["Address for Delivery or Use", "Delivery Address"]
      },
      procurementPurpose: {
        displayName: "What is the procurement needed for",
        internalName: "TODO_PROCUREMENT_PURPOSE",
        dataType: "choice",
        aliases: ["What is the procurement needed for", "FOIA TYPE", "FOIR TYPE"]
      },
      requestTitle: {
        displayName: "Request Title",
        internalName: "TODO_REQUEST_TITLE",
        dataType: "text",
        aliases: ["Request Title", "SUBJECT NAME", "Subject Name"]
      },
      description: {
        displayName: "Please describe what is needed specifically",
        internalName: "TODO_DESCRIPTION",
        dataType: "note",
        aliases: ["Please describe what is needed specifically", "Description"]
      },
      additionalConsiderations: {
        displayName: "Are there additional aspects to consider",
        internalName: "TODO_ADDITIONAL_CONSIDERATIONS",
        dataType: "note",
        aliases: ["Are there additional aspects to consider", "Additional Considerations"]
      },
      assignedLiaison: {
        displayName: "Assigned Liaison",
        internalName: "TODO_ASSIGNED_LIAISON",
        dataType: "personOrGroup",
        aliases: ["Assigned Liaison", "Assigned to", "Assigned To"]
      },
      requisitionNumber: {
        displayName: "Requisition Number",
        internalName: "TODO_REQUISITION_NUMBER",
        dataType: "text",
        aliases: ["Requisition Number", "CRIMEPAD CASE #", "CRIMEPAD CASE"]
      },
      emfNumber: {
        displayName: "EMF Number",
        internalName: "TODO_EMF_NUMBER",
        dataType: "text",
        aliases: ["EMF Number", "TRACS CASE #", "TRACS CASE"]
      },
      status: {
        displayName: "Status (In Progress / Complete)",
        internalName: "ProcurementStatusQuick",
        dataType: "choice",
        aliases: ["STATUS", "Status"]
      },
      overdue: {
        displayName: "Overdue",
        internalName: "TODO_OVERDUE",
        dataType: "boolean",
        aliases: ["Overdue"]
      },
      amount: {
        displayName: "Amount",
        internalName: "TODO_AMOUNT",
        dataType: "currency",
        aliases: ["Amount"]
      },
      mrfAmount: {
        displayName: "MRF Amount",
        internalName: "TODO_MRF_AMOUNT",
        dataType: "currency",
        aliases: ["MRF Amount"]
      },
      notesComments: {
        displayName: "Notes / Comments",
        internalName: "TODO_NOTES_COMMENTS",
        dataType: "note",
        aliases: ["NOTES", "Notes", "COMMENTS", "Comments"]
      },
      budgetApprovedMrf: {
        displayName: "Budget Approved MRF",
        internalName: "TODO_BUDGET_APPROVED_MRF",
        dataType: "attachments",
        aliases: ["Budget Approved MRF"]
      },
      specifications: {
        displayName: "Specifications",
        internalName: "TODO_SPECIFICATIONS",
        dataType: "attachments",
        aliases: ["Specifications"]
      },
      cmsProcurementJustification: {
        displayName: "CMS Procurement Justification",
        internalName: "TODO_CMS_PROCUREMENT_JUSTIFICATION",
        dataType: "attachments",
        aliases: ["CMS Procurement Justification"]
      },
      serviceProcurementChecklist: {
        displayName: "Service Procurement Checklist",
        internalName: "TODO_SERVICE_PROCUREMENT_CHECKLIST",
        dataType: "attachments",
        aliases: ["Service Procurement Checklist"]
      },
      specialConditionsDocuments: {
        displayName: "Special Conditions Documents",
        internalName: "TODO_SPECIAL_CONDITIONS_DOCUMENTS",
        dataType: "attachments",
        aliases: ["Special Conditions Documents"]
      },
      generalAttachments: {
        displayName: "General Attachments",
        internalName: "TODO_GENERAL_ATTACHMENTS",
        dataType: "attachments",
        aliases: ["Attachments"]
      },
      createdDate: {
        displayName: "Created",
        internalName: "Created",
        dataType: "dateTime",
        aliases: ["Created"]
      },
      modifiedDate: {
        displayName: "Modified",
        internalName: "Modified",
        dataType: "dateTime",
        aliases: ["Modified"]
      },
      dateStampedByLegal: {
        displayName: "Date Stamped By Legal",
        internalName: "TODO_DATE_STAMPED_BY_LEGAL",
        dataType: "dateTime",
        aliases: ["DATE STAMPED", "Date Stamped", "Stamped by Legal", "DATE STAMPED BY LEGAL", "Date Stamped by Legal"]
      },
      fiveDaysOut: {
        displayName: "5 Days Out",
        internalName: "TODO_FIVE_DAYS_OUT",
        dataType: "dateTime",
        aliases: ["5 Days Out", "Five Days Out"]
      },
      tenDaysOut: {
        displayName: "10 Days Out",
        internalName: "TODO_TEN_DAYS_OUT",
        dataType: "dateTime",
        aliases: ["10 Days Out", "Ten Days Out"]
      },
      response: {
        displayName: "Response",
        internalName: "TODO_RESPONSE",
        dataType: "choice",
        aliases: ["RESPONSE", "Response"]
      },
      closedDate: {
        displayName: "Closed Date",
        internalName: "TODO_CLOSED_DATE",
        dataType: "dateTime",
        aliases: ["CLOSED DATE", "DATE CLOSED", "Closed Date", "DCI COMPLETED DATE", "Date DCI Completed"]
      },
      legacyFoirType: {
        displayName: "FOIR TYPE",
        internalName: "TODO_LEGACY_FOIR_TYPE",
        dataType: "choice",
        aliases: ["FOIR TYPE", "FOIR Type"]
      },
      legacyFoiaType: {
        displayName: "FOIA TYPE",
        internalName: "TODO_LEGACY_FOIA_TYPE",
        dataType: "choice",
        aliases: ["FOIA TYPE", "FOIA Type", "FOIR TYPE"]
      },
      legacyOtherCase: {
        displayName: "OTHER CASE #",
        internalName: "TODO_LEGACY_OTHER_CASE",
        dataType: "text",
        aliases: ["OTHER CASE #", "OTHER CASE"]
      }
    }
  };

  globalScope.PROCUREMENT_FIELD_MAPPINGS = mappings;

  if (typeof module !== "undefined" && module.exports) {
    module.exports = mappings;
  }
})(typeof window !== "undefined" ? window : globalThis);

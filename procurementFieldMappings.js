(function registerProcurementFieldMappings(globalScope) {
  const mappings = {
    fields: {
      title: { displayName: "Title", internalName: "Title", dataType: "text" },
      submissionDate: { displayName: "Submission Date", internalName: "Submission_x0020_Date", dataType: "dateTime" },
      division: { displayName: "Division", internalName: "Division", dataType: "multiChoice" },
      workUnit: { displayName: "Bureau/Section/Troop/Zone/Lab/Work Unit", internalName: "Bureau_x002f_Section_x002f_Troop", dataType: "text" },
      needByDate: { displayName: "Need by Date", internalName: "Need_x0020_by_x0020_Date", dataType: "dateOnly" },
      fiscalYear: { displayName: "Fiscal Year", internalName: "Which_x0020_fiscal_x0020_year_x0", dataType: "text" },
      deliveryAddress: { displayName: "Address for Delivery or Use", internalName: "Address_x0020_for_x0020_Delivery", dataType: "text" },
      procurementPurpose: { displayName: "Procurement Purpose", internalName: "What_x0020_is_x0020_the_x0020_pr", dataType: "multilineText" },
      requestTitle: { displayName: "Request Title", internalName: "Request_x0020_Title", dataType: "text" },
      description: { displayName: "Request Description", internalName: "Please_x0020_describe_x0020_what", dataType: "multilineText" },
      additionalConsiderations: { displayName: "Additional Aspects", internalName: "Are_x0020_there_x0020_additional", dataType: "multilineText" },
      assignedLiaison: { displayName: "Assigned Liaison", internalName: "Assigned_x0020_Liaison", dataType: "choice" },
      requisitionNumber: { displayName: "Requisition Number", internalName: "Requisition_x0020_Number", dataType: "text" },
      sapNumber: { displayName: "SAP Number", internalName: "SAP_x0020_Number", dataType: "text" },
      emfNumber: { displayName: "EMF Number", internalName: "EMF_x0020_Number", dataType: "text" },
      overdue: { displayName: "Overdue", internalName: "Overdue", dataType: "choice" },
      daysLeft: { displayName: "Days Left", internalName: "Days_x0020_Left", dataType: "calculatedNumber" },
      notesComments: { displayName: "Notes/Comments", internalName: "Notes_x002f_Comments", dataType: "multilineText" },
      amount: { displayName: "Amount", internalName: "Amount", dataType: "number" },
      status: { displayName: "Procurement Status", internalName: "ProcurementStatusQuick", dataType: "multiChoice" },
      progress: { displayName: "In Progress/Complete", internalName: "InProgress_x002f_Complete", dataType: "choice" },
      contractExpirationDate: { displayName: "Contract Expiration Date", internalName: "ContractExpirationDate", dataType: "dateOnly" },
      bidOpeningDate: { displayName: "Bid Opening Date", internalName: "BidOpeningDate", dataType: "dateTime" },
      fundCenter: { displayName: "Fund Center", internalName: "FundCenter", dataType: "text" },
      priority: { displayName: "Priority", internalName: "Priority", dataType: "multilineText" },
      createdDate: { displayName: "Created", internalName: "Created", dataType: "dateTime" },
      modifiedDate: { displayName: "Modified", internalName: "Modified", dataType: "dateTime" }
    }
  };

  globalScope.PROCUREMENT_FIELD_MAPPINGS = mappings;
  if (typeof module !== "undefined" && module.exports) {
    module.exports = mappings;
  }
})(typeof window !== "undefined" ? window : globalThis);

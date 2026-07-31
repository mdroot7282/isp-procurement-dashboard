(function initializeDevelopmentPreview() {
  const DEVELOPMENT_BANNER_TEXT = "PREVIEW VERSION • SAMPLE PROCUREMENT DATA • SHAREPOINT INTEGRATION PENDING";
  const APPROVED_PREVIEW_HOSTNAME = "mdroot7282.github.io";
  const APPROVED_PREVIEW_PATH_PREFIX = "/isp-procurement-dashboard/";

  function isTemporaryStakeholderPreviewEnvironment(location) {
    // TEMPORARY STAKEHOLDER PREVIEW — REMOVE WHEN MICROSOFT AUTHENTICATION IS CONFIGURED FOR THE PROCUREMENT DASHBOARD URL
    const hostname = String(location?.hostname || "").trim().toLowerCase();
    const pathname = String(location?.pathname || "").trim();

    return hostname === "localhost"
      || hostname === "127.0.0.1"
      || hostname.endsWith(".app.github.dev")
      || (hostname === APPROVED_PREVIEW_HOSTNAME && pathname.startsWith(APPROVED_PREVIEW_PATH_PREFIX));
  }

  function isoDateFromToday(dayOffset) {
    const date = new Date();
    date.setHours(0, 0, 0, 0);
    date.setDate(date.getDate() + dayOffset);
    return date.toISOString();
  }

  function buildSampleRecords() {
    return [
      {
        id: "DEV-001",
        title: "DEV-REQ-001",
        submissionDate: isoDateFromToday(-20),
        email: "preview.requestor01@example.test",
        fullName: "Harper Rowan",
        division: "Statewide 911",
        workUnit: "Emergency Communications Planning",
        needByDate: isoDateFromToday(12),
        fiscalYear: "FY25",
        deliveryAddress: "100 Fictional Plaza, Suite A, Springfield, IL 60001",
        procurementPurpose: "Equipment Upgrade",
        requestTitle: "Console Headset Refresh",
        description: "Replace worn training-room headsets for simulation exercises.",
        additionalConsiderations: "Standardized compatibility with existing consoles.",
        assignedLiaison: "Jordan Lee",
        requisitionNumber: "REQ-DEV-001",
        emfNumber: "EMF-DEV-301",
        status: "Submitted",
        overdue: false,
        amount: 8450,
        mrfAmount: 8400,
        notes: "Fictional preview record."
      },
      {
        id: "DEV-002",
        title: "DEV-REQ-002",
        submissionDate: isoDateFromToday(-14),
        email: "preview.requestor02@example.test",
        fullName: "Mica Sloan",
        division: "Justice Services",
        workUnit: "Records Coordination",
        needByDate: isoDateFromToday(6),
        fiscalYear: "FY26",
        deliveryAddress: "240 Training Lane, Building 2, Springfield, IL 60002",
        procurementPurpose: "Office Materials",
        requestTitle: "File Archive Labeling Set",
        description: "Acquire archival labeling supplies for records intake.",
        additionalConsiderations: "Water-resistant labels preferred.",
        assignedLiaison: "Taylor Morgan",
        requisitionNumber: "REQ-DEV-002",
        emfNumber: "EMF-DEV-302",
        status: "Pending Liaison Review",
        overdue: false,
        amount: 2925,
        mrfAmount: 2850,
        notes: "Fictional preview record."
      },
      {
        id: "DEV-003",
        title: "DEV-REQ-003",
        submissionDate: isoDateFromToday(-27),
        email: "preview.requestor03@example.test",
        fullName: "Quinn Emery",
        division: "Forensics",
        workUnit: "Lab Supplies",
        needByDate: isoDateFromToday(2),
        fiscalYear: "FY27",
        deliveryAddress: "17 Spectrum Way, Lab Wing, Springfield, IL 60003",
        procurementPurpose: "Consumables",
        requestTitle: "Evidence Swab Refill Lot",
        description: "Restock sterile swab kits for routine processing.",
        additionalConsiderations: "Lot traceability required for QA logs.",
        assignedLiaison: "Casey Reed",
        requisitionNumber: "REQ-DEV-003",
        emfNumber: "EMF-DEV-303",
        status: "In Progress",
        overdue: false,
        amount: 6120,
        mrfAmount: 6000,
        notes: "Fictional preview record."
      },
      {
        id: "DEV-004",
        title: "DEV-REQ-004",
        submissionDate: isoDateFromToday(-32),
        email: "preview.requestor04@example.test",
        fullName: "Rene Hollis",
        division: "Criminal Investigation",
        workUnit: "Digital Evidence Support",
        needByDate: isoDateFromToday(-3),
        fiscalYear: "FY27",
        deliveryAddress: "70 Signal Court, Room 4, Springfield, IL 60004",
        procurementPurpose: "Technology",
        requestTitle: "Portable Drive Encryption Bundle",
        description: "Procure encrypted drives for evidence transport.",
        additionalConsiderations: "Include tamper-seal accessories.",
        assignedLiaison: "Riley Brooks",
        requisitionNumber: "REQ-DEV-004",
        emfNumber: "EMF-DEV-304",
        status: "Awaiting Information",
        overdue: true,
        amount: 19840,
        mrfAmount: 19700,
        notes: "Fictional preview record marked overdue."
      },
      {
        id: "DEV-005",
        title: "DEV-REQ-005",
        submissionDate: isoDateFromToday(-40),
        email: "preview.requestor05@example.test",
        fullName: "Indigo Vale",
        division: "Patrol",
        workUnit: "Vehicle Equipment",
        needByDate: isoDateFromToday(-1),
        fiscalYear: "FY27",
        deliveryAddress: "300 Fleet Ring Road, Bay 5, Springfield, IL 60005",
        procurementPurpose: "Fleet Safety",
        requestTitle: "Cruiser Dash Camera Mount Kits",
        description: "Standardized mounting kits for replacement cameras.",
        additionalConsiderations: "Install schedule staggered by district.",
        assignedLiaison: "Avery Parker",
        requisitionNumber: "REQ-DEV-005",
        emfNumber: "EMF-DEV-305",
        status: "Complete",
        overdue: false,
        amount: 15420,
        mrfAmount: 15100,
        notes: "Fictional completed record."
      },
      {
        id: "DEV-006",
        title: "DEV-REQ-006",
        submissionDate: isoDateFromToday(-8),
        email: "preview.requestor06@example.test",
        fullName: "Sage Mercer",
        division: "Academy & Training",
        workUnit: "Classroom Operations",
        needByDate: isoDateFromToday(9),
        fiscalYear: "FY28",
        deliveryAddress: "55 Cadet Avenue, Hall B, Springfield, IL 60006",
        procurementPurpose: "Training Materials",
        requestTitle: "Scenario Board Replacements",
        description: "Replace damaged briefing boards in two classrooms.",
        additionalConsiderations: "Magnetic surfaces preferred.",
        assignedLiaison: "Jordan Lee",
        requisitionNumber: "REQ-DEV-006",
        emfNumber: "EMF-DEV-306",
        status: "Submitted",
        overdue: false,
        amount: 2875,
        mrfAmount: 2800,
        notes: "Fictional preview record."
      },
      {
        id: "DEV-007",
        title: "DEV-REQ-007",
        submissionDate: isoDateFromToday(-18),
        email: "preview.requestor07@example.test",
        fullName: "Noel Hart",
        division: "Office of the Director",
        workUnit: "Executive Operations",
        needByDate: isoDateFromToday(4),
        fiscalYear: "FY28",
        deliveryAddress: "1 Capitol Terrace, Floor 2, Springfield, IL 60007",
        procurementPurpose: "Facilities",
        requestTitle: "Conference Audio Upgrade",
        description: "Upgrade conference audio for leadership briefings.",
        additionalConsiderations: "Compatibility with existing display input.",
        assignedLiaison: "Taylor Morgan",
        requisitionNumber: "REQ-DEV-007",
        emfNumber: "EMF-DEV-307",
        status: "In Progress",
        overdue: false,
        amount: 11650,
        mrfAmount: 11400,
        notes: "Fictional preview record."
      },
      {
        id: "DEV-008",
        title: "DEV-REQ-008",
        submissionDate: isoDateFromToday(-25),
        email: "preview.requestor08@example.test",
        fullName: "Parker Wren",
        division: "Internal Investigation",
        workUnit: "Administrative Review",
        needByDate: isoDateFromToday(1),
        fiscalYear: "FY28",
        deliveryAddress: "19 Integrity Plaza, Suite 8, Springfield, IL 60008",
        procurementPurpose: "Administrative Support",
        requestTitle: "Secure Filing Cabinet Set",
        description: "Procure locking cabinets for case documentation.",
        additionalConsiderations: "Dual-key lock requirement.",
        assignedLiaison: "Casey Reed",
        requisitionNumber: "REQ-DEV-008",
        emfNumber: "EMF-DEV-308",
        status: "Pending Liaison Review",
        overdue: false,
        amount: 7340,
        mrfAmount: 7200,
        notes: "Fictional preview record."
      }
    ];
  }

  const previewEnabled = isTemporaryStakeholderPreviewEnvironment(window.location);

  window.DEV_PREVIEW = {
    enabled: previewEnabled,
    bannerText: DEVELOPMENT_BANNER_TEXT,
    getSampleRecords() {
      return buildSampleRecords().map((record) => ({
        ...record,
        workUnits: Array.isArray(record.workUnits) ? [...record.workUnits] : []
      }));
    }
  };
})();

# ISP Procurement Dashboard

The dashboard uses the existing Microsoft Entra/MSAL configuration and reads
the verified `ISP Procurement Form Tracker` through delegated Microsoft Graph
access. It does not write to SharePoint or Power Automate.

The source preflight verifies the site ID and URL, the list ID, name and URL,
and the required internal column names before requesting any items. The
dashboard follows Graph pagination and only requests fields used by its
display or exports. A verification or retrieval error prevents partial data
from being displayed. See `procurementFieldMappings.js` and
`procurement-model.js` for the verified mappings and selected fields.

## Dashboard semantics

- Each unique list item counts once. The progress choice `In Progress` counts
  as active and `Complete` as completed, independently of procurement status.
- Every selected procurement status and division is displayed and filterable;
  division is not an authorization rule.
- The overdue count uses only the exact `Overdue` choice. Days Left comes
  directly from the calculated list field.
- The liaison, procurement, and vendor KPIs count the exact corresponding
  procurement status choices. Total amount sums numeric values only.
- Average days open uses calendar days since submission for in-progress
  requests with valid submission dates; it displays zero if none qualify.
- Monthly submitted and completed counts are grouped by submission date.
  Completed counts reflect each request's current progress choice, not a
  completion date.
- Search and filters affect the displayed view; Export All Requests uses all
  items returned by Graph for the signed-in user.

Delegated retrieval depends on the signed-in user's existing SharePoint
permissions; it cannot guarantee identical or complete datasets across users.
The browser MSAL flow keeps user access tokens in the browser. The proposed
future service identity is documented in [AZURE_BACKEND.md](./AZURE_BACKEND.md).

## Validation and deployment

```bash
node --test test/*.test.js
```

Tests use mocked Microsoft Graph and MSAL responses. Before deployment, review
the changes and test sign-in, metadata verification, multi-page retrieval,
filters and exports with an authorized account against the verified list.
The configured Entra redirect URI must match the served origin; registration
changes require approval. Do not deploy or change permissions without approval.

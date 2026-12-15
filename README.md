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
  items returned by the configured source, not just the current filters.

Affected users have confirmed access to the **entire** list directly in
SharePoint. A dashboard discrepancy must therefore be investigated through the
actual account/token/request/count pipeline, not attributed to SharePoint
permissions without evidence. Azure backend work has stopped.

## Temporary delegated retrieval diagnostics

Application version: `delegated-audit-2026-12-15`.

The temporary panel is open by default and remains visible on authentication or
retrieval errors, outside the hidden dashboard shell. It displays account,
configured/account/token-metadata tenants, client ID, requested and returned
scopes, token-cache metadata, Graph-verified identity, HTTP status, site/list
verification, raw/unique/normalized/filtered counts, item and column page counts,
the failed stage, safe Graph error details and application/MSAL version. The
last 20 HTTP attempts show URLs, page counts and request IDs; pagination cursors
are redacted. Counters cover the current refresh attempt, including successful
pages before a failure. No tokens or sensitive record contents are displayed,
logged, exported by diagnostics or persisted.

The same delegated token is first sent to Microsoft Graph
`GET /v1.0/me?$select=id,userPrincipalName`. A successful response proves Graph
accepts that token for its resource, without decoding or displaying the token.
The returned object ID must match the selected account's tenant-local object ID.
This is an identity-consistency check, not a per-user data authorization rule.
Graph tokens are opaque to this client; their signature/audience are validated
by Microsoft Graph, not inferred from an unverified browser JWT decode.

### History audit and confirmed fixes

| Area | Evidence and result |
| --- | --- |
| Original retrieval | `32f33e8` and `10b0ba2` acquired a delegated Graph token and followed all item pages using `$expand=fields`. They used the same site/list IDs and the same `User.Read` / `Sites.Read.All` scopes as the current implementation. No old template dependencies are restored. |
| Recent fail-closed change | `e074d88` added pinned site/list/URL/column verification, selected-field retrieval, pagination endpoint checks and ID deduplication. Failures **throw**; they do not return successful empty arrays. These safeguards remain in place. |
| Account selection defect | Original and recent code silently chose `getAllAccounts()[0]` if no active account existed. Multiple cached organizational accounts could select an unintended identity. Now a redirect account takes priority, an explicit active account is retained, a sole matching cached account can be restored, and ambiguous caches require account selection. Foreign tenants and token-account mismatches cannot request procurement data. |
| Token resource / consent | The tenant, SPA client, redirect and requested delegated scopes are unchanged. Returned MSAL account/tenant metadata is checked; requested/returned scopes are reported. Graph `/me` verifies the token's actual accepted resource and user; Graph enforces scope authorization, without brittle client-side scope-name restrictions. Consent/interaction failures remain explicit; no Entra changes are made. |
| Request URLs | Only Microsoft Graph v1.0 GET requests are used. Site path and fixed site/list IDs are verified; item requests contain selected fields, not user/division filters. Next links must stay on the exact expected Graph endpoint. |
| Error evidence defect | Previously Graph error bodies were discarded, verification/count diagnostics were reset on failure, and the diagnostic panel disappeared with the dashboard. Now safe HTTP/error evidence and partial-attempt counts remain visible. A `403` is not automatically described as missing SharePoint permission. |
| Empty-success banner defect | Previously any successful response, even zero items, said connected. Zero raw results now explicitly warn that complete data retrieval is not established. Failures never become successful empty datasets. |
| Normalization | Mapping preserves one record per validated unique ID. Missing optional fields do not discard rows. Mapping failures throw, clear displayed data, and retain counts/stage evidence; no partial display or success-shaped fallback occurs. |
| Filtering | There is no account-, role-, audience- or division-based authorization filter. Only the visible controls apply. A valid `?status=` link **does** initialize the status control and can produce zero displayed rows with nonzero retrieved rows. This intentional deep-link feature is preserved and exposed by the active-filter/count diagnostics; Clear Filters restores all loaded rows without refetching. |
| Browser caching | No record dataset is persisted in session/local storage, IndexedDB or a service worker. Session storage is used for MSAL and the redirect guard only. Graph GETs now use `cache: "no-store"` and omit cookies. Refresh Now and Try Again force a fresh MSAL token request while preserving the explicit account. First-party scripts/styles use the diagnostic version as a cache key. |
| Served production version | Before this update, the publicly served app matched the `c9856da` app blob exactly; Pages reported a successful deployment of that revision. Responses advertised `Cache-Control: max-age=600`. This rules out a stale origin at that observation, not an old tab or an individual browser cache. |

These are confirmed code paths/defects, **not proof** that any one of them
caused the affected production sessions. No affected user's authenticated Graph
response has been captured by this investigation. The 130-versus-zero production
root cause remains unconfirmed until that session's panel is observed.

### Reading the evidence

1. Load the published diagnostic version; verify the version shown in the panel.
   Hard-refresh if an old tab still shows the previous application. Pages can
   cache the HTML for up to the advertised cache lifetime.
2. Verify that the displayed account and Graph-verified identity are the same
   organizational account used to view the full list in SharePoint.
3. Use Refresh Now, or Try Again on an error, to bypass the MSAL token cache.
4. Interpret the counts **with** HTTP status and stage:
   - No item request: inspect authentication, Graph identity, site/list or column
     verification. Zero counters at this point do not mean Graph returned zero.
   - Item `200`, one or more successful pages, raw zero, no error: Graph actually
     returned no items for that request.
   - Raw greater than unique: repeated item IDs were deduplicated.
   - Unique greater than normalized, with an error: normalization stopped.
   - Normalized greater than filtered: display controls (including URL status)
     exclude records. Clear Filters; no permission change is needed.
   - Failed later page: partial retrieval counts remain, but no partial dataset
     is shown. Inspect the retained Graph HTTP/code/message and request ID.
5. Compare the working and affected sessions' safe counts/status/version/stage
   through approved organizational support channels. Do not copy tokens,
   authenticated network archives, record bodies or exports into GitHub.

After confirming the affected-user root cause and validating the correction,
remove the temporary panel/instrumentation in a separate reviewed change.

## Validation and deployment

```bash
node --test test/*.test.js
```

Tests use synthetic data and mocked Microsoft Graph/MSAL, including a 130-item
multi-page case, ambiguous/mismatched accounts, explicit consent errors,
normalization and pagination failures, URL-restored filters and secret redaction.
Before frontend deployment, review
the changes and test sign-in, metadata verification, multi-page retrieval,
filters and exports with an authorized account against the verified list.
The configured Entra redirect URI must match the served origin; registration
changes require approval. Do not deploy Azure resources or change SharePoint,
permissions, Entra registration or Power Automate as part of this investigation.

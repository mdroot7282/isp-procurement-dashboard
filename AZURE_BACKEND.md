# Proposed Azure backend (not approved or deployed)

ISP IT approval is required for an Azure Function, its hosting resources,
networking, monitoring and a dedicated managed identity. An authenticated
read-only API must validate user tokens or sessions server-side, including
issuer, tenant, audience, signature and lifetime, without additional group,
division, rank or role restrictions. All users must receive the same complete,
paginated procurement dataset, with no write, edit or delete endpoints.

The managed identity needs approved Microsoft Graph application access to the
verified procurement list. Prefer `Lists.SelectedOperations.Selected` with an
existing list-scoped read assignment; this application permission requires
administrator consent and an explicit resource assignment. A broader
`Sites.Selected` grant may be considered only if list-scoped access is not
viable and ISP IT approves its larger scope. Neither consent nor permission
changes are performed by this repository. If the necessary grant does not
already exist, provisioning it requires separate approval and conflicts with
the current instruction not to change SharePoint permissions.

The existing GitHub Pages frontend and browser MSAL flow need an approved
cross-origin authentication design. If all access tokens must remain
server-side, a server-side session/BFF design is needed; preserving the
browser token flow exactly cannot meet that requirement. Configure CORS,
session cookies, TLS and token validation for the approved deployment, and
keep service tokens and credentials off the frontend.

Reference: [Microsoft Graph selected permissions](https://learn.microsoft.com/en-us/graph/permissions-selected-overview).

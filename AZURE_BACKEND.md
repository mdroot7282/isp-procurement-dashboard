# Azure backend work stopped

The Azure backend proposal is withdrawn from this change. Affected users have
confirmed that they can read the entire Procurement list directly in SharePoint.
Do not treat their dashboard results as evidence of missing SharePoint access.

The unapproved backend scaffold, dependencies and frontend API switch have been
removed. No Azure resource deployment, permission grant, Entra registration
change, SharePoint change or Power Automate change is part of this work.

The dashboard continues to use its existing organizational MSAL sign-in and
delegated Microsoft Graph retrieval. See the [README](./README.md#temporary-delegated-retrieval-diagnostics)
for the history audit, confirmed application-side defects, temporary diagnostic
panel, test coverage and remaining production evidence needed to determine the
affected sessions' exact failure.

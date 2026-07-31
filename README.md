# ISP Procurement Dashboard

Illinois State Police Procurement Dashboard for tracking procurement requests.

This dashboard uses Microsoft Graph authentication and connects to SharePoint to load live data.

## Files

- `index.html` - dashboard layout and UI containers
- `style.css` - dashboard styling and theme
- `app.js` - data loading, KPI calculations, table rendering, and interactions
- `graph-config.js` - Graph auth configuration (access token or MSAL settings)

## Features

- Header: ISP Procurement Dashboard
- KPI cards for open requests, deadlines, completion, and timing metrics
- Combined filters:
  - Work Unit
  - Status
  - Time period and custom date range
  - Search query
- Work Unit summary with per-status counts and totals
- Upcoming deadlines panel
- Searchable procurement request table
- Detail panel for selected request
- Dark mode toggle
- SharePoint list resolution by URL path match (`/Lists/DCI%20FOIA/`)
- Full list item retrieval with Graph pagination (`@odata.nextLink`)

## SharePoint / Graph Connection

Configured target site:

- `https://ilgov.sharepoint.com/teams/ISP.DCI.Commanders`

Configured target list path:

- `/Lists/DCI%20FOIA/`

Configured list display-name fallbacks:

- `DCI FOIA`
- `DCI FOIA TRACKER`
- `DCI FOIA Tracker`

### 1) Configure authentication in `graph-config.js`

Choose one method:

- Set `accessToken` directly for quick testing.
- Or set `clientId` and `tenantId` so MSAL can sign in and acquire a Graph token.

Required Graph permission scope:

- `Sites.Read.All`

### 2) Start the dashboard

```bash
python3 -m http.server 8080
```

Open:

- `http://localhost:8080`

### 3) Verify SharePoint list resolution

Open the browser console. On successful connection, the app logs:

- resolved list `id`
- resolved list `displayName`
- resolved list `webUrl`

The app resolves the site with Graph, enumerates all site lists, and selects the list whose `webUrl` contains `/Lists/DCI%20FOIA/` (preferred), with display name fallback matching the configured list names.

After list resolution, the app retrieves all accessible list items from:

- `/sites/{site-id}/lists/{list-id}/items?$expand=fields`

It follows `@odata.nextLink` until every page is loaded, then applies dashboard filtering locally.

## Run Locally

Because the dashboard fetches JSON, run it from a local web server.

```bash
python3 -m http.server 8080
```

Then open:

- `http://localhost:8080`
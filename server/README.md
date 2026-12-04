# ReqPilot MCP server

A local [Model Context Protocol](https://modelcontextprotocol.io/) server that exposes
purchase requisition status with **interactive UI widgets** for Microsoft 365 Copilot,
using the OpenAI Apps SDK widget contract that Copilot supports.

It powers the declarative agent in the parent folder ([../appPackage](../appPackage)).

## Tools

| Tool | Widget | Purpose |
|------|--------|---------|
| `search_requisitions` | `requisition-list` | List / filter requisitions by status, requester, free text, or `mine` (created by the signed-in user). |
| `get_requisition_status` | `requisition-status` | Full status of one requisition: header, approval progress, line items, connected POs, "Order again". |
| `get_pending_approvals` | `pending-approvals` | Requisitions waiting on an approver ("waiting on me"), most overdue first. |
| `get_purchase_orders` | `purchase-orders` | POs connected to a requisition (or one PO): vendor, status, received / invoiced progress, lines. |
| `get_spend_insights` | `spend-insights` | Spend by category, vendor, month or status, with monthly trend and largest requisitions. |
| `search_product_catalog` | `product-catalog` | Search released products to start creating a requisition (wizard). |
| `create_requisition` | `requisition-status` | Create a requisition (header + lines) in F&O as Draft, then show its status. |
| `reorder_requisition` | `requisition-status` | Copy an existing requisition's catalog lines into a new Draft. |

Data comes from **Dataverse** when configured, or from **in-memory sample data**
([src/data.ts](src/data.ts)) otherwise. See [Live data](#live-data-dataverse) below.
Authentication is handled in [src/auth.ts](src/auth.ts) and is enforced when `ENTRA_API_CLIENT_ID` is set.

## Run locally

```powershell
npm install
npm run dev          # watch mode on http://localhost:3001/mcp
# or
npm run build; npm start
```

Health check: `GET http://localhost:3001/` → `{ "status": "ok" }`.

Inspect tools/widgets:

```powershell
npx @modelcontextprotocol/inspector http://localhost:3001/mcp
```

## Connect to the declarative agent

See the root [README](../README.md): the plugin URL comes from `MCP_SERVER_URL` in `env/.env.dev`, and
`atk provision` registers Entra SSO for it. For a quick test, expose the server with a dev tunnel:

```powershell
devtunnel host -p 3001 --allow-anonymous
```

> The tunnel is anonymous, so keep `ENTRA_API_CLIENT_ID` set: the token check is what protects the data.

## Live data (Dataverse)

The server reads your Dynamics 365 F&O purchase requisitions through the **Dataverse
Web API**, using the standard F&O virtual entities. It stays in sample-data mode until
you provide credentials.

Entities used:

| Data | Virtual entity / entity set |
|------|------------------------------|
| Header | `mserp_purchaserequisitionheaderv2entity` / `mserp_purchaserequisitionheaderv2entities` |
| Lines  | `mserp_purchaserequisitionlinev2entity` / `mserp_purchaserequisitionlinev2entities` |

Setup:

1. Create an **Entra ID app registration** (client ID + secret).
2. Add it as an **application user** in Dataverse with a security role that grants
   **Read** on the purchase requisition virtual entities.
3. Register the same app in **F&O → System administration → Setup → Microsoft Entra ID
   applications**, mapping the client ID to an F&O user that can read purchase
   requisitions. (F&O virtual entities enforce F&O-side security.)
4. Copy `.env.example` to `.env` and fill in:

   ```
   DATAVERSE_URL=https://yourorg.crm.dynamics.com
   DATAVERSE_TENANT_ID=<tenant guid>
   DATAVERSE_CLIENT_ID=<app client id>
   DATAVERSE_CLIENT_SECRET=<app secret>
   ```

5. Restart the server. It now serves live data; on any Dataverse error it falls back to
   sample data so the agent keeps working.

Notes / current limitations of the live mapping (see [src/dataverse.ts](src/dataverse.ts)):

- **Totals & currency** are summed from the requisition lines (the header exposes neither).
- **Status / purpose** are F&O choice columns, read via their display (FormattedValue) labels.
- **Requester** is resolved to the worker's display name via the Worker virtual entity
  (`mserp_hcmworkerentity`, matching `mserp_personnelnumber`). If the app user lacks Read
  on that entity, it gracefully falls back to showing the preparer *personnel number*.
- **Approvals** are built from the standard F&O workflow entities when no custom entity is configured:
  the requisition's submission, its pending approver(s) (`mserp_purchreqapprovalheaderentity`) and the
  workflow history. Completed approvals can't be tied back to a requisition, so finished requisitions
  show only submit and outcome steps. Set `DATAVERSE_APPROVALS_ENTITYSET` to use a custom entity instead
  (below).
- **Connected purchase orders** come from PO lines whose `mserp_purchreqid` is the requisition number.

### Approvals via a custom F&O data entity (optional)

The built-in approval entities can be guarded by the Approvals-app plugin in some environments, which
rejects app-only (service-principal) reads. In that case, or if you want richer history, expose a
**custom F&O data entity** over the workflow tracking tables
(`WorkflowTrackingStatusTable` / `WorkflowTrackingTable` / `WorkflowTrackingCommentTable`)
as a virtual entity, with one row per approval step and these columns:

| Purpose | Default column | Env override |
|---------|----------------|--------------|
| Requisition number (join key) | `cr_requisitionnumber` | `DATAVERSE_APPROVAL_FIELD_REQNUMBER` |
| Step order | `cr_order` | `DATAVERSE_APPROVAL_FIELD_ORDER` |
| Approver name | `cr_approvername` | `DATAVERSE_APPROVAL_FIELD_APPROVER` |
| Approver role | `cr_role` | `DATAVERSE_APPROVAL_FIELD_ROLE` |
| Decision/state (Approved/Rejected/Pending/Skipped) | `cr_state` | `DATAVERSE_APPROVAL_FIELD_STATE` |
| Decided on (date/time) | `cr_decidedon` | `DATAVERSE_APPROVAL_FIELD_DECIDEDON` |
| Comment | `cr_comment` | `DATAVERSE_APPROVAL_FIELD_COMMENT` |

Then set `DATAVERSE_APPROVALS_ENTITYSET` to the entity's EntitySet name. The reader joins
by requisition number, orders by step, and populates the approval timeline in both the
list and detail widgets. On any error it falls back to an empty timeline.

## Widgets

Self-contained HTML in [assets/](assets) — no build step. Each widget reads its data from
`window.openai.toolOutput` and re-renders on the `openai:set_globals` event. Move to a
bundled React build later if you want to reuse the main app's components directly.

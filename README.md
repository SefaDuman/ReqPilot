# ReqPilot — Purchase Requisition Agent for Microsoft 365 Copilot

<img src="appPackage/color.png" alt="ReqPilot icon" width="96" align="right" />

ReqPilot is a Microsoft 365 Copilot **declarative agent** backed by a **remote MCP server**. It lets people
check, analyze and create purchase requisitions in **Dynamics 365 Finance & Operations** (through Dataverse
virtual entities), with interactive widgets inside Copilot. Without Dataverse credentials it runs on built-in
sample data, so you can try it without an F&O environment.

> **Status: demo / reference implementation.** It runs end to end, but it is set up for a single test tenant
> and a dev tunnel. Read [Before you use it in another environment](#before-you-use-it-in-another-environment)
> before pointing it at your own tenant or at real data.

## What it can do

| Ask Copilot | Tool | Widget |
|---|---|---|
| "What is the status of requisition 001722?" | `get_requisition_status` | Header, approval progress, lines, connected POs, "Order again" |
| "Show requisitions in review" / "my drafts" | `search_requisitions` | Filterable requisition list |
| "What is waiting for my approval?" | `get_pending_approvals` | Approval inbox with overdue / due-soon cues |
| "Which POs came from requisition 000535?" | `get_purchase_orders` | PO cards: vendor, status stepper, received / invoiced progress, lines |
| "Spend by vendor this year", "my spend by month" | `get_spend_insights` | KPIs, breakdown bars, monthly trend, largest requisitions |
| "Create a requisition for a keyboard" | `search_product_catalog` → `create_requisition` | Catalog + short create form (creates a **Draft**) |
| "Order again like 001759" | `reorder_requisition` | Copies a requisition's catalog lines into a new Draft |

Users sign in with **Microsoft Entra SSO**; "my" and "waiting on me" apply to the signed-in user.

**Not possible today:** submitting, approving or rejecting a requisition. F&O exposes no action for these
(see [Known limitations](#known-limitations)).

## Architecture

```
Microsoft 365 Copilot ──(Entra SSO token)──▶ MCP server (Node/Express, /mcp)
        declarative agent + MCP plugin              │  validates the token, maps the user to an F&O user
        (appPackage/)                               ▼
                                         Dataverse Web API (service principal)
                                                    │  F&O virtual entities (mserp_*)
                                                    ▼
                                         Dynamics 365 Finance & Operations
```

| Path | Description |
|---|---|
| [server/](server) | MCP server (TypeScript, Express) and the HTML widgets. See [server/README.md](server/README.md). |
| [appPackage/](appPackage) | Declarative agent, plugin and Teams app manifests, instructions, icons. |
| [env/](env) | Agents Toolkit environment files. Only the `.sample` is committed. |
| [evals/](evals) | Sample evaluation prompts (they target the built-in sample data). |
| [m365agents.yml](m365agents.yml) | Agents Toolkit lifecycle: provision, SSO registration, publish. |

## Prerequisites

- Node.js 20 or later
- A Microsoft 365 tenant with **Copilot** and permission to sideload / publish agents
- [Microsoft 365 Agents Toolkit](https://aka.ms/teams-toolkit) (VS Code extension or the `atk` CLI)
- [Dev Tunnels](https://learn.microsoft.com/azure/developer/dev-tunnels/) (`devtunnel`) for local testing
- For live data: a Dynamics 365 F&O environment linked to Dataverse, and rights to create an Entra app registration

## Quick start (sample data, no sign-in)

```powershell
cd server
npm install
npm run dev                 # http://localhost:3001/mcp
node test-client.mjs        # optional smoke test
```

Leave `ENTRA_API_CLIENT_ID` and the Dataverse values empty in `server/.env`. The server then serves sample
data and does not require a token.

## Deploy the agent to your tenant

1. **Environment file.** Copy `env/.env.dev.sample` to `env/.env.dev` and fill it in.
2. **Expose the server** over HTTPS and put the URL (ending in `/mcp`) in `MCP_SERVER_URL`:
   ```powershell
   cd server; npm run build; npm start
   devtunnel host -p 3001 --allow-anonymous      # test only, see "Hosting"
   ```
3. **Register the SSO app** (next section) and set `ENTRA_MCP_CLIENT_ID`.
4. **Provision:** `atk provision --env dev --interactive false`. This creates the Teams app, registers SSO,
   builds and validates the package, and sideloads the agent for your account.
5. **Publish to your organization (optional):** `atk publish --env dev --interactive false`, then approve the app in
   the Microsoft 365 admin center.

The agent name is `ReqPilot` plus `APP_NAME_SUFFIX` (empty by default).

## Sign-in (Microsoft Entra SSO)

The MCP server validates Entra access tokens when `ENTRA_API_CLIENT_ID` is set.

1. Create an Entra app registration that secures the MCP server (single tenant is fine).
2. **Expose an API:** add the scope `access_as_user` and set the application ID URI to `api://<client-id>`.
   Set `requestedAccessTokenVersion` to `2`.
3. **Pre-authorize** the Microsoft Enterprise token store client `ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b`
   for that scope.
4. **Authentication:** add the web redirect URI `https://teams.microsoft.com/api/platform/v1.0/oAuthConsentRedirect`.
5. Set `ENTRA_MCP_CLIENT_ID` in `env/.env.dev` and run `atk provision`. It runs the `oauth/register` step and writes
   `MCP_AUTH_ID` and `MCP_AUTH_APP_ID_URI` to the env file.
6. Add the printed `MCP_AUTH_APP_ID_URI` as an additional identifier URI on the app registration.
7. In `server/.env` set `ENTRA_TENANT_ID` and `ENTRA_API_CLIENT_ID`. Restart the server.

"My requisitions" and "waiting on me" need each user's Entra object id to appear in F&O
(**System administration → Users**, the `mserp_workflowapprovaluserentity` entity exposes it). Users who aren't
linked get a clear message instead of data.

## Live data (Dataverse / F&O)

1. Create an Entra app registration (client credentials) for the server and a client secret.
2. Add it as an **application user** in the Dataverse environment with a security role that has the privileges below.
3. Register the same client ID in F&O (**System administration → Setup → Microsoft Entra ID applications**) mapped
   to an F&O user that can read and create purchase requisitions.
4. Copy `server/.env.example` to `server/.env` and fill in `DATAVERSE_URL`, `DATAVERSE_TENANT_ID`,
   `DATAVERSE_CLIENT_ID` and `DATAVERSE_CLIENT_SECRET`.

**Dataverse privileges the app user needs** (virtual entity names, tables that don't exist in your environment
simply return empty results for that feature):

| Feature | Read | Create |
|---|---|---|
| Requisitions | Purchase requisition headers V2, lines V2, Worker | headers V2, lines V2 |
| Approvals | Purchase requisition approval header, Workflow approval history, Workflow approval user, Purchase requisitions (BI) | |
| Purchase orders | Purchase order lines (BI), Vendor V2 | |
| Create requisition (catalog) | Released products V2, Product V2, Product category assignments, Product image attachments | |
| Spend insights | Requisition headers V2, lines V2, Purchase requisitions (BI) | |

Every `DATAVERSE_*_ENTITYSET` name and the default company / preparer can be overridden in `server/.env`.

## Before you use it in another environment

Work through this list before pointing the solution at a different tenant, F&O environment or real data.

**Hosting and network**
- [ ] **Replace the dev tunnel.** A dev tunnel is fine for a demo, but it dies when the machine sleeps and the
      URL changes (which means a new `oauth/update` and re-provision). For anything shared, host the server on
      Azure Container Apps / App Service, set `MCP_SERVER_URL` to that URL and re-run `atk provision`.
- [ ] **Never expose the server without sign-in.** The tunnel is created with `--allow-anonymous`; only the Entra
      token check protects the data. Keep `ENTRA_API_CLIENT_ID` set. If it is empty the server is open.
- [ ] Add the production host name to `validDomains` in `appPackage/manifest.json` if you move to your own domain.

**Identity and secrets**
- [ ] Create **your own** Entra app registrations (SSO app and Dataverse service principal). Do not reuse IDs from
      someone else's tenant.
- [ ] Keep secrets out of git. Put the Dataverse secret in Azure Key Vault or your host's secret store.
- [ ] Rotate any client secret that was ever pasted into a chat, ticket or log.
- [ ] Apply least privilege: grant only the Read / Create privileges listed above.

**F&O configuration**
- [ ] Set `DATAVERSE_COMPANY` (default `USMF`) and `DATAVERSE_DEFAULT_PREPARER` (default `000001`). F&O rejects a
      requisition unless the preparer is a **current worker**.
- [ ] Procurement categories and vendors in the demo data belong to the USMF demo company. Use categories valid for
      your legal entity.
- [ ] F&O rules apply to created requisitions: the requested date can't be in the past, and the budget cycle must
      cover the accounting date when a requisition is submitted.
- [ ] Check the purchase order link: POs are matched through the requisition number on the PO line.

**Publisher details**
- [ ] Replace `DEVELOPER_*` and `CONTACT_EMAIL` in `env/.env.dev` (placeholders point to example.com).
- [ ] Review the icons in `appPackage/` and the app name (`APP_NAME_SUFFIX`).

## Known limitations

- **No submit / approve / reject / cancel.** F&O has no action for these on purchase requisitions. An X++ custom API
  would be needed. Approval history is read from workflow tables; completed approvals can't be tied back to a
  requisition, so finished requisitions show only submit and outcome steps.
- **Spend insights** sum requisition **line amounts** (not PO or invoice amounts) by requested date, read up to 5,000
  records, and count only the most common currency.
- **Identity mapping** relies on the user's Entra object id being stored on the F&O user. Searching other people's
  requisitions is allowed for every signed-in user; "waiting on me" is restricted to the signed-in user.
- **Created requisitions are Drafts** and attributed to the service principal's F&O user unless a requester is given.
- The server is stateless and single-instance friendly, with in-memory caches (user directory, worker names).

## Security notes

- Tokens are validated for signature, issuer, audience, tenant and the `access_as_user` scope.
- `.env` files, `env/.env.*` (except the sample) and `appPackage/build` are git-ignored. Run
  `git status --ignored` before the first commit if you changed the ignore rules.
- Report security problems privately to the repository owner.

## Development

```powershell
cd server
npm install
npm run dev        # watch mode
npm run build      # type-check and compile to dist/
```

CI builds the server on every push (see `.github/workflows/ci.yml`).

## License

[MIT](LICENSE)

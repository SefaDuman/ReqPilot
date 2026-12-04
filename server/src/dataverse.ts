// ─────────────────────────────────────────────────────────────────────────────
// Dataverse Web API client for Dynamics 365 F&O purchase requisition virtual
// entities (mserp_*).
//
//   • Authenticates with Entra ID client credentials (service principal) and
//     caches the bearer token until it is close to expiry.
//   • Exposes searchRequisitions / getRequisition with the same shape as the
//     sample-data layer, so the MCP server is agnostic to the data source.
//
// Field names below reflect the real F&O v2 entities:
//   header: mserp_purchaserequisitionheaderv2entity
//   line:   mserp_purchaserequisitionlinev2entity
// The header carries no amount/currency (summed from lines) and status/purpose
// are choice columns read via their FormattedValue annotation.
// ─────────────────────────────────────────────────────────────────────────────

import { dataverseConfig, type DataverseConfig } from './config.js';
import type {
  ApprovalStep,
  ApprovalStepState,
  CatalogProduct,
  ConnectedPurchaseOrder,
  PendingApproval,
  PendingApprovalsInput,
  PendingApprovalsResult,
  PurchaseOrderDetail,
  PurchaseOrderLine,
  PurchaseOrderStatus,
  PurchaseOrdersInput,
  PurchaseOrdersResult,
  SpendGroup,
  SpendInsightsInput,
  SpendInsightsResult,
  CreateRequisitionInput,
  CreateRequisitionResult,
  ProductSearchResult,
  Requisition,
  RequisitionLine,
  RequisitionStatus,
  SearchFilters,
  SearchResult,
} from './types.js';

// ── Field mapping (real F&O v2 logical names) ────────────────────────────────
const H = {
  key: 'mserp_purchaserequisitionheaderv2entityid',
  number: 'mserp_requisitionnumber',
  name: 'mserp_requisitionname',
  preparer: 'mserp_preparerpersonnelnumber',
  company: 'mserp_projectbuyinglegalentityid',
  purpose: 'mserp_requisitionpurpose',
  status: 'mserp_requisitionstatus',
  requestedDate: 'mserp_defaultrequesteddate',
  justificationDetails: 'mserp_defaultbusinessjustificationdetails',
  justificationCode: 'mserp_defaultbusinessjustificationcode',
} as const;

const L = {
  requisitionNumber: 'mserp_requisitionnumber',
  lineNumber: 'mserp_requisitionlinenumber',
  description: 'mserp_linedescription',
  category: 'mserp_procurementproductcategoryname',
  itemNumber: 'mserp_itemnumber',
  vendorAccountNumber: 'mserp_vendoraccountnumber',
  requestedDate: 'mserp_requesteddate',
  deliveryAddress: 'mserp_deliveryaddressname',
  quantity: 'mserp_requestedpurchasequantity',
  unit: 'mserp_purchaseunitsymbol',
  unitPrice: 'mserp_purchaseprice',
  lineAmount: 'mserp_lineamount',
  currency: 'mserp_currencycode',
  company: 'mserp_buyinglegalentityid',
} as const;

// Worker (mserp_hcmworkerentity): resolves a personnel number to a display name.
const W = {
  personnelNumber: 'mserp_personnelnumber',
  name: 'mserp_name',
} as const;

// Released products (mserp_ecoresreleasedproductv2entity) — catalog.
const P = {
  productNumber: 'mserp_productnumber',
  itemNumber: 'mserp_itemnumber',
  searchName: 'mserp_searchname',
  unit: 'mserp_purchaseunitsymbol',
  price: 'mserp_purchaseprice',
  company: 'mserp_dataareaid',
} as const;

const PRODUCT_SELECT = [P.productNumber, P.itemNumber, P.searchName, P.unit, P.price, P.company].join(',');

// Dataverse option-set codes surfaced by the F&O virtual entities.
const PURPOSE_CODE = { Consumption: 200000000, Replenishment: 200000001 } as const;
const STATUS_DRAFT = 200000000;

const HEADER_SELECT = [
  H.key, H.number, H.name, H.preparer, H.company,
  H.purpose, H.status, H.requestedDate, H.justificationDetails, H.justificationCode,
].join(',');

const LINE_SELECT = [
  L.requisitionNumber, L.lineNumber, L.description, L.category, L.itemNumber,
  L.vendorAccountNumber, L.requestedDate, L.deliveryAddress,
  L.quantity, L.unit, L.unitPrice, L.lineAmount, L.currency, L.company,
].join(',');

const FORMATTED = '@OData.Community.Display.V1.FormattedValue';

// F&O requisition status label → our domain status.
const STATUS_MAP: Record<string, RequisitionStatus> = {
  draft: 'Draft',
  inreview: 'InReview',
  inexternalreview: 'InReview',
  approved: 'Approved',
  rejected: 'Rejected',
  cancelled: 'Cancelled',
  canceled: 'Cancelled',
  closed: 'Closed',
  budgetreserved: 'BudgetReserved',
};

// ── Token cache ──────────────────────────────────────────────────────────────
let cachedToken: { value: string; expiresAt: number } | null = null;

async function getAccessToken(cfg: DataverseConfig): Promise<string> {
  const now = Date.now();
  if (cachedToken && cachedToken.expiresAt - 60_000 > now) return cachedToken.value;

  const tokenUrl = `https://login.microsoftonline.com/${cfg.tenantId}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: cfg.clientId,
    client_secret: cfg.clientSecret,
    grant_type: 'client_credentials',
    scope: `${cfg.url}/.default`,
  });

  const res = await fetch(tokenUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body,
  });
  if (!res.ok) {
    const text = await res.text().catch(() => '');
    throw new Error(`Dataverse token request failed (${res.status}): ${text}`);
  }

  const json = (await res.json()) as { access_token: string; expires_in: number };
  cachedToken = { value: json.access_token, expiresAt: now + json.expires_in * 1000 };
  return cachedToken.value;
}

// ── OData helper ─────────────────────────────────────────────────────────────
type Row = Record<string, unknown>;

async function odataGet(cfg: DataverseConfig, pathAndQuery: string): Promise<Row[]> {
  const token = await getAccessToken(cfg);
  const url = `${cfg.url}/api/data/${cfg.apiVersion}/${pathAndQuery}`;

  const res = await fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: 'application/json',
      'OData-MaxVersion': '4.0',
      'OData-Version': '4.0',
      Prefer: 'odata.include-annotations="*"',
    },
  });
  if (!res.ok) {
    const text = await res.text().catch(() => '');
    throw new Error(`Dataverse query failed (${res.status}) for ${pathAndQuery}: ${text}`);
  }
  const json = (await res.json()) as { value?: Row[] };
  return json.value ?? [];
}

function escapeODataString(value: string): string {
  return value.replace(/'/g, "''");
}

/** Create a record via the Web API, returning the created entity (representation). */
async function odataPost(
  cfg: DataverseConfig,
  entitySet: string,
  body: Record<string, unknown>,
): Promise<Row> {
  const token = await getAccessToken(cfg);
  const url = `${cfg.url}/api/data/${cfg.apiVersion}/${entitySet}`;

  // Strip undefined values so we only send set fields.
  const payload: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(body)) if (v !== undefined && v !== null) payload[k] = v;

  const res = await fetch(url, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: 'application/json',
      'Content-Type': 'application/json',
      'OData-MaxVersion': '4.0',
      'OData-Version': '4.0',
      Prefer: 'return=representation',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) {
    const text = await res.text().catch(() => '');
    throw new Error(`Dataverse create failed (${res.status}) for ${entitySet}: ${text}`);
  }
  return (await res.json()) as Row;
}

// ── Value helpers ────────────────────────────────────────────────────────────
function num(value: unknown): number {
  const n = typeof value === 'number' ? value : parseFloat(String(value ?? ''));
  return Number.isFinite(n) ? n : 0;
}
function str(value: unknown): string {
  return value == null ? '' : String(value);
}
/** Formatted (display) value of a choice/date column, falling back to raw. */
function fv(row: Row, field: string): string {
  const formatted = row[`${field}${FORMATTED}`];
  return formatted != null ? String(formatted) : str(row[field]);
}
function mapStatus(row: Row): RequisitionStatus {
  const label = fv(row, H.status);
  const key = label.replace(/\s+/g, '').toLowerCase();
  return STATUS_MAP[key] ?? ((label || 'Draft') as RequisitionStatus);
}
function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

// ── Mapping ──────────────────────────────────────────────────────────────────
function mapLine(row: Row): RequisitionLine {
  return {
    lineNumber: num(row[L.lineNumber]),
    description: str(row[L.description]),
    category: row[L.category] ? str(row[L.category]) : undefined,
    itemNumber: row[L.itemNumber] ? str(row[L.itemNumber]) : undefined,
    vendorAccountNumber: row[L.vendorAccountNumber] ? str(row[L.vendorAccountNumber]) : undefined,
    requestedDate: row[L.requestedDate] ? fv(row, L.requestedDate) : undefined,
    deliveryAddress: row[L.deliveryAddress] ? str(row[L.deliveryAddress]) : undefined,
    quantity: num(row[L.quantity]),
    unit: row[L.unit] ? str(row[L.unit]) : undefined,
    unitPrice: num(row[L.unitPrice]),
    lineAmount: num(row[L.lineAmount]),
  };
}

function mapHeader(row: Row): Requisition {
  const justification =
    str(row[H.justificationDetails]) || str(row[H.justificationCode]) || undefined;
  const requestedDate = fv(row, H.requestedDate);
  return {
    requisitionNumber: str(row[H.number]),
    name: str(row[H.name]) || str(row[H.number]),
    requesterName: str(row[H.preparer]),
    requesterPersonnelNumber: str(row[H.preparer]) || undefined,
    company: str(row[H.company]),
    purpose: fv(row, H.purpose),
    status: mapStatus(row),
    requestedDate,
    createdOn: requestedDate,
    currency: 'USD',
    total: 0,
    businessJustification: justification,
    lines: [],
    approvals: [],
    purchaseOrders: [],
  };
}

function buildSummary(items: Requisition[]): SearchResult['summary'] {
  return {
    total: items.length,
    inReview: items.filter((r) => r.status === 'InReview').length,
    approved: items.filter((r) => r.status === 'Approved').length,
    rejected: items.filter((r) => r.status === 'Rejected').length,
    totalValue: round2(items.reduce((sum, r) => sum + r.total, 0)),
    currency: items[0]?.currency ?? 'USD',
  };
}

/** Fetch every line for a requisition number, ordered by line number. */
async function fetchLines(
  cfg: DataverseConfig,
  requisitionNumber: string,
): Promise<{ lines: RequisitionLine[]; currency: string; company: string }> {
  const q = escapeODataString(requisitionNumber);
  const rows = await odataGet(
    cfg,
    `${cfg.entitySets.lines}?$select=${LINE_SELECT}` +
      `&$filter=${L.requisitionNumber} eq '${q}'&$orderby=${L.lineNumber} asc`,
  );
  return {
    lines: rows.map(mapLine),
    currency: rows.length ? str(rows[0][L.currency]) || 'USD' : 'USD',
    company: rows.length ? str(rows[0][L.company]) : '',
  };
}

/** Fetch full lines (with totals/currency/company) for a set of requisition numbers in one query. */
async function fetchLinesGrouped(
  cfg: DataverseConfig,
  numbers: string[],
): Promise<Map<string, { lines: RequisitionLine[]; total: number; currency: string; company: string }>> {
  const grouped = new Map<
    string,
    { lines: RequisitionLine[]; total: number; currency: string; company: string }
  >();
  if (!numbers.length) return grouped;

  const clause = numbers
    .map((n) => `${L.requisitionNumber} eq '${escapeODataString(n)}'`)
    .join(' or ');
  const rows = await odataGet(
    cfg,
    `${cfg.entitySets.lines}?$select=${LINE_SELECT}&$filter=(${clause})&$orderby=${L.lineNumber} asc`,
  );

  for (const row of rows) {
    const key = str(row[L.requisitionNumber]);
    const entry =
      grouped.get(key) ?? { lines: [], total: 0, currency: str(row[L.currency]) || 'USD', company: str(row[L.company]) };
    entry.lines.push(mapLine(row));
    entry.total = round2(entry.total + num(row[L.lineAmount]));
    if (!entry.currency) entry.currency = str(row[L.currency]) || 'USD';
    if (!entry.company) entry.company = str(row[L.company]);
    grouped.set(key, entry);
  }
  return grouped;
}

// ── Worker name resolution ───────────────────────────────────────────────────
// Personnel number → display name, cached across requests. Gracefully degrades
// to the personnel number if the Worker entity isn't readable (missing privilege).
const workerNameCache = new Map<string, string>();

async function resolveWorkerNames(
  cfg: DataverseConfig,
  personnelNumbers: string[],
): Promise<Map<string, string>> {
  const resolved = new Map<string, string>();
  if (!cfg.entitySets.workers) return resolved;

  const missing = new Set<string>();
  for (const n of personnelNumbers) {
    if (!n) continue;
    const cached = workerNameCache.get(n);
    if (cached !== undefined) resolved.set(n, cached);
    else missing.add(n);
  }
  if (missing.size === 0) return resolved;

  const clause = [...missing]
    .map((n) => `${W.personnelNumber} eq '${escapeODataString(n)}'`)
    .join(' or ');
  try {
    const rows = await odataGet(
      cfg,
      `${cfg.entitySets.workers}?$select=${W.personnelNumber},${W.name}&$filter=(${clause})`,
    );
    for (const row of rows) {
      const number = str(row[W.personnelNumber]);
      const name = str(row[W.name]);
      if (number && name) {
        workerNameCache.set(number, name);
        resolved.set(number, name);
      }
    }
  } catch (err) {
    // Missing privilege or unavailable — keep personnel numbers.
    console.error(
      'Worker name lookup failed (falling back to personnel numbers):',
      err instanceof Error ? err.message : err,
    );
  }
  return resolved;
}

/** Replace each requisition's requesterName (a personnel number) with a display name. */
async function applyRequesterNames(cfg: DataverseConfig, items: Requisition[]): Promise<void> {
  const names = await resolveWorkerNames(cfg, items.map((r) => r.requesterName));
  for (const r of items) {
    const name = names.get(r.requesterName);
    if (name) r.requesterName = name;
  }
}

/**
 * Reverse lookup: personnel numbers of workers whose display name matches a term.
 * Also warms the name cache. Returns [] if unavailable or no match.
 */
async function resolveWorkerNumbersByName(cfg: DataverseConfig, nameTerm: string): Promise<string[]> {
  if (!cfg.entitySets.workers || !nameTerm.trim()) return [];
  const t = escapeODataString(nameTerm.trim());
  try {
    const rows = await odataGet(
      cfg,
      `${cfg.entitySets.workers}?$select=${W.personnelNumber},${W.name}&$filter=contains(${W.name}, '${t}')&$top=50`,
    );
    const numbers: string[] = [];
    for (const row of rows) {
      const number = str(row[W.personnelNumber]);
      const name = str(row[W.name]);
      if (number) {
        numbers.push(number);
        if (name) workerNameCache.set(number, name);
      }
    }
    return numbers;
  } catch (err) {
    console.error(
      'Worker name→number lookup failed (falling back to text match):',
      err instanceof Error ? err.message : err,
    );
    return [];
  }
}

// ── Approvals (optional custom entity, joined by requisition number) ──────────
function normalizeApprovalState(label: string): ApprovalStepState {
  const key = label.replace(/\s+/g, '').toLowerCase();
  if (key.startsWith('approv')) return 'Approved';
  if (key.startsWith('reject') || key.startsWith('deni')) return 'Rejected';
  if (key.startsWith('skip')) return 'Skipped';
  return 'Pending';
}

function mapApproval(row: Row): ApprovalStep {
  const A = dataverseConfig!.approvalFields;
  return {
    order: num(row[A.order]),
    approverName: str(row[A.approver]),
    role: str(row[A.role]),
    state: normalizeApprovalState(fv(row, A.state)),
    decidedOn: row[A.decidedOn] ? fv(row, A.decidedOn) : undefined,
    comment: row[A.comment] ? str(row[A.comment]) : undefined,
  };
}

function approvalSelect(cfg: DataverseConfig): string {
  const A = cfg.approvalFields;
  return [A.requisitionNumber, A.order, A.approver, A.role, A.state, A.decidedOn, A.comment].join(',');
}

// ── Approvals from the standard F&O workflow entities ────────────────────────
// Used when no custom approvals entity is configured. The header entity only
// exposes the *active* work items of a requisition, and the history entity has
// no requisition key (it is linked through the work item id), so the timeline is:
//   Submitted (from the requisition) → pending approver(s) → final outcome.
const WF = {
  headerSet: 'mserp_purchreqapprovalheaderentities',
  historySet: 'mserp_workflowapprovalhistoryentities',
  tableSet: 'mserp_purchreqtablebientities',
  userSet: 'mserp_workflowapprovaluserentities',
  trackingAssignment: 200000008,
  trackingSubmission: 200000022,
} as const;

interface ApprovalTarget {
  requisitionNumber: string;
  status: RequisitionStatus;
}

function orClause(field: string, values: string[], quote = true): string {
  return (
    '(' +
    values.map((v) => (quote ? `${field} eq '${escapeODataString(v)}'` : `${field} eq ${v}`)).join(' or ') +
    ')'
  );
}

async function fetchNativeApprovals(
  cfg: DataverseConfig,
  targets: ApprovalTarget[],
): Promise<Map<string, ApprovalStep[]>> {
  const result = new Map<string, ApprovalStep[]>();
  const active = targets.filter((t) => t.status !== 'Draft');
  if (!active.length) return result;
  const numbers = active.map((t) => t.requisitionNumber);

  try {
    const soft = (what: string) => (err: unknown) => {
      const msg = err instanceof Error ? err.message : String(err);
      const priv = /missing (prv\w+) privilege/.exec(msg)?.[1];
      console.error(`Approvals: ${what} unavailable${priv ? ` (service principal lacks ${priv})` : `: ${msg.slice(0, 200)}`}`);
      return [] as Row[];
    };
    const [tableRows, pendingRows] = await Promise.all([
      odataGet(
        cfg,
        `${WF.tableSet}?$select=mserp_purchreqid,mserp_submittedby,mserp_submitteddatetime` +
          `&$filter=${orClause('mserp_purchreqid', numbers)}`,
      ).catch(soft('submission info')),
      odataGet(
        cfg,
        `${WF.headerSet}?$select=mserp_requisitionnumber,mserp_approvaluser,mserp_workitemrecid_bigint` +
          `&$filter=${orClause('mserp_requisitionnumber', numbers)}`,
      ).catch(soft('pending approvals')),
    ]);

    // Assignment / submission history of the active work items.
    const workItemIds = [...new Set(pendingRows.map((r) => str(r.mserp_workitemrecid_bigint)).filter(Boolean))];
    const historyByWorkItem = new Map<string, { assigned?: Row; submitted?: Row }>();
    if (workItemIds.length) {
      const history = await odataGet(
        cfg,
        `${WF.historySet}?$select=mserp_actiontime,mserp_actionuser,mserp_trackingtype,mserp_trackingmessage,mserp_workitemrecid_bigint` +
          `&$filter=${orClause('mserp_workitemrecid_bigint', workItemIds, false)}` +
          ` and (mserp_trackingtype eq ${WF.trackingAssignment} or mserp_trackingtype eq ${WF.trackingSubmission})` +
          `&$orderby=mserp_actiontime asc`,
      ).catch(soft('approval history'));
      for (const h of history) {
        const key = str(h.mserp_workitemrecid_bigint);
        const entry = historyByWorkItem.get(key) ?? {};
        if (num(h.mserp_trackingtype) === WF.trackingSubmission) entry.submitted = h;
        else entry.assigned = h;
        historyByWorkItem.set(key, entry);
      }
    }

    // Resolve F&O user ids to display names.
    const userIds = new Set<string>();
    for (const r of tableRows) if (r.mserp_submittedby) userIds.add(str(r.mserp_submittedby));
    for (const r of pendingRows) if (r.mserp_approvaluser) userIds.add(str(r.mserp_approvaluser));
    const userNames = new Map<string, string>();
    if (userIds.size) {
      const users = await odataGet(
        cfg,
        `${WF.userSet}?$select=mserp_userid,mserp_username&$filter=${orClause('mserp_userid', [...userIds])}`,
      ).catch(soft('user names'));
      for (const u of users) userNames.set(str(u.mserp_userid), str(u.mserp_username));
    }
    const nameOf = (id: string) => userNames.get(id) || id;

    for (const t of active) {
      const table = tableRows.find((r) => str(r.mserp_purchreqid) === t.requisitionNumber);
      const pending = pendingRows.filter((r) => str(r.mserp_requisitionnumber) === t.requisitionNumber);
      const steps: ApprovalStep[] = [];

      const firstHistory = pending.length
        ? historyByWorkItem.get(str(pending[0].mserp_workitemrecid_bigint))?.submitted
        : undefined;
      const submitter = str(firstHistory?.mserp_actionuser) || str(table?.mserp_submittedby);
      const submittedAt = str(firstHistory?.mserp_actiontime) || str(table?.mserp_submitteddatetime);
      if (submitter || submittedAt) {
        steps.push({
          order: steps.length + 1,
          approverName: submitter ? nameOf(submitter) : 'Requester',
          role: 'Submitted for approval',
          state: 'Approved',
          decidedOn: submittedAt || undefined,
        });
      }

      for (const p of pending) {
        const assigned = historyByWorkItem.get(str(p.mserp_workitemrecid_bigint))?.assigned;
        const approver = str(p.mserp_approvaluser);
        steps.push({
          order: steps.length + 1,
          approverName: approver ? nameOf(approver) : 'Unassigned',
          role: 'Approver',
          state: 'Pending',
          comment: assigned ? str(assigned.mserp_trackingmessage) || undefined : undefined,
        });
      }

      if (!pending.length && (t.status === 'Approved' || t.status === 'Rejected')) {
        steps.push({
          order: steps.length + 1,
          approverName: 'Approval workflow',
          role: t.status === 'Approved' ? 'Approved' : 'Rejected',
          state: t.status,
        });
      }

      if (steps.length) result.set(t.requisitionNumber, steps);
    }
  } catch (err) {
    console.error(
      'Workflow approvals lookup failed (leaving approvals empty):',
      err instanceof Error ? err.message : err,
    );
  }
  return result;
}

/** Approval steps for one requisition number, ordered by step. */
async function fetchApprovals(cfg: DataverseConfig, target: ApprovalTarget): Promise<ApprovalStep[]> {
  if (!cfg.entitySets.approvals) {
    return (await fetchNativeApprovals(cfg, [target])).get(target.requisitionNumber) ?? [];
  }
  const requisitionNumber = target.requisitionNumber;
  const A = cfg.approvalFields;
  const q = escapeODataString(requisitionNumber);
  try {
    const rows = await odataGet(
      cfg,
      `${cfg.entitySets.approvals}?$select=${approvalSelect(cfg)}` +
        `&$filter=${A.requisitionNumber} eq '${q}'&$orderby=${A.order} asc`,
    );
    return rows.map(mapApproval);
  } catch (err) {
    console.error(
      'Approvals lookup failed (leaving approvals empty):',
      err instanceof Error ? err.message : err,
    );
    return [];
  }
}

/** Approval steps for a set of requisition numbers in one query (for the list widget). */
async function fetchApprovalsBatch(
  cfg: DataverseConfig,
  targets: ApprovalTarget[],
): Promise<Map<string, ApprovalStep[]>> {
  if (!cfg.entitySets.approvals) return fetchNativeApprovals(cfg, targets);
  const result = new Map<string, ApprovalStep[]>();
  const numbers = targets.map((t) => t.requisitionNumber);
  if (!numbers.length) return result;
  const A = cfg.approvalFields;
  const clause = numbers.map((n) => `${A.requisitionNumber} eq '${escapeODataString(n)}'`).join(' or ');
  try {
    const rows = await odataGet(
      cfg,
      `${cfg.entitySets.approvals}?$select=${approvalSelect(cfg)}&$filter=(${clause})&$orderby=${A.order} asc`,
    );
    for (const row of rows) {
      const key = str(row[A.requisitionNumber]);
      const arr = result.get(key) ?? [];
      arr.push(mapApproval(row));
      result.set(key, arr);
    }
  } catch (err) {
    console.error(
      'Approvals batch lookup failed (leaving approvals empty):',
      err instanceof Error ? err.message : err,
    );
  }
  return result;
}

// ── Connected purchase orders ────────────────────────────────────────────────
// PO lines carry the originating requisition number (mserp_purchreqid), so the
// link is: requisition → purchase order lines → purchase order (grouped by id).
const PO = {
  lineSet: 'mserp_purchlinebientities',
  vendorSet: 'mserp_vendvendorv2entities',
  statusOpen: 200000001,
  statusReceived: 200000002,
  statusInvoiced: 200000003,
  statusCanceled: 200000004,
} as const;

function poLineStatus(row: Row, quantity: number, received: number): PurchaseOrderStatus {
  switch (num(row.mserp_purchstatus)) {
    case PO.statusCanceled:
      return 'Canceled';
    case PO.statusInvoiced:
      return 'Invoiced';
    case PO.statusReceived:
      return 'Received';
    default:
      return received > 0 && received < quantity ? 'PartiallyReceived' : received >= quantity && quantity > 0 ? 'Received' : 'Ordered';
  }
}

function mapPoLine(row: Row): PurchaseOrderLine {
  const quantity = num(row.mserp_purchqty);
  const code = num(row.mserp_purchstatus);
  const canceled = code === PO.statusCanceled;
  const clamp = (v: number) => Math.min(quantity, Math.max(0, v));
  let received = row.mserp_remainpurchphysical != null ? clamp(quantity - num(row.mserp_remainpurchphysical)) : 0;
  let invoiced = row.mserp_remainpurchfinancial != null ? clamp(quantity - num(row.mserp_remainpurchfinancial)) : 0;
  if (code === PO.statusInvoiced) received = invoiced = quantity;
  else if (code === PO.statusReceived) received = quantity;
  if (canceled) received = invoiced = 0;
  return {
    lineNumber: num(row.mserp_linenumber),
    itemNumber: row.mserp_itemid ? str(row.mserp_itemid) : undefined,
    description: str(row.mserp_name) || str(row.mserp_itemid),
    quantity,
    received,
    invoiced,
    unit: row.mserp_purchunit ? str(row.mserp_purchunit) : undefined,
    unitPrice: num(row.mserp_purchprice),
    lineAmount: num(row.mserp_lineamount),
    deliveryDate: row.mserp_deliverydate ? str(row.mserp_deliverydate) : undefined,
    status: poLineStatus(row, quantity, received),
  };
}

function poStatus(lines: PurchaseOrderLine[]): PurchaseOrderStatus {
  const live = lines.filter((l) => l.status !== 'Canceled');
  if (!live.length) return 'Canceled';
  if (live.every((l) => l.status === 'Invoiced')) return 'Invoiced';
  if (live.every((l) => l.status === 'Invoiced' || l.status === 'Received')) return 'Received';
  return live.some((l) => l.received > 0) ? 'PartiallyReceived' : 'Ordered';
}

const PO_SELECT = [
  'mserp_purchid', 'mserp_vendaccount', 'mserp_dataareaid', 'mserp_currencycode', 'mserp_linenumber',
  'mserp_itemid', 'mserp_name', 'mserp_purchqty', 'mserp_purchunit', 'mserp_purchprice', 'mserp_lineamount',
  'mserp_deliverydate', 'mserp_createdon', 'mserp_purchstatus', 'mserp_remainpurchphysical',
  'mserp_remainpurchfinancial',
].join(',');

/** Purchase orders (grouped from their lines) matching an OData filter on the PO line entity. */
async function fetchPurchaseOrderDetails(cfg: DataverseConfig, filter: string): Promise<PurchaseOrderDetail[]> {
  const lines = await odataGet(cfg, `${PO.lineSet}?$select=${PO_SELECT}&$filter=${filter}&$orderby=mserp_linenumber asc`);
  if (!lines.length) return [];

  const byPo = new Map<string, Row[]>();
  for (const l of lines) {
    const key = `${str(l.mserp_dataareaid).toLowerCase()}|${str(l.mserp_purchid)}`;
    byPo.set(key, [...(byPo.get(key) ?? []), l]);
  }

  const accounts = [...new Set(lines.map((l) => str(l.mserp_vendaccount)).filter(Boolean))];
  const vendorNames = new Map<string, string>();
  if (accounts.length) {
    const vendors = await odataGet(
      cfg,
      `${PO.vendorSet}?$select=mserp_vendoraccountnumber,mserp_dataareaid,mserp_vendororganizationname` +
        `&$filter=${orClause('mserp_vendoraccountnumber', accounts)}`,
    ).catch((err) => {
      console.error(
        'Purchase orders: vendor names unavailable:',
        err instanceof Error ? err.message.slice(0, 200) : err,
      );
      return [] as Row[];
    });
    for (const v of vendors) {
      const key = `${str(v.mserp_dataareaid).toLowerCase()}|${str(v.mserp_vendoraccountnumber).toLowerCase()}`;
      vendorNames.set(key, str(v.mserp_vendororganizationname).replace(/\s+/g, ' ').trim());
    }
  }

  return [...byPo.values()]
    .map((rows): PurchaseOrderDetail => {
      const poLines = rows.map(mapPoLine);
      const status = poStatus(poLines);
      const counted = status === 'Canceled' ? poLines : poLines.filter((l) => l.status !== 'Canceled');
      const first = rows[0];
      const company = str(first.mserp_dataareaid).toUpperCase();
      const account = str(first.mserp_vendaccount);
      const dates = rows.map((r) => str(r.mserp_deliverydate)).filter(Boolean).sort();
      const created = rows.map((r) => str(r.mserp_createdon)).filter(Boolean).sort();
      return {
        purchaseOrderNumber: str(first.mserp_purchid),
        vendorAccount: account,
        vendorName: vendorNames.get(`${company.toLowerCase()}|${account.toLowerCase()}`) || account,
        company,
        currency: str(first.mserp_currencycode) || 'USD',
        status,
        createdOn: created[0],
        deliveryDate: dates[dates.length - 1],
        total: round2(counted.reduce((sum, l) => sum + l.lineAmount, 0)),
        quantity: counted.reduce((sum, l) => sum + l.quantity, 0),
        received: counted.reduce((sum, l) => sum + l.received, 0),
        invoiced: counted.reduce((sum, l) => sum + l.invoiced, 0),
        lines: poLines,
      };
    })
    .sort((a, b) => a.purchaseOrderNumber.localeCompare(b.purchaseOrderNumber));
}

function companyClause(company: string | undefined): string {
  return company ? ` and mserp_dataareaid eq '${escapeODataString(company.toLowerCase())}'` : '';
}

/** Lightweight list of POs for the requisition status widget (never throws). */
async function fetchPurchaseOrders(
  cfg: DataverseConfig,
  requisition: Requisition,
): Promise<ConnectedPurchaseOrder[]> {
  try {
    const details = await fetchPurchaseOrderDetails(
      cfg,
      `mserp_purchreqid eq '${escapeODataString(requisition.requisitionNumber)}'${companyClause(requisition.company)}`,
    );
    return details.map((d) => ({
      purchaseOrderNumber: d.purchaseOrderNumber,
      vendorName: d.vendorName,
      status: d.status,
      total: d.total,
    }));
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    const priv = /missing (prv\w+) privilege/.exec(msg)?.[1];
    console.error(
      `Purchase orders unavailable${priv ? ` (service principal lacks ${priv})` : `: ${msg.slice(0, 200)}`}`,
    );
    return [];
  }
}

/** Full purchase order detail by requisition number or PO number (throws on data errors). */
export async function getPurchaseOrdersFromDataverse(input: PurchaseOrdersInput): Promise<PurchaseOrdersResult> {
  const cfg = dataverseConfig!;
  const result: PurchaseOrdersResult = {
    query: (input.requisition || input.purchaseOrder || '').trim(),
    purchaseOrders: [],
    summary: { count: 0, total: 0, currency: 'USD', open: 0, received: 0, invoiced: 0 },
  };

  if (input.requisition?.trim()) {
    const q = escapeODataString(input.requisition.trim());
    const rows = await odataGet(
      cfg,
      `${cfg.entitySets.requisitions}?$select=${H.number},${H.name},${H.company}` +
        `&$filter=${H.number} eq '${q}' or contains(${H.name}, '${q}')&$top=1`,
    );
    if (!rows.length) return result;
    const number = str(rows[0][H.number]);
    result.requisitionNumber = number;
    result.requisitionName = str(rows[0][H.name]);
    result.purchaseOrders = await fetchPurchaseOrderDetails(
      cfg,
      `mserp_purchreqid eq '${escapeODataString(number)}'${companyClause(input.company || str(rows[0][H.company]))}`,
    );
  } else if (input.purchaseOrder?.trim()) {
    result.purchaseOrders = await fetchPurchaseOrderDetails(
      cfg,
      `mserp_purchid eq '${escapeODataString(input.purchaseOrder.trim())}'${companyClause(input.company || cfg.company)}`,
    );
  }

  const pos = result.purchaseOrders.filter((p) => p.status !== 'Canceled');
  result.summary = {
    count: result.purchaseOrders.length,
    total: round2(pos.reduce((sum, p) => sum + p.total, 0)),
    currency: result.purchaseOrders[0]?.currency ?? 'USD',
    open: pos.filter((p) => p.status === 'Ordered' || p.status === 'PartiallyReceived').length,
    received: pos.filter((p) => p.status === 'Received').length,
    invoiced: pos.filter((p) => p.status === 'Invoiced').length,
  };
  return result;
}

// ── Pending approvals ("waiting on me") ──────────────────────────────────────
function parseDueDate(message: string): string | undefined {
  const m = /Due date (\d{1,2})\/(\d{1,2})\/(\d{4}) (\d{1,2}):(\d{2}):(\d{2}) ([ap]m)/i.exec(message);
  if (!m) return undefined;
  let hour = parseInt(m[4], 10) % 12;
  if (m[7].toLowerCase() === 'pm') hour += 12;
  const p = (n: number | string) => String(n).padStart(2, '0');
  return `${m[3]}-${p(m[1])}-${p(m[2])}T${p(hour)}:${m[5]}:${m[6]}`;
}

/** Resolve a user id or (partial) display name to an F&O user id. */
async function resolveApprover(
  cfg: DataverseConfig,
  term: string,
): Promise<{ id: string; name?: string } | { error: string }> {
  const t = escapeODataString(term);
  const users = await odataGet(
    cfg,
    `${WF.userSet}?$select=mserp_userid,mserp_username` +
      `&$filter=mserp_userid eq '${t}' or contains(mserp_username, '${t}')&$top=50`,
  ).catch((err) => {
    console.error('Approver lookup unavailable:', err instanceof Error ? err.message.slice(0, 200) : err);
    return [] as Row[];
  });

  const byId = new Map<string, string>();
  for (const u of users) byId.set(str(u.mserp_userid), str(u.mserp_username));
  const exact = [...byId.entries()].find(
    ([id, name]) => id.toLowerCase() === term.toLowerCase() || name.toLowerCase() === term.toLowerCase(),
  );
  if (exact) return { id: exact[0], name: exact[1] || undefined };
  if (byId.size === 1) {
    const [id, name] = [...byId.entries()][0];
    return { id, name: name || undefined };
  }
  if (byId.size > 1) {
    const options = [...byId.entries()].slice(0, 5).map(([id, name]) => `${name || id} (${id})`).join(', ');
    return { error: `Several users match "${term}": ${options}. Please give the user ID.` };
  }
  return { id: term };
}

/** Requisitions currently waiting for a given approver (F&O user id or name). Throws on data errors. */
export async function getPendingApprovalsFromDataverse(
  input: PendingApprovalsInput,
): Promise<PendingApprovalsResult> {
  const cfg = dataverseConfig!;
  const query = input.approver.trim();
  const result: PendingApprovalsResult = {
    query,
    items: [],
    summary: { count: 0, overdue: 0, totalValue: 0, currency: 'USD' },
  };

  const approver = await resolveApprover(cfg, query);
  if ('error' in approver) return { ...result, error: approver.error };
  result.approverId = approver.id;
  result.approverName = approver.name;

  const pending = await odataGet(
    cfg,
    `${WF.headerSet}?$select=mserp_requisitionnumber,mserp_approvaluser,mserp_workitemrecid_bigint,mserp_workflowcomment` +
      `&$filter=mserp_approvaluser eq '${escapeODataString(approver.id)}'`,
  );
  if (!pending.length) return result;

  const numbers = [...new Set(pending.map((p) => str(p.mserp_requisitionnumber)))];
  const workItemIds = [...new Set(pending.map((p) => str(p.mserp_workitemrecid_bigint)).filter(Boolean))];

  const [headerRows, grouped, history] = await Promise.all([
    odataGet(cfg, `${cfg.entitySets.requisitions}?$select=${HEADER_SELECT}&$filter=${orClause(H.number, numbers)}`),
    fetchLinesGrouped(cfg, numbers).catch(() => new Map()),
    workItemIds.length
      ? odataGet(
          cfg,
          `${WF.historySet}?$select=mserp_actiontime,mserp_trackingtype,mserp_trackingmessage,mserp_workitemrecid_bigint` +
            `&$filter=${orClause('mserp_workitemrecid_bigint', workItemIds, false)}` +
            ` and (mserp_trackingtype eq ${WF.trackingAssignment} or mserp_trackingtype eq ${WF.trackingSubmission})` +
            `&$orderby=mserp_actiontime asc`,
        ).catch(() => [] as Row[])
      : Promise.resolve([] as Row[]),
  ]);

  const requisitions = headerRows.map(mapHeader);
  await applyRequesterNames(cfg, requisitions);

  const now = Date.now();
  const items: PendingApproval[] = [];
  for (const p of pending) {
    const number = str(p.mserp_requisitionnumber);
    const req = requisitions.find((r) => r.requisitionNumber === number);
    if (!req) continue;
    const g = grouped.get(number);
    const workItem = str(p.mserp_workitemrecid_bigint);
    const rows = history.filter((h) => str(h.mserp_workitemrecid_bigint) === workItem);
    const assigned = rows.filter((h) => num(h.mserp_trackingtype) === WF.trackingAssignment).pop();
    const submitted = rows.find((h) => num(h.mserp_trackingtype) === WF.trackingSubmission);
    const dueOn = assigned ? parseDueDate(str(assigned.mserp_trackingmessage)) : undefined;
    items.push({
      requisitionNumber: number,
      name: req.name,
      requesterName: req.requesterName,
      company: req.company || g?.company || '',
      currency: g?.currency ?? 'USD',
      total: g?.total ?? 0,
      lineCount: g?.lines.length ?? 0,
      topLine: g?.lines[0]?.description,
      submittedOn: submitted ? str(submitted.mserp_actiontime) : undefined,
      assignedOn: assigned ? str(assigned.mserp_actiontime) : undefined,
      dueOn,
      overdue: dueOn ? Date.parse(dueOn) < now : false,
      comment: str(p.mserp_workflowcomment) || undefined,
    });
  }

  items.sort(
    (a, b) =>
      Number(b.overdue) - Number(a.overdue) ||
      (a.dueOn ?? '9999').localeCompare(b.dueOn ?? '9999') ||
      b.requisitionNumber.localeCompare(a.requisitionNumber),
  );
  result.items = items;
  result.summary = {
    count: items.length,
    overdue: items.filter((i) => i.overdue).length,
    totalValue: round2(items.reduce((sum, i) => sum + i.total, 0)),
    currency: items[0]?.currency ?? 'USD',
  };
  return result;
}

// ── Signed-in user → F&O user ────────────────────────────────────────────────
// The user entity exposes the Entra object id as a memo column that cannot be
// filtered server-side, so the directory is loaded once and cached.
export interface FnoUser {
  userId: string;
  userName: string;
}

let userDirectory: { byOid: Map<string, FnoUser>; loadedAt: number } | null = null;
const USER_DIRECTORY_TTL_MS = 10 * 60_000;
const USER_DIRECTORY_MISS_REFRESH_MS = 60_000;

async function loadUserDirectory(cfg: DataverseConfig): Promise<void> {
  const rows = await odataGet(
    cfg,
    `${WF.userSet}?$select=mserp_userid,mserp_username,mserp_userobjectid&$top=5000`,
  );
  const byOid = new Map<string, FnoUser>();
  for (const r of rows) {
    const oid = str(r.mserp_userobjectid).toLowerCase();
    if (!oid || /^0+(-0+)*$/.test(oid.replace(/-/g, '0'))) continue;
    byOid.set(oid, { userId: str(r.mserp_userid), userName: str(r.mserp_username) || str(r.mserp_userid) });
  }
  userDirectory = { byOid, loadedAt: Date.now() };
}

/** The F&O user whose Entra object id matches, or undefined when the account isn't linked. */
export async function resolveFnoUserByObjectId(oid: string): Promise<FnoUser | undefined> {
  const cfg = dataverseConfig!;
  const key = oid.toLowerCase();
  const age = userDirectory ? Date.now() - userDirectory.loadedAt : Infinity;
  if (!userDirectory || age > USER_DIRECTORY_TTL_MS) await loadUserDirectory(cfg);
  let user = userDirectory!.byOid.get(key);
  if (!user && Date.now() - userDirectory!.loadedAt > USER_DIRECTORY_MISS_REFRESH_MS) {
    await loadUserDirectory(cfg);
    user = userDirectory!.byOid.get(key);
  }
  return user;
}

// ── Spend insights ───────────────────────────────────────────────────────────
const DEFAULT_SPEND_STATUSES: RequisitionStatus[] = ['InReview', 'Approved', 'Closed', 'BudgetReserved'];
const SPEND_MAX_ROWS = 5000;
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

/** Like odataGet but follows @odata.nextLink up to maxRows. */
async function odataGetAll(
  cfg: DataverseConfig,
  pathAndQuery: string,
  maxRows: number,
): Promise<{ rows: Row[]; truncated: boolean }> {
  const token = await getAccessToken(cfg);
  const rows: Row[] = [];
  let url: string | undefined = `${cfg.url}/api/data/${cfg.apiVersion}/${pathAndQuery}`;
  while (url) {
    const res: Response = await fetch(url, {
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: 'application/json',
        'OData-MaxVersion': '4.0',
        'OData-Version': '4.0',
        Prefer: 'odata.include-annotations="*"',
      },
    });
    if (!res.ok) {
      const text = await res.text().catch(() => '');
      throw new Error(`Dataverse query failed (${res.status}) for ${pathAndQuery}: ${text}`);
    }
    const json = (await res.json()) as { value?: Row[]; '@odata.nextLink'?: string };
    rows.push(...(json.value ?? []));
    if (rows.length >= maxRows) return { rows: rows.slice(0, maxRows), truncated: Boolean(json['@odata.nextLink']) || rows.length > maxRows };
    url = json['@odata.nextLink'];
  }
  return { rows, truncated: false };
}

/** Spend (requisition line amounts) grouped by category, vendor, month or status. Throws on data errors. */
export async function getSpendInsightsFromDataverse(input: SpendInsightsInput): Promise<SpendInsightsResult> {
  const cfg = dataverseConfig!;
  const groupBy = input.groupBy ?? 'category';
  const statuses = input.status?.length ? input.status : DEFAULT_SPEND_STATUSES;
  const from = input.from && DATE_RE.test(input.from) ? input.from : undefined;
  const to = input.to && DATE_RE.test(input.to) ? input.to : undefined;

  const filters: string[] = [];
  if (from) filters.push(`${L.requestedDate} ge ${from}T00:00:00Z`);
  if (to) filters.push(`${L.requestedDate} le ${to}T23:59:59Z`);
  const lineQuery =
    `${cfg.entitySets.lines}?$select=${L.requisitionNumber},${L.lineAmount},${L.currency},` +
    `${L.category},${L.vendorAccountNumber},${L.requestedDate},${L.company}` +
    (filters.length ? `&$filter=${filters.join(' and ')}` : '');

  const [lineRes, headerRes, mineRes] = await Promise.all([
    odataGetAll(cfg, lineQuery, SPEND_MAX_ROWS),
    odataGetAll(cfg, `${cfg.entitySets.requisitions}?$select=${H.number},${H.name},${H.status}`, SPEND_MAX_ROWS),
    input.createdBy
      ? odataGetAll(
          cfg,
          `${WF.tableSet}?$select=mserp_purchreqid&$filter=mserp_syscreatedby eq '${escapeODataString(input.createdBy)}'`,
          SPEND_MAX_ROWS,
        )
      : Promise.resolve({ rows: [] as Row[], truncated: false }),
  ]);

  const headers = new Map<string, { name: string; status: RequisitionStatus }>();
  for (const h of headerRes.rows) headers.set(str(h[H.number]), { name: str(h[H.name]), status: mapStatus(h) });
  const mine = input.createdBy ? new Set(mineRes.rows.map((r) => str(r.mserp_purchreqid))) : null;
  const wanted = new Set<RequisitionStatus>(statuses);

  // Included lines: header found, status wanted, and (for "my spend") created by the user.
  const included = lineRes.rows.filter((l) => {
    const n = str(l[L.requisitionNumber]);
    const h = headers.get(n);
    return h && wanted.has(h.status) && (!mine || mine.has(n));
  });

  const currencyCount = new Map<string, number>();
  for (const l of included) {
    const c = str(l[L.currency]) || 'USD';
    currencyCount.set(c, (currencyCount.get(c) ?? 0) + 1);
  }
  const currency = [...currencyCount.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 'USD';
  const lines = included.filter((l) => (str(l[L.currency]) || 'USD') === currency);

  const monthOf = (l: Row) => str(l[L.requestedDate]).slice(0, 7) || 'No date';
  const keyOf = (l: Row): string => {
    switch (groupBy) {
      case 'vendor':
        return str(l[L.vendorAccountNumber]) || 'No vendor';
      case 'month':
        return monthOf(l);
      case 'status':
        return headers.get(str(l[L.requisitionNumber]))!.status;
      default:
        return str(l[L.category]) || 'Uncategorized';
    }
  };

  const total = round2(lines.reduce((s, l) => s + num(l[L.lineAmount]), 0));
  const buckets = new Map<string, { amount: number; reqs: Set<string>; lines: number; company: string }>();
  const byReq = new Map<string, number>();
  const byMonth = new Map<string, number>();
  for (const l of lines) {
    const amount = num(l[L.lineAmount]);
    const n = str(l[L.requisitionNumber]);
    const key = keyOf(l);
    const b = buckets.get(key) ?? { amount: 0, reqs: new Set<string>(), lines: 0, company: str(l[L.company]) };
    b.amount += amount;
    b.reqs.add(n);
    b.lines += 1;
    buckets.set(key, b);
    byReq.set(n, (byReq.get(n) ?? 0) + amount);
    const m = monthOf(l);
    if (m !== 'No date') byMonth.set(m, (byMonth.get(m) ?? 0) + amount);
  }

  let vendorNames = new Map<string, string>();
  if (groupBy === 'vendor' && buckets.size) {
    const accounts = [...buckets.keys()].filter((k) => k !== 'No vendor').slice(0, 40);
    if (accounts.length) {
      const vendors = await odataGet(
        cfg,
        `${PO.vendorSet}?$select=mserp_vendoraccountnumber,mserp_dataareaid,mserp_vendororganizationname` +
          `&$filter=${orClause('mserp_vendoraccountnumber', accounts)}`,
      ).catch(() => [] as Row[]);
      vendorNames = new Map(
        vendors.map((v) => [
          `${str(v.mserp_dataareaid).toLowerCase()}|${str(v.mserp_vendoraccountnumber).toLowerCase()}`,
          str(v.mserp_vendororganizationname).replace(/\s+/g, ' ').trim(),
        ]),
      );
    }
  }

  const label = (key: string, company: string): string => {
    if (groupBy === 'vendor') {
      const name = vendorNames.get(`${company.toLowerCase()}|${key.toLowerCase()}`);
      return name ? `${name} (${key})` : key;
    }
    return key;
  };

  let groups: SpendGroup[] = [...buckets.entries()].map(([key, b]) => ({
    key,
    label: label(key, b.company),
    amount: round2(b.amount),
    share: total ? b.amount / total : 0,
    requisitions: b.reqs.size,
    lines: b.lines,
  }));
  groups = groupBy === 'month' ? groups.sort((a, b) => a.key.localeCompare(b.key)) : groups.sort((a, b) => b.amount - a.amount);
  if (groupBy !== 'month' && groups.length > 8) {
    const rest = groups.slice(8);
    groups = groups.slice(0, 8);
    groups.push({
      key: 'other',
      label: `Other (${rest.length})`,
      amount: round2(rest.reduce((s, g) => s + g.amount, 0)),
      share: rest.reduce((s, g) => s + g.share, 0),
      requisitions: rest.reduce((s, g) => s + g.requisitions, 0),
      lines: rest.reduce((s, g) => s + g.lines, 0),
    });
  }

  const reqCount = new Set(lines.map((l) => str(l[L.requisitionNumber]))).size;
  return {
    groupBy,
    scope: input.createdBy ? 'mine' : 'all',
    currency,
    from,
    to,
    statuses,
    total,
    requisitionCount: reqCount,
    lineCount: lines.length,
    average: reqCount ? round2(total / reqCount) : 0,
    groups,
    trend: [...byMonth.entries()]
      .sort(([a], [b]) => a.localeCompare(b))
      .slice(-12)
      .map(([month, amount]) => ({ month, amount: round2(amount) })),
    topRequisitions: [...byReq.entries()]
      .sort((a, b) => b[1] - a[1])
      .slice(0, 5)
      .map(([n, amount]) => ({ requisitionNumber: n, name: headers.get(n)?.name || n, amount: round2(amount) })),
    excludedOtherCurrency: included.length - lines.length,
    truncated: lineRes.truncated || headerRes.truncated,
  };
}

// ── Public API ───────────────────────────────────────────────────────────────
export async function searchRequisitionsFromDataverse(
  filters: SearchFilters = {},
): Promise<SearchResult> {
  const cfg = dataverseConfig!;
  const clauses: string[] = [];

  if (filters.createdBy?.trim()) {
    // "My requisitions": the F&O user that created the requisition. The status filter is applied
    // here too, because the number list is capped (the OData filter depth limit is 50).
    const statusCodes: Partial<Record<RequisitionStatus, number>> = {
      Draft: 200000000, InReview: 200000001, Rejected: 200000002, Approved: 200000003,
      Cancelled: 200000004, Closed: 200000005, BudgetReserved: 200000006,
    };
    const codes = (filters.status ?? []).map((s) => statusCodes[s]).filter((c): c is number => c !== undefined);
    const statusClause = codes.length ? ` and ${orClause('mserp_requisitionstatus', codes.map(String), false)}` : '';
    const rows = await odataGet(
      cfg,
      `${WF.tableSet}?$select=mserp_purchreqid` +
        `&$filter=mserp_syscreatedby eq '${escapeODataString(filters.createdBy.trim())}'${statusClause}` +
        `&$orderby=mserp_purchreqid desc&$top=40`,
    );
    const numbers = rows.map((r) => str(r.mserp_purchreqid)).filter(Boolean);
    clauses.push(numbers.length ? orClause(H.number, numbers) : `${H.number} eq ''`);
  }

  if (filters.requester?.trim()) {
    const term = filters.requester.trim();
    const numbers = await resolveWorkerNumbersByName(cfg, term);
    if (numbers.length) {
      // Match requisitions prepared by any worker whose name matched.
      const byNumber = numbers.map((n) => `${H.preparer} eq '${escapeODataString(n)}'`).join(' or ');
      clauses.push(`(${byNumber})`);
    } else {
      // No worker match (or lookup unavailable) — fall back to text match.
      const t = escapeODataString(term);
      clauses.push(`(contains(${H.name}, '${t}') or contains(${H.preparer}, '${t}'))`);
    }
  }
  if (filters.query?.trim()) {
    const q = escapeODataString(filters.query.trim());
    clauses.push(`(contains(${H.number}, '${q}') or contains(${H.name}, '${q}'))`);
  }

  const limit = filters.limit ?? 20;
  // Status is a choice column filtered client-side, so over-fetch when needed.
  const top = filters.status?.length ? Math.max(limit, 100) : limit;

  const parts = [`$select=${HEADER_SELECT}`, `$orderby=${H.number} desc`, `$top=${top}`];
  if (clauses.length) parts.push(`$filter=${clauses.join(' and ')}`);

  const rows = await odataGet(cfg, `${cfg.entitySets.requisitions}?${parts.join('&')}`);
  let items = rows.map(mapHeader);

  if (filters.status?.length) {
    const wanted = new Set(filters.status);
    items = items.filter((r) => wanted.has(r.status));
  }
  items = items.slice(0, limit);

  const grouped = await fetchLinesGrouped(cfg, items.map((r) => r.requisitionNumber)).catch(
    () => new Map(),
  );
  for (const r of items) {
    const g = grouped.get(r.requisitionNumber);
    if (g) {
      r.lines = g.lines;
      r.total = g.total;
      r.currency = g.currency;
      if (!r.company) r.company = g.company;
    }
  }

  await applyRequesterNames(cfg, items);

  const approvalsByReq = await fetchApprovalsBatch(cfg, items);
  for (const r of items) {
    const approvals = approvalsByReq.get(r.requisitionNumber);
    if (approvals) r.approvals = approvals;
  }

  return { items, summary: buildSummary(items) };
}

export async function getRequisitionFromDataverse(
  numberOrQuery: string,
): Promise<Requisition | undefined> {
  const cfg = dataverseConfig!;
  const term = numberOrQuery.trim();
  if (!term) return undefined;
  const q = escapeODataString(term);

  // Exact number first, then a fuzzy match on number/name.
  let rows = await odataGet(
    cfg,
    `${cfg.entitySets.requisitions}?$select=${HEADER_SELECT}&$filter=${H.number} eq '${q}'&$top=1`,
  );
  if (!rows.length) {
    rows = await odataGet(
      cfg,
      `${cfg.entitySets.requisitions}?$select=${HEADER_SELECT}` +
        `&$filter=contains(${H.number}, '${q}') or contains(${H.name}, '${q}')&$top=1`,
    );
  }
  if (!rows.length) return undefined;

  const requisition = mapHeader(rows[0]);
  const { lines, currency, company } = await fetchLines(cfg, requisition.requisitionNumber).catch(
    () => ({ lines: [] as RequisitionLine[], currency: 'USD', company: '' }),
  );
  requisition.lines = lines;
  requisition.currency = currency;
  if (!requisition.company) requisition.company = company;
  requisition.total = round2(lines.reduce((sum, l) => sum + l.lineAmount, 0));
  await applyRequesterNames(cfg, [requisition]);
  requisition.approvals = await fetchApprovals(cfg, requisition);
  requisition.purchaseOrders = await fetchPurchaseOrders(cfg, requisition);
  return requisition;
}

// ── Product catalog ──────────────────────────────────────────────────────────
function mapProduct(row: Row, company: string): CatalogProduct {
  const productNumber = str(row[P.productNumber]);
  return {
    productNumber,
    itemNumber: str(row[P.itemNumber]) || productNumber,
    name: str(row[P.searchName]) || productNumber,
    unit: str(row[P.unit]) || 'ea',
    indicativePrice: num(row[P.price]),
    company: str(row[P.company]) || company,
  };
}

/** OData clause restricting category assignments to the procurement hierarchy. */
function procurementHierClause(cfg: DataverseConfig): string {
  return cfg.procurementHierarchy
    ? `mserp_productcategoryhierarchyname eq '${escapeODataString(cfg.procurementHierarchy)}'`
    : `contains(mserp_productcategoryhierarchyname,'Procurement')`;
}

// Product images: item number → data URL (or '' when none). Cached across requests.
const productImageCache = new Map<string, string>();

/** Load product images (base64 attachments) for item numbers; best-effort. */
async function fetchProductImages(
  cfg: DataverseConfig,
  itemNumbers: string[],
): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  if (!cfg.entitySets.productImages) return out;

  const missing: string[] = [];
  for (const it of itemNumbers) {
    if (!it) continue;
    const cached = productImageCache.get(it);
    if (cached !== undefined) {
      if (cached) out.set(it, cached);
    } else missing.push(it);
  }
  if (!missing.length) return out;

  const CHUNK = 10;
  for (let i = 0; i < missing.length; i += CHUNK) {
    const chunk = missing.slice(i, i + CHUNK);
    const clause = chunk.map((n) => `mserp_itemnumber eq '${escapeODataString(n)}'`).join(' or ');
    try {
      const rows = await odataGet(
        cfg,
        `${cfg.entitySets.productImages}?$select=mserp_itemnumber,mserp_attachment&$filter=(${clause})&$top=${chunk.length}`,
      );
      const seen = new Set<string>();
      for (const r of rows) {
        const it = str(r['mserp_itemnumber']);
        const b64 = str(r['mserp_attachment']);
        if (it && b64 && !seen.has(it)) {
          const url = `data:image/jpeg;base64,${b64}`;
          productImageCache.set(it, url);
          out.set(it, url);
          seen.add(it);
        }
      }
      // Cache misses as empty so we don't re-query them.
      for (const it of chunk) if (!seen.has(it)) productImageCache.set(it, '');
    } catch (err) {
      // Image entity unreadable — cache nothing, just skip (placeholder used).
      console.error(
        'Product image lookup unavailable (using placeholders):',
        err instanceof Error ? err.message : err,
      );
      return out;
    }
  }
  return out;
}

/** Fetch released products (company-scoped) for a set of product numbers, in chunks. */
async function fetchReleasedByNumbers(
  cfg: DataverseConfig,
  co: string,
  numbers: string[],
): Promise<Row[]> {
  const out: Row[] = [];
  const CHUNK = 20;
  for (let i = 0; i < numbers.length; i += CHUNK) {
    const chunk = numbers.slice(i, i + CHUNK);
    const clause = chunk.map((n) => `${P.productNumber} eq '${escapeODataString(n)}'`).join(' or ');
    const filter = `${P.company} eq '${escapeODataString(co)}' and (${clause})`;
    const rows = await odataGet(
      cfg,
      `${cfg.entitySets.releasedProducts}?$select=${PRODUCT_SELECT}&$filter=${filter}&$top=${chunk.length}`,
    );
    out.push(...rows);
  }
  return out;
}

export async function searchProductsFromDataverse(
  query: string,
  company?: string,
  limit = 24,
): Promise<ProductSearchResult> {
  const cfg = dataverseConfig!;
  const co = (company || cfg.company).trim();
  const q = escapeODataString(query.trim());

  // Gather candidate product numbers from two sources so common terms match even
  // though the released-product searchname is truncated to 20 chars:
  const nameByNumber = new Map<string, string>(); // full product name (master)
  const candidateNumbers = new Set<string>();

  // A) Product master — full (untruncated) product names (needs Read on product v2).
  if (cfg.entitySets.productMaster && q) {
    try {
      const masters = await odataGet(
        cfg,
        `${cfg.entitySets.productMaster}?$select=mserp_productnumber,mserp_productname` +
          `&$filter=contains(mserp_productname,'${q}')&$top=100`,
      );
      for (const m of masters) {
        const n = str(m['mserp_productnumber']);
        if (n) {
          nameByNumber.set(n, str(m['mserp_productname']));
          candidateNumbers.add(n);
        }
      }
    } catch {
      /* master not readable — fall back to searchname only */
    }
  }

  // B) Procurement category name — so "coffee" matches the "ROASTED COFFEE BEANS"
  //    category even when product names don't contain the term.
  if (cfg.entitySets.categoryAssignments && q) {
    try {
      const catRows = await odataGet(
        cfg,
        `${cfg.entitySets.categoryAssignments}?$select=mserp_productnumber` +
          `&$filter=contains(mserp_productcategoryname,'${q}') and ${procurementHierClause(cfg)}&$top=200`,
      );
      for (const c of catRows) {
        const n = str(c['mserp_productnumber']);
        if (n) candidateNumbers.add(n);
      }
    } catch {
      /* assignments not readable — ignore this source */
    }
  }

  const byNumber = new Map<string, CatalogProduct>();
  const absorb = (rows: Row[]) => {
    for (const r of rows) {
      const p = mapProduct(r, co);
      const full = nameByNumber.get(p.productNumber);
      if (full) p.name = full; // prefer the full (untruncated) name
      if (!byNumber.has(p.productNumber)) byNumber.set(p.productNumber, p);
    }
  };

  // Released products for candidate numbers (chunked), plus a direct searchname match.
  if (candidateNumbers.size) {
    absorb(await fetchReleasedByNumbers(cfg, co, [...candidateNumbers]));
  }
  if (q) {
    absorb(
      await odataGet(
        cfg,
        `${cfg.entitySets.releasedProducts}?$select=${PRODUCT_SELECT}` +
          `&$filter=${P.company} eq '${escapeODataString(co)}' and (contains(${P.searchName},'${q}') or contains(${P.productNumber},'${q}') or contains(${P.itemNumber},'${q}'))` +
          `&$orderby=${P.searchName} asc&$top=${limit}`,
      ),
    );
  } else {
    absorb(
      await odataGet(
        cfg,
        `${cfg.entitySets.releasedProducts}?$select=${PRODUCT_SELECT}` +
          `&$filter=${P.company} eq '${escapeODataString(co)}'&$orderby=${P.searchName} asc&$top=${limit}`,
      ),
    );
  }

  // Keep only procurement-requestable products (drops non-procurement items,
  // stamps the category). Degrades gracefully if the entity is unreadable.
  await applyProcurementFilter(cfg, byNumber);

  const finalProducts = [...byNumber.values()].slice(0, limit);

  // Attach product images (base64 attachments) — best-effort; placeholder used otherwise.
  const images = await fetchProductImages(cfg, finalProducts.map((p) => p.itemNumber)).catch(
    () => new Map<string, string>(),
  );
  for (const p of finalProducts) {
    const url = images.get(p.itemNumber);
    if (url) p.imageUrl = url;
  }

  return { query, company: co, products: finalProducts };
}

/** Filter a product map to procurement-assigned products and stamp category names. */
async function applyProcurementFilter(
  cfg: DataverseConfig,
  byNumber: Map<string, CatalogProduct>,
): Promise<void> {
  if (!byNumber.size || !cfg.entitySets.categoryAssignments) return;
  const nums = [...byNumber.keys()];
  const catByNum = new Map<string, string>();

  try {
    const CHUNK = 20;
    for (let i = 0; i < nums.length; i += CHUNK) {
      const chunk = nums.slice(i, i + CHUNK);
      const clause = chunk.map((n) => `mserp_productnumber eq '${escapeODataString(n)}'`).join(' or ');
      const rows = await odataGet(
        cfg,
        `${cfg.entitySets.categoryAssignments}?$select=mserp_productnumber,mserp_productcategoryname` +
          `&$filter=(${clause}) and ${procurementHierClause(cfg)}`,
      );
      for (const a of rows) {
        const n = str(a['mserp_productnumber']);
        if (n && !catByNum.has(n)) catByNum.set(n, str(a['mserp_productcategoryname']));
      }
    }
  } catch (err) {
    // Assignment entity unreadable — don't filter (show unfiltered catalog).
    console.error(
      'Procurement category filter unavailable — showing unfiltered catalog:',
      err instanceof Error ? err.message : err,
    );
    return;
  }

  // Query succeeded: keep only products with a procurement assignment (attach the
  // category); drop the rest, which aren't requestable via a purchase requisition.
  for (const [n, p] of [...byNumber]) {
    const cat = catByNum.get(n);
    if (cat) p.categoryName = cat;
    else byNumber.delete(n);
  }
}

// ── Create requisition (header + lines) ──────────────────────────────────────
export async function createRequisitionInDataverse(
  input: CreateRequisitionInput,
): Promise<CreateRequisitionResult> {
  const cfg = dataverseConfig!;
  if (!input.lines?.length) throw new Error('Add at least one line before submitting.');

  const company = (input.company || cfg.company).trim();
  const preparer = (input.requesterPersonnelNumber || cfg.defaultPreparer).trim();

  // F&O rejects the requisition if the preparer is not a current worker.
  const workerRows = await odataGet(
    cfg,
    `${cfg.entitySets.workers}?$select=${W.personnelNumber}&$filter=${W.personnelNumber} eq '${escapeODataString(preparer)}'&$top=1`,
  ).catch(() => [] as Row[]);
  if (!workerRows.length) {
    throw new Error(
      `Preparer "${preparer}" is not a current F&O worker. Provide a valid requester personnel number.`,
    );
  }

  // 1) Header — requisition number is assigned by F&O and read back.
  const header = await odataPost(cfg, cfg.entitySets.requisitions, {
    mserp_requisitionname: input.name,
    mserp_requisitionpurpose: PURPOSE_CODE[input.purpose] ?? PURPOSE_CODE.Consumption,
    mserp_defaultbusinessjustificationdetails: input.businessJustification,
    mserp_defaultrequesteddate: input.requestedDate,
    mserp_preparerpersonnelnumber: preparer,
    mserp_requisitionstatus: STATUS_DRAFT,
  });
  const requisitionNumber = str(header[H.number]);
  if (!requisitionNumber) {
    throw new Error('The requisition header was created but no requisition number was returned.');
  }

  // 2) Lines — buyinglegalentityid is the required company field on the line.
  for (let i = 0; i < input.lines.length; i++) {
    const line = input.lines[i];
    await odataPost(cfg, cfg.entitySets.lines, {
      mserp_requisitionnumber: requisitionNumber,
      mserp_requisitionlinenumber: i + 1,
      mserp_buyinglegalentityid: company,
      mserp_itemnumber: line.itemNumber || undefined,
      mserp_linedescription: line.description,
      mserp_procurementproductcategoryname: line.categoryName || undefined,
      mserp_requestedpurchasequantity: line.quantity,
      mserp_purchaseprice: line.indicativePrice,
      mserp_purchaseunitsymbol: line.unit || undefined,
      mserp_requesteddate: input.requestedDate,
      mserp_requisitionerpersonnelnumber: preparer,
    });
  }

  return { requisitionNumber };
}

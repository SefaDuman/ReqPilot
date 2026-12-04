// ─────────────────────────────────────────────────────────────────────────────
// Sample data layer — in-memory purchase requisitions for the demo.
// Replace these functions with a Dataverse / D365 F&O OData client later; the
// MCP server only depends on the exported query functions below.
// ─────────────────────────────────────────────────────────────────────────────

import type {
  CatalogProduct,
  CreateRequisitionInput,
  CreateRequisitionResult,
  ProductSearchResult,
  PendingApproval,
  PendingApprovalsInput,
  PendingApprovalsResult,
  PurchaseOrderDetail,
  PurchaseOrdersInput,
  PurchaseOrdersResult,
  SpendInsightsInput,
  SpendInsightsResult,
  Requisition,
  RequisitionStatus,
  SearchFilters,
  SearchResult,
} from './types.js';
import { isDataverseConfigured } from './config.js';
import {
  createRequisitionInDataverse,
  getPendingApprovalsFromDataverse,
  getPurchaseOrdersFromDataverse,
  getRequisitionFromDataverse,
  getSpendInsightsFromDataverse,
  resolveFnoUserByObjectId,
  searchProductsFromDataverse,
  searchRequisitionsFromDataverse,
} from './dataverse.js';
import type { SignedInUser } from './auth.js';

function lineTotal(quantity: number, unitPrice: number): number {
  return Math.round(quantity * unitPrice * 100) / 100;
}

const SAMPLE: Requisition[] = [
  {
    requisitionNumber: 'PR-000123',
    name: 'Engineering laptops — Q3 refresh',
    requesterName: 'Jodi Christiansen',
    company: 'USMF',
    purpose: 'Consumption',
    status: 'InReview',
    requestedDate: '2026-09-22',
    createdOn: '2026-09-10T09:12:00Z',
    currency: 'USD',
    businessJustification:
      'Replacing end-of-life developer laptops to keep the platform team productive ahead of the Q4 release.',
    total: 0,
    lines: [
      {
        lineNumber: 1,
        description: 'Surface Laptop 6 (16GB/512GB)',
        category: 'IT Hardware',
        itemNumber: 'HW-SL6-16',
        vendorAccountNumber: 'US-104',
        requestedDate: '2026-09-22',
        deliveryAddress: 'HQ — 5th floor IT',
        quantity: 6,
        unit: 'ea',
        unitPrice: 1899,
        lineAmount: lineTotal(6, 1899),
      },
      {
        lineNumber: 2,
        description: 'USB-C docking station',
        category: 'IT Hardware',
        itemNumber: 'HW-DOCK-USBC',
        vendorAccountNumber: 'US-104',
        requestedDate: '2026-09-22',
        deliveryAddress: 'HQ — 5th floor IT',
        quantity: 6,
        unit: 'ea',
        unitPrice: 249,
        lineAmount: lineTotal(6, 249),
      },
    ],
    approvals: [
      {
        order: 1,
        approverName: 'Alicia Thornber',
        role: 'Team manager',
        state: 'Approved',
        decidedOn: '2026-09-11T14:03:00Z',
        comment: 'Approved — within team budget.',
      },
      {
        order: 2,
        approverName: 'Omar Barnett',
        role: 'Finance',
        state: 'Pending',
      },
    ],
    purchaseOrders: [],
  },
  {
    requisitionNumber: 'PR-000119',
    name: 'Marketing event booth — Ignite',
    requesterName: 'Priya Nair',
    company: 'USMF',
    purpose: 'Consumption',
    status: 'Approved',
    requestedDate: '2026-09-05',
    createdOn: '2026-08-28T11:40:00Z',
    currency: 'USD',
    businessJustification: 'Booth and collateral for the Ignite conference presence.',
    total: 0,
    lines: [
      {
        lineNumber: 1,
        description: 'Modular booth rental (10x20)',
        category: 'Marketing Services',
        quantity: 1,
        unit: 'ea',
        unitPrice: 12500,
        lineAmount: lineTotal(1, 12500),
      },
      {
        lineNumber: 2,
        description: 'Printed collateral kits',
        category: 'Marketing Services',
        quantity: 500,
        unit: 'ea',
        unitPrice: 6.5,
        lineAmount: lineTotal(500, 6.5),
      },
    ],
    approvals: [
      {
        order: 1,
        approverName: 'David Cho',
        role: 'Marketing lead',
        state: 'Approved',
        decidedOn: '2026-08-29T08:15:00Z',
      },
      {
        order: 2,
        approverName: 'Omar Barnett',
        role: 'Finance',
        state: 'Approved',
        decidedOn: '2026-08-30T16:22:00Z',
        comment: 'Approved against the FY26 events budget.',
      },
    ],
    purchaseOrders: [
      {
        purchaseOrderNumber: 'PO-004501',
        vendorName: 'ExpoWorks LLC',
        status: 'PartiallyReceived',
        total: 12500,
      },
      {
        purchaseOrderNumber: 'PO-004502',
        vendorName: 'PrintHouse Co',
        status: 'Received',
        total: 3250,
      },
    ],
  },
  {
    requisitionNumber: 'PR-000131',
    name: 'Lab safety equipment',
    requesterName: 'Marcus Reed',
    company: 'USMF',
    purpose: 'Replenishment',
    status: 'Rejected',
    requestedDate: '2026-09-18',
    createdOn: '2026-09-09T13:05:00Z',
    currency: 'USD',
    businessJustification: 'Restock of PPE for the materials lab.',
    total: 0,
    lines: [
      {
        lineNumber: 1,
        description: 'Safety goggles (case of 24)',
        category: 'Safety Supplies',
        quantity: 4,
        unit: 'case',
        unitPrice: 180,
        lineAmount: lineTotal(4, 180),
      },
    ],
    approvals: [
      {
        order: 1,
        approverName: 'Nina Alvarez',
        role: 'Facilities',
        state: 'Rejected',
        decidedOn: '2026-09-10T10:00:00Z',
        comment: 'Use the existing blanket order with SafeGear instead of a new requisition.',
      },
    ],
    purchaseOrders: [],
  },
  {
    requisitionNumber: 'PR-000140',
    name: 'Cloud infra — annual reserved capacity',
    requesterName: 'Jodi Christiansen',
    company: 'USMF',
    purpose: 'Consumption',
    status: 'BudgetReserved',
    requestedDate: '2026-10-01',
    createdOn: '2026-09-14T08:30:00Z',
    currency: 'USD',
    businessJustification: 'Reserved compute to lower hosting cost for the next fiscal year.',
    total: 0,
    lines: [
      {
        lineNumber: 1,
        description: 'Reserved compute (1-year commit)',
        category: 'Cloud Services',
        quantity: 1,
        unit: 'ea',
        unitPrice: 48000,
        lineAmount: lineTotal(1, 48000),
      },
    ],
    approvals: [
      {
        order: 1,
        approverName: 'Alicia Thornber',
        role: 'Team manager',
        state: 'Approved',
        decidedOn: '2026-09-15T09:00:00Z',
      },
      {
        order: 2,
        approverName: 'Omar Barnett',
        role: 'Finance',
        state: 'Pending',
      },
    ],
    purchaseOrders: [],
  },
  {
    requisitionNumber: 'PR-000108',
    name: 'Office plants and supplies',
    requesterName: 'Priya Nair',
    company: 'USMF',
    purpose: 'Replenishment',
    status: 'Draft',
    requestedDate: '2026-09-30',
    createdOn: '2026-09-13T15:45:00Z',
    currency: 'USD',
    total: 0,
    lines: [
      {
        lineNumber: 1,
        description: 'Assorted office plants',
        category: 'Facilities',
        quantity: 12,
        unit: 'ea',
        unitPrice: 22,
        lineAmount: lineTotal(12, 22),
      },
    ],
    approvals: [],
    purchaseOrders: [],
  },
];

// Compute header totals from lines so the numbers always agree.
for (const req of SAMPLE) {
  req.total = Math.round(req.lines.reduce((sum, l) => sum + l.lineAmount, 0) * 100) / 100;
}

function buildSummary(items: Requisition[]): SearchResult['summary'] {
  return {
    total: items.length,
    inReview: items.filter((r) => r.status === 'InReview').length,
    approved: items.filter((r) => r.status === 'Approved').length,
    rejected: items.filter((r) => r.status === 'Rejected').length,
    totalValue: Math.round(items.reduce((sum, r) => sum + r.total, 0) * 100) / 100,
    currency: items[0]?.currency ?? 'USD',
  };
}

/** Search / filter requisitions. Returns matching items plus a summary. */
function searchSample(filters: SearchFilters = {}): SearchResult {
  let items = [...SAMPLE];

  if (filters.status?.length) {
    const wanted = new Set<RequisitionStatus>(filters.status);
    items = items.filter((r) => wanted.has(r.status));
  }

  if (filters.requester?.trim()) {
    const term = filters.requester.trim().toLowerCase();
    items = items.filter((r) => r.requesterName.toLowerCase().includes(term));
  }

  if (filters.query?.trim()) {
    const term = filters.query.trim().toLowerCase();
    items = items.filter(
      (r) =>
        r.name.toLowerCase().includes(term) ||
        r.requisitionNumber.toLowerCase().includes(term) ||
        r.requesterName.toLowerCase().includes(term) ||
        r.lines.some((l) => l.description.toLowerCase().includes(term)),
    );
  }

  // Newest first.
  items.sort((a, b) => b.createdOn.localeCompare(a.createdOn));

  const limited = items.slice(0, filters.limit ?? 20);
  return { items: limited, summary: buildSummary(items) };
}

/** Resolve a single requisition by exact number, then by a fuzzy query. */
function getSample(numberOrQuery: string): Requisition | undefined {
  const term = numberOrQuery.trim().toLowerCase();
  if (!term) return undefined;

  const exact = SAMPLE.find((r) => r.requisitionNumber.toLowerCase() === term);
  if (exact) return exact;

  const normalized = term.replace(/[\s-]/g, '');
  const byLoose = SAMPLE.find(
    (r) => r.requisitionNumber.toLowerCase().replace(/[\s-]/g, '') === normalized,
  );
  if (byLoose) return byLoose;

  return SAMPLE.find(
    (r) =>
      r.name.toLowerCase().includes(term) ||
      r.requisitionNumber.toLowerCase().includes(term),
  );
}

// ── Public API ───────────────────────────────────────────────────────────────
// Uses Dataverse when configured; otherwise (or on a Dataverse error) falls
// back to the in-memory sample data so the demo always works.

/** Search / filter requisitions. Returns matching items plus a summary. */
export async function searchRequisitions(filters: SearchFilters = {}): Promise<SearchResult> {
  if (isDataverseConfigured) {
    try {
      return await searchRequisitionsFromDataverse(filters);
    } catch (err) {
      console.error('Dataverse searchRequisitions failed, using sample data:', err);
      // Never show sample data in place of a user's own requisitions.
      if (filters.createdBy) return { items: [], summary: buildSummary([]) };
    }
  }
  return searchSample(filters);
}

/** Resolve a single requisition by exact number, then by a fuzzy query. */
export async function getRequisition(
  numberOrQuery: string,
): Promise<Requisition | undefined> {
  if (isDataverseConfigured) {
    try {
      return await getRequisitionFromDataverse(numberOrQuery);
    } catch (err) {
      console.error('Dataverse getRequisition failed, using sample data:', err);
    }
  }
  return getSample(numberOrQuery);
}

// ── Spend insights ───────────────────────────────────────────────────────────

function summarizeSpendError(err: unknown): string {
  const m = err instanceof Error ? err.message : String(err);
  if (/is missing prvRead|PrivilegeDenied|\(403\)/.test(m)) {
    return 'Spend insights are unavailable — the connected app user is missing read access to the requisition data. Check its Dataverse security role.';
  }
  return 'Spend insights are temporarily unavailable due to a data source error. Please try again.';
}

function emptySpend(input: SpendInsightsInput, error?: string): SpendInsightsResult {
  return {
    groupBy: input.groupBy ?? 'category',
    scope: input.createdBy ? 'mine' : 'all',
    currency: 'USD',
    from: input.from,
    to: input.to,
    statuses: input.status ?? ['InReview', 'Approved', 'Closed', 'BudgetReserved'],
    total: 0,
    requisitionCount: 0,
    lineCount: 0,
    average: 0,
    groups: [],
    trend: [],
    topRequisitions: [],
    excludedOtherCurrency: 0,
    truncated: false,
    error,
  };
}

function getSpendInsightsSample(input: SpendInsightsInput): SpendInsightsResult {
  const result = emptySpend(input);
  const wanted = new Set(result.statuses);
  const lines = SAMPLE.filter((r) => wanted.has(r.status)).flatMap((r) =>
    r.lines.map((l) => ({ r, l, month: r.requestedDate.slice(0, 7) })),
  ).filter(({ r }) => (!input.from || r.requestedDate >= input.from) && (!input.to || r.requestedDate <= input.to));

  const key = ({ r, l, month }: (typeof lines)[number]) =>
    result.groupBy === 'vendor' ? l.vendorAccountNumber || 'No vendor'
      : result.groupBy === 'month' ? month
      : result.groupBy === 'status' ? r.status
      : l.category || 'Uncategorized';

  const total = Math.round(lines.reduce((s, x) => s + x.l.lineAmount, 0) * 100) / 100;
  const buckets = new Map<string, { amount: number; reqs: Set<string>; lines: number }>();
  const trend = new Map<string, number>();
  const byReq = new Map<string, { name: string; amount: number }>();
  for (const x of lines) {
    const b = buckets.get(key(x)) ?? { amount: 0, reqs: new Set<string>(), lines: 0 };
    b.amount += x.l.lineAmount; b.reqs.add(x.r.requisitionNumber); b.lines += 1;
    buckets.set(key(x), b);
    trend.set(x.month, (trend.get(x.month) ?? 0) + x.l.lineAmount);
    const q = byReq.get(x.r.requisitionNumber) ?? { name: x.r.name, amount: 0 };
    q.amount += x.l.lineAmount;
    byReq.set(x.r.requisitionNumber, q);
  }
  const round = (n: number) => Math.round(n * 100) / 100;
  result.total = total;
  result.lineCount = lines.length;
  result.requisitionCount = byReq.size;
  result.average = byReq.size ? round(total / byReq.size) : 0;
  result.groups = [...buckets.entries()]
    .map(([k, b]) => ({ key: k, label: k, amount: round(b.amount), share: total ? b.amount / total : 0, requisitions: b.reqs.size, lines: b.lines }))
    .sort((a, b) => (result.groupBy === 'month' ? a.key.localeCompare(b.key) : b.amount - a.amount));
  result.trend = [...trend.entries()].sort(([a], [b]) => a.localeCompare(b)).map(([month, amount]) => ({ month, amount: round(amount) }));
  result.topRequisitions = [...byReq.entries()]
    .sort((a, b) => b[1].amount - a[1].amount).slice(0, 5)
    .map(([n, q]) => ({ requisitionNumber: n, name: q.name, amount: round(q.amount) }));
  return result;
}

/** Spend by category / vendor / month / status (Dataverse when configured, else sample). */
export async function getSpendInsights(input: SpendInsightsInput): Promise<SpendInsightsResult> {
  if (isDataverseConfigured) {
    try {
      return await getSpendInsightsFromDataverse(input);
    } catch (err) {
      console.error('Dataverse getSpendInsights failed:', err);
      return emptySpend(input, summarizeSpendError(err));
    }
  }
  return getSpendInsightsSample(input);
}

// ── Signed-in user ───────────────────────────────────────────────────────────

export interface CurrentUser {
  userId: string;
  userName: string;
}

/** Map the signed-in Entra user to their F&O user (undefined when the account isn't linked). */
export async function resolveCurrentUser(user: SignedInUser): Promise<CurrentUser | undefined> {
  if (isDataverseConfigured) {
    return resolveFnoUserByObjectId(user.oid);
  }
  const name = user.name || user.upn || 'me';
  return { userId: user.upn?.split('@')[0] || name, userName: name };
}

// ── Pending approvals ("waiting on me") ──────────────────────────────────────

function summarizeApprovalsError(err: unknown): string {
  const m = err instanceof Error ? err.message : String(err);
  if (/is missing prvRead|PrivilegeDenied|\(403\)/.test(m)) {
    return 'Pending approvals are unavailable — the connected app user is missing read access to the purchase requisition approval data. Check its Dataverse security role.';
  }
  return 'Pending approvals are temporarily unavailable due to a data source error. Please try again.';
}

function getPendingApprovalsSample(input: PendingApprovalsInput): PendingApprovalsResult {
  const term = input.approver.trim().toLowerCase();
  const items: PendingApproval[] = [];
  for (const r of SAMPLE) {
    const step = r.approvals.find((a) => a.state === 'Pending' && a.approverName.toLowerCase().includes(term));
    if (!step) continue;
    items.push({
      requisitionNumber: r.requisitionNumber,
      name: r.name,
      requesterName: r.requesterName,
      company: r.company,
      currency: r.currency,
      total: r.total,
      lineCount: r.lines.length,
      topLine: r.lines[0]?.description,
      submittedOn: r.createdOn,
      overdue: false,
    });
  }
  return {
    query: input.approver,
    approverName: items.length ? input.approver : undefined,
    items,
    summary: {
      count: items.length,
      overdue: 0,
      totalValue: Math.round(items.reduce((sum, i) => sum + i.total, 0) * 100) / 100,
      currency: items[0]?.currency ?? 'USD',
    },
  };
}

/** Requisitions waiting on a given approver (Dataverse when configured, else sample). */
export async function getPendingApprovals(input: PendingApprovalsInput): Promise<PendingApprovalsResult> {
  if (isDataverseConfigured) {
    try {
      return await getPendingApprovalsFromDataverse(input);
    } catch (err) {
      console.error('Dataverse getPendingApprovals failed:', err);
      return {
        query: input.approver,
        items: [],
        summary: { count: 0, overdue: 0, totalValue: 0, currency: 'USD' },
        error: summarizeApprovalsError(err),
      };
    }
  }
  return getPendingApprovalsSample(input);
}

// ── Purchase orders ──────────────────────────────────────────────────────────

function summarizePoError(err: unknown): string {
  const m = err instanceof Error ? err.message : String(err);
  if (/is missing prvRead|PrivilegeDenied|\(403\)/.test(m)) {
    return 'Purchase orders are unavailable — the connected app user is missing read access to the purchase order lines data. Check its Dataverse security role.';
  }
  return 'Purchase orders are temporarily unavailable due to a data source error. Please try again.';
}

function summarizePos(pos: PurchaseOrderDetail[]): PurchaseOrdersResult['summary'] {
  const live = pos.filter((p) => p.status !== 'Canceled');
  return {
    count: pos.length,
    total: Math.round(live.reduce((sum, p) => sum + p.total, 0) * 100) / 100,
    currency: pos[0]?.currency ?? 'USD',
    open: live.filter((p) => p.status === 'Ordered' || p.status === 'PartiallyReceived').length,
    received: live.filter((p) => p.status === 'Received').length,
    invoiced: live.filter((p) => p.status === 'Invoiced').length,
  };
}

/** Sample POs: one synthetic line per connected PO so the widget has something to show. */
function getPurchaseOrdersSample(input: PurchaseOrdersInput): PurchaseOrdersResult {
  const term = (input.requisition || input.purchaseOrder || '').trim().toLowerCase();
  const requisition = input.requisition ? getSample(input.requisition) : undefined;
  const sources = input.purchaseOrder
    ? SAMPLE.filter((r) => r.purchaseOrders.some((p) => p.purchaseOrderNumber.toLowerCase() === term))
    : requisition
      ? [requisition]
      : [];

  const purchaseOrders: PurchaseOrderDetail[] = sources.flatMap((r) =>
    r.purchaseOrders
      .filter((p) => !input.purchaseOrder || p.purchaseOrderNumber.toLowerCase() === term)
      .map((p) => {
        const quantity = 1;
        const received = p.status === 'Received' || p.status === 'Invoiced' ? quantity : p.status === 'PartiallyReceived' ? 0.5 : 0;
        const invoiced = p.status === 'Invoiced' ? quantity : 0;
        return {
          purchaseOrderNumber: p.purchaseOrderNumber,
          vendorAccount: '',
          vendorName: p.vendorName,
          company: r.company,
          currency: r.currency,
          status: p.status,
          total: p.total,
          quantity,
          received,
          invoiced,
          lines: [
            {
              lineNumber: 1,
              description: r.lines[0]?.description ?? r.name,
              quantity,
              received,
              invoiced,
              unitPrice: p.total,
              lineAmount: p.total,
              status: p.status,
            },
          ],
        };
      }),
  );

  return {
    query: input.requisition || input.purchaseOrder || '',
    requisitionNumber: requisition?.requisitionNumber,
    requisitionName: requisition?.name,
    purchaseOrders,
    summary: summarizePos(purchaseOrders),
  };
}

/** Purchase orders by requisition number or PO number (Dataverse when configured, else sample). */
export async function getPurchaseOrders(input: PurchaseOrdersInput): Promise<PurchaseOrdersResult> {
  if (isDataverseConfigured) {
    // Surface data errors instead of showing sample POs next to live requisitions.
    try {
      return await getPurchaseOrdersFromDataverse(input);
    } catch (err) {
      console.error('Dataverse getPurchaseOrders failed:', err);
      return {
        query: input.requisition || input.purchaseOrder || '',
        purchaseOrders: [],
        summary: { count: 0, total: 0, currency: 'USD', open: 0, received: 0, invoiced: 0 },
        error: summarizePoError(err),
      };
    }
  }
  return getPurchaseOrdersSample(input);
}

// ── Product catalog + create (sample fallback) ───────────────────────────────

const SAMPLE_PRODUCTS: CatalogProduct[] = [
  { productNumber: 'KB-1001', itemNumber: 'KB-1001', name: 'Wireless Keyboard, compact', unit: 'ea', indicativePrice: 39.95, company: 'USMF' },
  { productNumber: 'KB-1002', itemNumber: 'KB-1002', name: 'Ergonomic Split Keyboard', unit: 'ea', indicativePrice: 89.0, company: 'USMF' },
  { productNumber: 'KB-1003', itemNumber: 'KB-1003', name: 'Mechanical Keyboard, backlit', unit: 'ea', indicativePrice: 119.0, company: 'USMF' },
  { productNumber: 'MO-2001', itemNumber: 'MO-2001', name: 'Wireless Mouse', unit: 'ea', indicativePrice: 24.5, company: 'USMF' },
  { productNumber: 'MON-3001', itemNumber: 'MON-3001', name: '27" 4K Monitor', unit: 'ea', indicativePrice: 349.0, company: 'USMF' },
  { productNumber: 'DOCK-4001', itemNumber: 'DOCK-4001', name: 'USB-C Docking Station', unit: 'ea', indicativePrice: 199.0, company: 'USMF' },
];

function searchProductsSample(query: string, company = 'USMF'): ProductSearchResult {
  const term = query.trim().toLowerCase();
  const products = SAMPLE_PRODUCTS.filter(
    (p) =>
      !term ||
      p.name.toLowerCase().includes(term) ||
      p.productNumber.toLowerCase().includes(term) ||
      p.itemNumber.toLowerCase().includes(term),
  );
  return { query, company, products };
}

function summarizeCatalogError(err: unknown): string {
  const m = err instanceof Error ? err.message : String(err);
  if (/is missing prvRead|PrivilegeDenied|\(403\)/.test(m)) {
    return 'The product catalog is unavailable — the connected app user is missing read access to the released-products data. Check its Dataverse security role (Read on Released products V2).';
  }
  return 'The product catalog is temporarily unavailable due to a data source error. Please try again.';
}

/** Search the released-product catalog (Dataverse when configured, else sample). */
export async function searchProducts(
  query: string,
  company?: string,
  limit?: number,
): Promise<ProductSearchResult> {
  if (isDataverseConfigured) {
    // When live, surface catalog errors rather than silently showing sample
    // products — otherwise a dropped privilege looks like real (wrong) data.
    try {
      return await searchProductsFromDataverse(query, company, limit);
    } catch (err) {
      console.error('Dataverse searchProducts failed:', err);
      return { query, company: company || 'USMF', products: [], error: summarizeCatalogError(err) };
    }
  }
  return searchProductsSample(query, company);
}

/** Create a requisition (Dataverse when configured; sample returns a mock number). */
export async function createRequisition(
  input: CreateRequisitionInput,
): Promise<CreateRequisitionResult> {
  if (isDataverseConfigured) {
    return createRequisitionInDataverse(input);
  }
  // Sample mode: no persistence — return a deterministic-looking mock number.
  const mock = 'PR-SIM-' + String(Math.floor(1000 + Math.random() * 9000));
  return { requisitionNumber: mock };
}

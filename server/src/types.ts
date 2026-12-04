// ─────────────────────────────────────────────────────────────────────────────
// Domain types — simplified models for purchase requisitions.
// Shared by the sample data layer and the MCP server.
// ─────────────────────────────────────────────────────────────────────────────

export type RequisitionStatus =
  | 'Draft'
  | 'InReview'
  | 'Approved'
  | 'Rejected'
  | 'Cancelled'
  | 'Closed'
  | 'BudgetReserved';

export type ApprovalStepState = 'Pending' | 'Approved' | 'Rejected' | 'Skipped';

export interface RequisitionLine {
  lineNumber: number;
  description: string;
  category?: string;
  itemNumber?: string;
  vendorAccountNumber?: string;
  requestedDate?: string;
  deliveryAddress?: string;
  quantity: number;
  unit?: string;
  unitPrice: number;
  lineAmount: number;
}

export interface ApprovalStep {
  order: number;
  approverName: string;
  role: string;
  state: ApprovalStepState;
  decidedOn?: string;
  comment?: string;
}

export interface ConnectedPurchaseOrder {
  purchaseOrderNumber: string;
  vendorName: string;
  status: PurchaseOrderStatus;
  total: number;
}

export type PurchaseOrderStatus = 'Ordered' | 'PartiallyReceived' | 'Received' | 'Invoiced' | 'Canceled';

export interface PurchaseOrderLine {
  lineNumber: number;
  itemNumber?: string;
  description: string;
  quantity: number;
  received: number;
  invoiced: number;
  unit?: string;
  unitPrice: number;
  lineAmount: number;
  deliveryDate?: string;
  status: PurchaseOrderStatus;
}

export interface PurchaseOrderDetail {
  purchaseOrderNumber: string;
  vendorAccount: string;
  vendorName: string;
  company: string;
  currency: string;
  status: PurchaseOrderStatus;
  createdOn?: string;
  deliveryDate?: string;
  total: number;
  quantity: number;
  received: number;
  invoiced: number;
  lines: PurchaseOrderLine[];
}

export type SpendGroupBy = 'category' | 'vendor' | 'month' | 'status';

export interface SpendInsightsInput {
  groupBy?: SpendGroupBy;
  /** Requested-date range, YYYY-MM-DD (inclusive). */
  from?: string;
  to?: string;
  /** Statuses to include. Default: committed spend (everything except Draft, Rejected, Cancelled). */
  status?: RequisitionStatus[];
  /** F&O user id that created the requisitions ("my spend"). */
  createdBy?: string;
}

export interface SpendGroup {
  key: string;
  label: string;
  amount: number;
  share: number;
  requisitions: number;
  lines: number;
}

export interface SpendInsightsResult {
  groupBy: SpendGroupBy;
  scope: 'all' | 'mine';
  currency: string;
  from?: string;
  to?: string;
  statuses: RequisitionStatus[];
  total: number;
  requisitionCount: number;
  lineCount: number;
  average: number;
  groups: SpendGroup[];
  trend: { month: string; amount: number }[];
  topRequisitions: { requisitionNumber: string; name: string; amount: number }[];
  excludedOtherCurrency: number;
  truncated: boolean;
  error?: string;
}

export interface PendingApproval {
  requisitionNumber: string;
  name: string;
  requesterName: string;
  company: string;
  currency: string;
  total: number;
  lineCount: number;
  topLine?: string;
  submittedOn?: string;
  assignedOn?: string;
  dueOn?: string;
  overdue: boolean;
  comment?: string;
}

export interface PendingApprovalsInput {
  approver: string;
}

export interface PendingApprovalsResult {
  query: string;
  approverId?: string;
  approverName?: string;
  items: PendingApproval[];
  summary: { count: number; overdue: number; totalValue: number; currency: string };
  error?: string;
}

export interface PurchaseOrdersInput {
  requisition?: string;
  purchaseOrder?: string;
  company?: string;
}

export interface PurchaseOrdersResult {
  query: string;
  requisitionNumber?: string;
  requisitionName?: string;
  purchaseOrders: PurchaseOrderDetail[];
  summary: {
    count: number;
    total: number;
    currency: string;
    open: number;
    received: number;
    invoiced: number;
  };
  error?: string;
}

export interface Requisition {
  requisitionNumber: string;
  name: string;
  requesterName: string;
  /** Personnel number of the requester/preparer (live data only). */
  requesterPersonnelNumber?: string;
  company: string;
  purpose: string;
  status: RequisitionStatus;
  requestedDate: string;
  createdOn: string;
  currency: string;
  total: number;
  businessJustification?: string;
  lines: RequisitionLine[];
  approvals: ApprovalStep[];
  purchaseOrders: ConnectedPurchaseOrder[];
}

export interface RequisitionSummary {
  total: number;
  inReview: number;
  approved: number;
  rejected: number;
  totalValue: number;
  currency: string;
}

export interface SearchFilters {
  status?: RequisitionStatus[];
  requester?: string;
  /** F&O user id that created the requisition ("my requisitions"). */
  createdBy?: string;
  query?: string;
  limit?: number;
}

export interface SearchResult {
  items: Requisition[];
  summary: RequisitionSummary;
}

export interface CatalogProduct {
  productNumber: string;
  itemNumber: string;
  name: string;
  unit: string;
  indicativePrice: number;
  company: string;
  categoryName?: string;
  imageUrl?: string;
}

export interface ProductSearchResult {
  query: string;
  company: string;
  products: CatalogProduct[];
  error?: string;
}

export type RequisitionPurpose = 'Consumption' | 'Replenishment';

export interface CreateRequisitionLineInput {
  itemNumber?: string;
  description: string;
  categoryName?: string;
  quantity: number;
  unit?: string;
  indicativePrice?: number;
}

export interface CreateRequisitionInput {
  name: string;
  purpose: RequisitionPurpose;
  businessJustification?: string;
  requestedDate?: string;
  requesterPersonnelNumber?: string;
  company?: string;
  lines: CreateRequisitionLineInput[];
}

export interface CreateRequisitionResult {
  requisitionNumber: string;
}

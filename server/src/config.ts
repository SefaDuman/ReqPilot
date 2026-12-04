// ─────────────────────────────────────────────────────────────────────────────
// Runtime configuration. Reads Dataverse connection settings from the
// environment (see .env.example). When the required values are present the
// server talks to Dataverse; otherwise it falls back to in-memory sample data.
// ─────────────────────────────────────────────────────────────────────────────

import 'dotenv/config';

export interface DataverseConfig {
  /** Environment URL, e.g. https://yourorg.crm.dynamics.com (no trailing slash). */
  url: string;
  tenantId: string;
  clientId: string;
  clientSecret: string;
  apiVersion: string;
  /** EntitySet (plural) names of the virtual entities used for querying. */
  entitySets: {
    requisitions: string;
    lines: string;
    approvals: string;
    purchaseOrders: string;
    workers: string;
    releasedProducts: string;
    productMaster: string;
    categoryAssignments: string;
    productImages: string;
  };
  /** Procurement category hierarchy name (empty = match any name containing "Procurement"). */
  procurementHierarchy: string;
  /** Default legal entity (company) used to scope catalog reads and stamp lines. */
  company: string;
  /** Fallback preparer personnel number (must be a current F&O worker). */
  defaultPreparer: string;
  /** Column names on the (custom) approvals entity, joined by requisition number. */
  approvalFields: {
    requisitionNumber: string;
    order: string;
    approver: string;
    role: string;
    state: string;
    decidedOn: string;
    comment: string;
  };
}

function trimSlash(value: string): string {
  return value.replace(/\/+$/, '');
}

/** Resolved Dataverse config, or null when not configured (sample-data mode). */
export const dataverseConfig: DataverseConfig | null = (() => {
  const url = process.env.DATAVERSE_URL?.trim();
  const tenantId = process.env.DATAVERSE_TENANT_ID?.trim();
  const clientId = process.env.DATAVERSE_CLIENT_ID?.trim();
  const clientSecret = process.env.DATAVERSE_CLIENT_SECRET?.trim();

  if (!url || !tenantId || !clientId || !clientSecret) return null;

  return {
    url: trimSlash(url),
    tenantId,
    clientId,
    clientSecret,
    apiVersion: process.env.DATAVERSE_API_VERSION?.trim() || 'v9.2',
    entitySets: {
      requisitions: process.env.DATAVERSE_REQUISITIONS_ENTITYSET?.trim() || 'mserp_purchaserequisitionheaderv2entities',
      lines: process.env.DATAVERSE_LINES_ENTITYSET?.trim() || 'mserp_purchaserequisitionlinev2entities',
      approvals: process.env.DATAVERSE_APPROVALS_ENTITYSET?.trim() || '',
      purchaseOrders: process.env.DATAVERSE_PURCHASEORDERS_ENTITYSET?.trim() || '',
      workers: process.env.DATAVERSE_WORKERS_ENTITYSET?.trim() || 'mserp_hcmworkerentities',
      releasedProducts: process.env.DATAVERSE_PRODUCTS_ENTITYSET?.trim() || 'mserp_ecoresreleasedproductv2entities',
      productMaster: process.env.DATAVERSE_PRODUCT_MASTER_ENTITYSET?.trim() || 'mserp_ecoresproductv2entities',
      categoryAssignments: process.env.DATAVERSE_CATEGORY_ASSIGNMENTS_ENTITYSET?.trim() || 'mserp_ecoresproductcategoryassignmententities',
      productImages: process.env.DATAVERSE_PRODUCT_IMAGES_ENTITYSET?.trim() || 'mserp_ecoresreleasedproductdocumentattachmententities',
    },
    procurementHierarchy: process.env.DATAVERSE_PROCUREMENT_HIERARCHY?.trim() || '',
    company: process.env.DATAVERSE_COMPANY?.trim() || 'USMF',
    defaultPreparer: process.env.DATAVERSE_DEFAULT_PREPARER?.trim() || '000001',
    approvalFields: {
      requisitionNumber: process.env.DATAVERSE_APPROVAL_FIELD_REQNUMBER?.trim() || 'cr_requisitionnumber',
      order: process.env.DATAVERSE_APPROVAL_FIELD_ORDER?.trim() || 'cr_order',
      approver: process.env.DATAVERSE_APPROVAL_FIELD_APPROVER?.trim() || 'cr_approvername',
      role: process.env.DATAVERSE_APPROVAL_FIELD_ROLE?.trim() || 'cr_role',
      state: process.env.DATAVERSE_APPROVAL_FIELD_STATE?.trim() || 'cr_state',
      decidedOn: process.env.DATAVERSE_APPROVAL_FIELD_DECIDEDON?.trim() || 'cr_decidedon',
      comment: process.env.DATAVERSE_APPROVAL_FIELD_COMMENT?.trim() || 'cr_comment',
    },
  };
})();

export const isDataverseConfigured = dataverseConfig !== null;

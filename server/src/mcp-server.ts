// ─────────────────────────────────────────────────────────────────────────────
// MCP server — tools + widget resources for purchase requisition status.
// Uses the high-level McpServer API (registerTool / registerResource) and the
// OpenAI Apps SDK widget contract that Microsoft 365 Copilot supports:
//   - a tool references a UI template via _meta["openai/outputTemplate"]
//   - the tool returns structuredContent, which the widget reads from
//     window.openai.toolOutput
//   - the template is served as a text/html+skybridge resource (ui://…)
// ─────────────────────────────────────────────────────────────────────────────

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { ListResourceTemplatesRequestSchema } from '@modelcontextprotocol/sdk/types.js';
import { z } from 'zod';
import { authEnabled, userFromAuthInfo } from './auth.js';
import {
  createRequisition,
  getPendingApprovals,
  getPurchaseOrders,
  getRequisition,
  getSpendInsights,
  resolveCurrentUser,
  searchProducts,
  searchRequisitions,
} from './data.js';
import type { RequisitionStatus } from './types.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ASSETS_DIR = path.resolve(__dirname, '..', 'assets');

const WIDGET_MIME = 'text/html+skybridge';

interface WidgetDef {
  id: string;
  title: string;
  templateUri: string;
  invoking: string;
  invoked: string;
}

const WIDGETS = {
  requisitionList: {
    id: 'requisition-list',
    title: 'Purchase Requisitions',
    templateUri: 'ui://widget/requisition-list.html',
    invoking: 'Loading requisitions…',
    invoked: 'Requisitions ready',
  },
  requisitionStatus: {
    id: 'requisition-status',
    title: 'Requisition Status',
    templateUri: 'ui://widget/requisition-status.html',
    invoking: 'Opening requisition…',
    invoked: 'Requisition loaded',
  },
  productCatalog: {
    id: 'product-catalog',
    title: 'Create Requisition',
    templateUri: 'ui://widget/product-catalog.html',
    invoking: 'Loading product catalog…',
    invoked: 'Catalog ready',
  },
  purchaseOrders: {
    id: 'purchase-orders',
    title: 'Purchase Orders',
    templateUri: 'ui://widget/purchase-orders.html',
    invoking: 'Loading purchase orders…',
    invoked: 'Purchase orders ready',
  },
  pendingApprovals: {
    id: 'pending-approvals',
    title: 'Waiting for Approval',
    templateUri: 'ui://widget/pending-approvals.html',
    invoking: 'Checking pending approvals…',
    invoked: 'Pending approvals ready',
  },
  spendInsights: {
    id: 'spend-insights',
    title: 'Spend Insights',
    templateUri: 'ui://widget/spend-insights.html',
    invoking: 'Analyzing spend…',
    invoked: 'Spend insights ready',
  },
} satisfies Record<string, WidgetDef>;

const ALL_WIDGETS = Object.values(WIDGETS);

function descriptorMeta(widget: WidgetDef) {
  return {
    'openai/outputTemplate': widget.templateUri,
    'openai/toolInvocation/invoking': widget.invoking,
    'openai/toolInvocation/invoked': widget.invoked,
    'openai/widgetAccessible': true,
  } as const;
}

function invocationMeta(widget: WidgetDef) {
  return {
    'openai/toolInvocation/invoking': widget.invoking,
    'openai/toolInvocation/invoked': widget.invoked,
  } as const;
}

function loadWidgetHtml(widgetId: string): string {
  const htmlPath = path.join(ASSETS_DIR, `${widgetId}.html`);
  try {
    return fs.readFileSync(htmlPath, 'utf-8');
  } catch {
    return `<!doctype html><html><head><meta charset="utf-8"/><title>${widgetId}</title></head>
<body style="font-family:sans-serif;padding:24px;">
  <h2>Widget: ${widgetId}</h2>
  <p>Widget HTML not found in assets/. Expected <code>${widgetId}.html</code>.</p>
  <pre id="data"></pre>
  <script>
    const set = () => { try { document.getElementById('data').textContent = JSON.stringify(window.openai?.toolOutput, null, 2); } catch (e) {} };
    window.addEventListener('openai:set_globals', set);
    set();
  </script>
</body></html>`;
  }
}

const STATUS_VALUES = [
  'Draft',
  'InReview',
  'Approved',
  'Rejected',
  'Cancelled',
  'Closed',
  'BudgetReserved',
] as const;

export function createMcpServer(): McpServer {
  const server = new McpServer({
    name: 'reqpilot-mcp',
    version: '1.0.0',
  });

  // ── Widget resources (HTML served as text/html+skybridge) ────────────────
  for (const widget of ALL_WIDGETS) {
    server.registerResource(
      widget.id,
      widget.templateUri,
      {
        title: widget.title,
        description: `${widget.title} widget`,
        mimeType: WIDGET_MIME,
      },
      async () => ({
        contents: [
          {
            uri: widget.templateUri,
            mimeType: WIDGET_MIME,
            text: loadWidgetHtml(widget.id),
            _meta: descriptorMeta(widget),
          },
        ],
      }),
    );
  }

  // Resource templates — required for host widget discovery.
  server.server.setRequestHandler(ListResourceTemplatesRequestSchema, async () => ({
    resourceTemplates: ALL_WIDGETS.map((w) => ({
      uriTemplate: w.templateUri,
      name: w.title,
      description: `${w.title} widget markup`,
      mimeType: WIDGET_MIME,
      _meta: descriptorMeta(w),
    })),
  }));

  // ── Tool: search_requisitions → list widget ──────────────────────────────
  server.registerTool(
    'search_requisitions',
    {
      title: 'Search Purchase Requisitions',
      description:
        'Search and list purchase requisitions, optionally filtered by status, requester, or a free-text query. ' +
        'Use for discovery queries such as "show requisitions in review", "list Priya\'s requisitions", ' +
        '"my requisitions" or "my drafts" (set mine=true; if the user is not signed in, ask for their name once and ' +
        'pass it as requester instead), or ' +
        '"find the laptop requisition". Returns a summary and a list widget. ' +
        'For requisitions waiting on someone\'s approval use get_pending_approvals. ' +
        'To open the full status of one specific requisition, use get_requisition_status instead.',
      inputSchema: {
        status: z
          .array(z.enum(STATUS_VALUES))
          .optional()
          .describe('Filter by one or more statuses (e.g. ["InReview"]).'),
        requester: z
          .string()
          .optional()
          .describe('Filter by requester name (partial match).'),
        query: z
          .string()
          .optional()
          .describe('Free-text search across number, name, requester, and line descriptions.'),
        mine: z
          .boolean()
          .optional()
          .describe('true for "my requisitions" / "my drafts": only requisitions created by the signed-in user.'),
        limit: z.number().int().min(1).max(50).optional().describe('Max items to return. Default 20.'),
      },
      annotations: { readOnlyHint: true, destructiveHint: false, openWorldHint: false },
      _meta: descriptorMeta(WIDGETS.requisitionList),
    },
    async (input, extra) => {
      let createdBy: string | undefined;
      let requester = input.requester;
      if (input.mine) {
        const signedIn = userFromAuthInfo(extra.authInfo);
        const me = signedIn ? await resolveCurrentUser(signedIn) : undefined;
        if (me) {
          createdBy = me.userId;
        } else if (!requester) {
          const text = authEnabled
            ? 'Your account is not linked to a Dynamics 365 user, so I cannot tell which requisitions are yours.'
            : 'I cannot tell who you are. Give me your name and I will filter by requester.';
          return {
            content: [{ type: 'text', text }],
            structuredContent: { items: [], summary: { total: 0, inReview: 0, approved: 0, rejected: 0, totalValue: 0, currency: 'USD' } },
            _meta: invocationMeta(WIDGETS.requisitionList),
          };
        }
      }
      const result = await searchRequisitions({
        status: input.status as RequisitionStatus[] | undefined,
        requester,
        createdBy,
        query: input.query,
        limit: input.limit,
      });

      const s = result.summary;
      const summaryText =
        `${result.items.length} requisition(s) shown — ` +
        `${s.inReview} in review, ${s.approved} approved, ${s.rejected} rejected. ` +
        `Total value: ${s.currency} ${s.totalValue.toLocaleString()}.`;

      return {
        content: [{ type: 'text', text: summaryText }],
        structuredContent: result as unknown as Record<string, unknown>,
        _meta: invocationMeta(WIDGETS.requisitionList),
      };
    },
  );

  // ── Tool: get_requisition_status → detail widget ─────────────────────────
  server.registerTool(
    'get_requisition_status',
    {
      title: 'Get Requisition Status',
      description:
        'Open the full status of a single purchase requisition: header, approval progress, line items, ' +
        'and connected purchase orders. Accepts a requisition number (e.g. "001722") or a descriptive ' +
        'query (e.g. "the office supplies requisition"). Returns a status detail widget.',
      inputSchema: {
        requisition: z
          .string()
          .describe('Requisition number (e.g. "001722") or a descriptive query.'),
      },
      annotations: { readOnlyHint: true, destructiveHint: false, openWorldHint: false },
      _meta: descriptorMeta(WIDGETS.requisitionStatus),
    },
    async (input) => {
      const requisition = await getRequisition(input.requisition);

      if (!requisition) {
        return {
          content: [
            {
              type: 'text',
              text: `No requisition found matching "${input.requisition}". Try an exact requisition number, e.g. 001722.`,
            },
          ],
          structuredContent: { requisition: null, query: input.requisition },
          _meta: invocationMeta(WIDGETS.requisitionStatus),
        };
      }

      const pending = requisition.approvals.find((a) => a.state === 'Pending');
      const statusText =
        `${requisition.requisitionNumber} — ${requisition.name}: status ${requisition.status}` +
        (pending ? `, awaiting ${pending.approverName} (${pending.role}).` : '.');

      return {
        content: [{ type: 'text', text: statusText }],
        structuredContent: { requisition },
        _meta: invocationMeta(WIDGETS.requisitionStatus),
      };
    },
  );

  // ── Tool: get_spend_insights → spend analysis widget ─────────────────────
  server.registerTool(
    'get_spend_insights',
    {
      title: 'Get Spend Insights',
      description:
        'Analyze purchase requisition spend (sum of requisition line amounts): by category, vendor, month or ' +
        'status, with a monthly trend and the largest requisitions. Use for "how much did we request in office ' +
        'supplies this quarter?", "top vendors this year", "spend by month" or "my spend". By default counts ' +
        'committed spend only (in review, approved, closed, budget reserved), not drafts, rejected or cancelled. ' +
        'Dates filter on the requested date. Convert relative periods ("this quarter", "last 6 months") to ' +
        'from/to dates (YYYY-MM-DD) using today\'s date. Returns a spend widget with charts.',
      inputSchema: {
        groupBy: z
          .enum(['category', 'vendor', 'month', 'status'])
          .optional()
          .describe('How to break the spend down. Default category.'),
        from: z.string().optional().describe('Start of the requested-date range, YYYY-MM-DD.'),
        to: z.string().optional().describe('End of the requested-date range, YYYY-MM-DD.'),
        status: z
          .array(z.enum(STATUS_VALUES))
          .optional()
          .describe('Statuses to include. Default: InReview, Approved, Closed, BudgetReserved.'),
        mine: z.boolean().optional().describe('true for "my spend": only requisitions created by the signed-in user.'),
      },
      annotations: { readOnlyHint: true, destructiveHint: false, openWorldHint: false },
      _meta: descriptorMeta(WIDGETS.spendInsights),
    },
    async (input, extra) => {
      let createdBy: string | undefined;
      if (input.mine) {
        const signedIn = userFromAuthInfo(extra.authInfo);
        const me = signedIn ? await resolveCurrentUser(signedIn) : undefined;
        if (!me) {
          const text = 'I cannot tell which requisitions are yours, because your account is not linked to a Dynamics 365 user.';
          return {
            content: [{ type: 'text', text }],
            structuredContent: { groupBy: input.groupBy ?? 'category', scope: 'mine', currency: 'USD', statuses: [], total: 0, requisitionCount: 0, lineCount: 0, average: 0, groups: [], trend: [], topRequisitions: [], excludedOtherCurrency: 0, truncated: false, error: text },
            _meta: invocationMeta(WIDGETS.spendInsights),
          };
        }
        createdBy = me.userId;
      }

      const result = await getSpendInsights({
        groupBy: input.groupBy,
        from: input.from,
        to: input.to,
        status: input.status as RequisitionStatus[] | undefined,
        createdBy,
      });

      const top = result.groups[0];
      const text = result.error
        ? result.error
        : result.lineCount
          ? `${result.currency} ${result.total.toLocaleString()} across ${result.requisitionCount} requisition(s)` +
            (top ? `; largest ${result.groupBy}: ${top.label} (${result.currency} ${top.amount.toLocaleString()}, ${Math.round(top.share * 100)}%).` : '.')
          : 'No spend found for that selection.';
      return {
        content: [{ type: 'text', text }],
        structuredContent: result as unknown as Record<string, unknown>,
        _meta: invocationMeta(WIDGETS.spendInsights),
      };
    },
  );

  // ── Tool: get_pending_approvals → "waiting on me" inbox widget ───────────
  server.registerTool(
    'get_pending_approvals',
    {
      title: 'Get Pending Approvals',
      description:
        'List purchase requisitions that are waiting for a specific approver\'s decision ("waiting on me"), ' +
        'oldest / most overdue first, with requester, amount, submit date and due date. Use for "what is ' +
        'waiting for my approval?", "my pending approvals" or "what is waiting for Admin?". ' +
        'The approver is the person\'s Dynamics 365 F&O user ID (e.g. "Admin") or name. When the user is ' +
        'signed in the server knows who they are: omit approver and it returns their own queue. Otherwise ' +
        'ask for their F&O user ID or name once and reuse it. Returns an inbox widget.',
      inputSchema: {
        approver: z
          .string()
          .optional()
          .describe(
            'F&O user ID (e.g. "Admin") or name of the approver. Omit it when the user is signed in and ' +
              'asks about themselves ("my pending approvals").',
          ),
      },
      annotations: { readOnlyHint: true, destructiveHint: false, openWorldHint: false },
      _meta: descriptorMeta(WIDGETS.pendingApprovals),
    },
    async (input, extra) => {
      const failure = (error: string) => ({
        content: [{ type: 'text' as const, text: error }],
        structuredContent: {
          query: input.approver ?? '',
          items: [],
          summary: { count: 0, overdue: 0, totalValue: 0, currency: 'USD' },
          error,
        },
        _meta: invocationMeta(WIDGETS.pendingApprovals),
      });

      let approver = input.approver?.trim();
      const signedIn = userFromAuthInfo(extra.authInfo);
      if (signedIn) {
        // Signed-in users can only see their own queue.
        const me = await resolveCurrentUser(signedIn);
        if (!me) {
          return failure(
            `Your account (${signedIn.upn ?? signedIn.oid}) is not linked to a Dynamics 365 user, so I can't find your approvals.`,
          );
        }
        const isMe = (v: string) => [me.userId, me.userName, signedIn.name, signedIn.upn].some((x) => x?.toLowerCase() === v.toLowerCase());
        if (approver && !isMe(approver)) {
          return failure('You can only see your own pending approvals. Ask again without naming another person.');
        }
        approver = me.userId;
      } else if (!approver) {
        return failure('Tell me your Dynamics 365 user ID or name so I can find what is waiting for you.');
      }

      const result = await getPendingApprovals({ approver: approver! });
      const s = result.summary;
      const who = result.approverName || result.approverId || approver;
      const text = result.error
        ? result.error
        : s.count
          ? `${s.count} requisition(s) waiting for ${who}` +
            (s.overdue ? ` — ${s.overdue} overdue` : '') +
            `. Total value: ${s.currency} ${s.totalValue.toLocaleString()}.`
          : `Nothing is waiting for ${who}.`;
      return {
        content: [{ type: 'text', text }],
        structuredContent: result as unknown as Record<string, unknown>,
        _meta: invocationMeta(WIDGETS.pendingApprovals),
      };
    },
  );

  // ── Tool: get_purchase_orders → purchase order widget ────────────────────
  server.registerTool(
    'get_purchase_orders',
    {
      title: 'Get Purchase Orders',
      description:
        'Show the purchase orders connected to a purchase requisition, or a single purchase order, ' +
        'with vendor, status (ordered / partially received / received / invoiced), received and invoiced ' +
        'progress, delivery dates and line items. Use for questions like "which POs came from requisition ' +
        '000535?", "has my order shipped?" or "show purchase order 00000975". Pass either requisition ' +
        '(number or name) or purchaseOrder (PO number). Returns a purchase order widget.',
      inputSchema: {
        requisition: z
          .string()
          .optional()
          .describe('Requisition number (e.g. "000535") or name; returns all POs created from it.'),
        purchaseOrder: z
          .string()
          .optional()
          .describe('Purchase order number (e.g. "00000975"). Used when no requisition is given.'),
        company: z.string().optional().describe('Legal entity / company code. Defaults to the requisition\'s company.'),
      },
      annotations: { readOnlyHint: true, destructiveHint: false, openWorldHint: false },
      _meta: descriptorMeta(WIDGETS.purchaseOrders),
    },
    async (input) => {
      if (!input.requisition?.trim() && !input.purchaseOrder?.trim()) {
        return {
          content: [{ type: 'text', text: 'Provide a requisition number or a purchase order number.' }],
          structuredContent: { query: '', purchaseOrders: [], error: 'Provide a requisition number or a purchase order number.' },
          _meta: invocationMeta(WIDGETS.purchaseOrders),
        };
      }
      const result = await getPurchaseOrders(input);
      const s = result.summary;
      const scope = result.requisitionNumber ? `requisition ${result.requisitionNumber}` : `"${result.query}"`;
      const text = result.error
        ? result.error
        : s.count
          ? `${s.count} purchase order(s) for ${scope} — ${s.open} open, ${s.received} received, ${s.invoiced} invoiced. ` +
            `Total: ${s.currency} ${s.total.toLocaleString()}.`
          : `No purchase orders found for ${scope}.`;
      return {
        content: [{ type: 'text', text }],
        structuredContent: result as unknown as Record<string, unknown>,
        _meta: invocationMeta(WIDGETS.purchaseOrders),
      };
    },
  );

  // ── Tool: search_product_catalog → catalog + create-requisition wizard ────
  server.registerTool(
    'search_product_catalog',
    {
      title: 'Search Product Catalog',
      description:
        'Search the released-product catalog to start creating a purchase requisition. ' +
        'Use when the user wants to create/raise/request a purchase requisition for something ' +
        '(e.g. "create a purchase requisition for a keyboard"). Returns a catalog widget where the ' +
        'user picks a product and fills a short form to create the requisition. ' +
        'Pass the product term (e.g. "keyboard") as query.',
      inputSchema: {
        query: z
          .string()
          .describe('Product search term, e.g. "keyboard", "monitor", "docking station".'),
        company: z.string().optional().describe('Legal entity / company code. Default USMF.'),
        limit: z.number().int().min(1).max(50).optional().describe('Max products to return. Default 24.'),
      },
      annotations: { readOnlyHint: true, destructiveHint: false, openWorldHint: false },
      _meta: descriptorMeta(WIDGETS.productCatalog),
    },
    async (input) => {
      const result = await searchProducts(input.query, input.company, input.limit);
      const text = result.error
        ? `Product catalog unavailable: ${result.error}`
        : `${result.products.length} product(s) found for "${result.query}" in ${result.company}. ` +
          `Pick one to create a purchase requisition.`;
      return {
        content: [{ type: 'text', text }],
        structuredContent: result as unknown as Record<string, unknown>,
        _meta: invocationMeta(WIDGETS.productCatalog),
      };
    },
  );

  // ── Tool: create_requisition → creates header + line, returns status widget ─
  server.registerTool(
    'create_requisition',
    {
      title: 'Create Purchase Requisition',
      description:
        'Create a purchase requisition in Dynamics 365 F&O with one or more lines. ' +
        'Typically called by the catalog widget after the user picks a product and fills the form, ' +
        'but can also be called directly once all line and header details are known. ' +
        'Creates the requisition as Draft and returns its status.',
      inputSchema: {
        name: z.string().describe('Requisition name/title.'),
        purpose: z
          .enum(['Consumption', 'Replenishment'])
          .optional()
          .describe('Requisition purpose. Default Consumption.'),
        businessJustification: z.string().optional().describe('Business justification text.'),
        requestedDate: z
          .string()
          .optional()
          .describe('Requested date (YYYY-MM-DD). Defaults handled by caller.'),
        requesterPersonnelNumber: z
          .string()
          .optional()
          .describe('Requester/preparer personnel number (must be a current worker). Optional.'),
        company: z.string().optional().describe('Legal entity / company code. Default USMF.'),
        lines: z
          .array(
            z.object({
              itemNumber: z.string().optional().describe('Released product item number (catalog).'),
              description: z.string().describe('Line description.'),
              categoryName: z.string().optional().describe('Procurement category name.'),
              quantity: z.number().positive().describe('Requested quantity.'),
              unit: z.string().optional().describe('Purchase unit symbol, e.g. "ea".'),
              indicativePrice: z.number().optional().describe('Indicative unit price.'),
            }),
          )
          .min(1)
          .describe('One or more requisition lines.'),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: false },
      _meta: descriptorMeta(WIDGETS.requisitionStatus),
    },
    async (input) => {
      try {
        const { requisitionNumber } = await createRequisition({
          name: input.name,
          purpose: input.purpose ?? 'Consumption',
          businessJustification: input.businessJustification,
          requestedDate: input.requestedDate,
          requesterPersonnelNumber: input.requesterPersonnelNumber,
          company: input.company,
          lines: input.lines,
        });

        const requisition = await getRequisition(requisitionNumber);
        const text = `Created requisition ${requisitionNumber} (Draft).`;
        return {
          content: [{ type: 'text', text }],
          structuredContent: {
            success: true,
            requisitionNumber,
            requisition: requisition ?? null,
          },
          _meta: invocationMeta(WIDGETS.requisitionStatus),
        };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return {
          content: [{ type: 'text', text: `Could not create the requisition: ${message}` }],
          structuredContent: { success: false, error: message, requisition: null },
          _meta: invocationMeta(WIDGETS.requisitionStatus),
        };
      }
    },
  );

  // ── Tool: reorder_requisition → copies an existing requisition into a new Draft ─
  server.registerTool(
    'reorder_requisition',
    {
      title: 'Reorder Requisition',
      description:
        'Create a new Draft purchase requisition as a copy of an existing one ("order the same again", ' +
        '"create a requisition like 001759"). Copies the purpose, justification and every catalog line ' +
        '(item, quantity, unit, price). Lines without a catalog item cannot be copied and are reported. ' +
        'This creates data: confirm with the user which requisition to copy (and an optional new name or ' +
        'requested date) before calling. Returns the status widget of the new requisition. ' +
        'The copy is a Draft and is not submitted for approval.',
      inputSchema: {
        requisition: z.string().describe('Number of the requisition to copy, e.g. "001759".'),
        name: z.string().optional().describe('Name for the new requisition. Default: "Copy of <original name>".'),
        requestedDate: z
          .string()
          .optional()
          .describe('Requested date (YYYY-MM-DD) for the new requisition. Default: 7 days from today.'),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: false },
      _meta: descriptorMeta(WIDGETS.requisitionStatus),
    },
    async (input) => {
      const fail = (text: string) => ({
        content: [{ type: 'text' as const, text }],
        structuredContent: { success: false, error: text, requisition: null },
        _meta: invocationMeta(WIDGETS.requisitionStatus),
      });

      const source = await getRequisition(input.requisition);
      if (!source) return fail(`No requisition found matching "${input.requisition}".`);

      const copyable = source.lines.filter((l) => l.itemNumber);
      const skipped = source.lines.length - copyable.length;
      if (!copyable.length) {
        return fail(`Requisition ${source.requisitionNumber} has no catalog lines that can be copied.`);
      }

      const requestedDate =
        input.requestedDate ?? new Date(Date.now() + 7 * 24 * 3600 * 1000).toISOString().slice(0, 10);

      try {
        const { requisitionNumber } = await createRequisition({
          name: input.name?.trim() || `Copy of ${source.name}`,
          purpose: source.purpose === 'Replenishment' ? 'Replenishment' : 'Consumption',
          businessJustification: source.businessJustification,
          requestedDate,
          requesterPersonnelNumber: source.requesterPersonnelNumber,
          company: source.company || undefined,
          lines: copyable.map((l) => ({
            itemNumber: l.itemNumber,
            description: l.description,
            categoryName: l.category,
            quantity: l.quantity,
            unit: l.unit,
            indicativePrice: l.unitPrice,
          })),
        });

        const requisition = await getRequisition(requisitionNumber);
        const text =
          `Created requisition ${requisitionNumber} (Draft) as a copy of ${source.requisitionNumber} with ` +
          `${copyable.length} line(s).` +
          (skipped ? ` ${skipped} line(s) without a catalog item were not copied.` : '');
        return {
          content: [{ type: 'text', text }],
          structuredContent: {
            success: true,
            requisitionNumber,
            copiedFrom: source.requisitionNumber,
            skippedLines: skipped,
            requisition: requisition ?? null,
          },
          _meta: invocationMeta(WIDGETS.requisitionStatus),
        };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return fail(`Could not copy the requisition: ${message}`);
      }
    },
  );

  return server;
}

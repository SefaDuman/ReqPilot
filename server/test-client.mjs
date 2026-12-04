import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';

const port = process.env.PORT ?? '3001';
const url = new URL(`http://localhost:${port}/mcp`);
const client = new Client({ name: 'test-client', version: '1.0.0' });
const transport = new StreamableHTTPClientTransport(url);
await client.connect(transport);

const tools = await client.listTools();
console.log('TOOLS:', tools.tools.map((t) => t.name).join(', '));

const search = await client.callTool({ name: 'search_requisitions', arguments: { status: ['InReview'] } });
console.log('SEARCH text:', search.content?.[0]?.text);
console.log('SEARCH items:', (search.structuredContent?.items ?? []).map((r) => r.requisitionNumber).join(', '));
console.log('SEARCH _meta outputTemplate:', search._meta?.['openai/toolInvocation/invoked']);

const detail = await client.callTool({ name: 'get_requisition_status', arguments: { requisition: 'PR-000123' } });
console.log('DETAIL text:', detail.content?.[0]?.text);
console.log('DETAIL requisition:', detail.structuredContent?.requisition?.name);

const templates = await client.listResourceTemplates();
console.log('RESOURCE TEMPLATES:', templates.resourceTemplates.map((r) => r.uriTemplate).join(', '));

const res = await client.readResource({ uri: 'ui://widget/requisition-status.html' });
const html = res.contents?.[0];
console.log('RESOURCE mime:', html?.mimeType, '| html length:', html?.text?.length, '| meta:', JSON.stringify(html?._meta));

await client.close();
console.log('OK');

// ─────────────────────────────────────────────────────────────────────────────
// Express entry point.
//   POST /mcp — stateless StreamableHTTP MCP transport
//   GET  /    — health check
// Expose this over HTTPS with a dev tunnel and use {tunnel}/mcp as the MCP URL
// in the declarative agent's appPackage/ai-plugin.json.
// ─────────────────────────────────────────────────────────────────────────────

import express from 'express';
import cors from 'cors';
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js';
import { createMcpServer } from './mcp-server.js';
import { authEnabled, requireAuth } from './auth.js';

const PORT = parseInt(process.env.PORT ?? '3001', 10);

const ALLOWED_ORIGINS_EXACT = new Set(['http://localhost:3001', 'http://localhost:5173']);

const ALLOWED_ORIGIN_SUFFIXES = [
  '.microsoft.com',
  '.devtunnels.ms',
  '.azurewebsites.net',
  '.ngrok-free.app',
  '.ngrok.io',
];

function isAllowedOrigin(origin: string | undefined): boolean {
  if (!origin) return true; // non-browser requests (curl, MCP Inspector)
  if (ALLOWED_ORIGINS_EXACT.has(origin)) return true;
  const extra = process.env.ADDITIONAL_ALLOWED_ORIGINS?.split(',') ?? [];
  if (extra.includes(origin)) return true;
  return ALLOWED_ORIGIN_SUFFIXES.some((suffix) => origin.endsWith(suffix));
}

const app = express();

app.use(
  cors({
    origin: (origin, callback) => {
      if (isAllowedOrigin(origin)) callback(null, true);
      else callback(new Error(`Origin not allowed: ${origin}`));
    },
    methods: ['GET', 'POST', 'DELETE', 'OPTIONS'],
    allowedHeaders: ['Content-Type', 'Authorization', 'Mcp-Session-Id'],
    credentials: true,
  }),
);

app.use(express.json({ limit: '4mb' }));

app.get('/', (_req, res) => {
  res.json({ name: 'reqpilot-mcp', version: '1.0.0', status: 'ok' });
});

// Stateless: a fresh server + transport per request.
app.all('/mcp', requireAuth, async (req, res) => {
  try {
    const server = createMcpServer();
    const transport = new StreamableHTTPServerTransport({
      sessionIdGenerator: undefined,
      enableJsonResponse: true,
    });

    res.on('close', () => {
      void transport.close();
      void server.close();
    });

    await server.connect(transport);
    await transport.handleRequest(req, res, req.body as Record<string, unknown>);
  } catch (err) {
    console.error('MCP transport error:', err);
    if (!res.headersSent) {
      res.status(500).json({ error: 'Internal MCP server error' });
    }
  }
});

app.listen(PORT, () => {
  console.log(`\n🚀 Purchase Requisition MCP server on http://localhost:${PORT}/mcp`);
  console.log(`   Health check: http://localhost:${PORT}/`);
  console.log(`   Inspector:    npx @modelcontextprotocol/inspector http://localhost:${PORT}/mcp`);
  console.log(`   Auth:         ${authEnabled ? 'Entra ID bearer token required' : 'OFF (no ENTRA_API_CLIENT_ID)'}\n`);
});

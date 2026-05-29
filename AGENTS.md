# AGENTS.md

## Cursor Cloud specific instructions

### Architecture Overview

This is a two-service monorepo for managing Microsoft Outlook email drafts via MCP (Model Context Protocol):

- **mcp-outlook-server/** (Node.js/TypeScript) - MCP server exposing draft CRUD tools via stdio transport
- **mulesoft-outlook-api/** (Java/Mule 4) - MuleSoft middleware that connects to Microsoft Graph API

### MCP Server (Primary Development Target)

The MCP server is the primary component for local development. It uses `@modelcontextprotocol/sdk` v1.0.3.

**Build & Run:**
```bash
cd mcp-outlook-server
npm install
npm run build    # tsc - emits JS even with type warnings (noEmitOnError is false)
npm start        # Requires MULESOFT_API_URL and MULESOFT_API_KEY env vars
```

**Testing the server via stdio:**
```bash
echo '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"test","version":"1.0"}}}
{"jsonrpc":"2.0","id":2,"method":"tools/list","params":{}}' | \
  MULESOFT_API_URL=http://localhost:8081/api MULESOFT_API_KEY=test-key node build/index.js
```

**Important caveats:**
- `npm run build` (tsc) exits with code 2 due to pre-existing type issues (e.g. `exactOptionalPropertyTypes` conflicts with Zod-inferred types, SDK type changes). However, JavaScript is still emitted because `noEmitOnError` defaults to false. The compiled code in `build/` works correctly at runtime.
- The `npm run lint` script requires the `.eslintrc.json` config file (added during setup).
- `npm test` (Jest) passes with `--passWithNoTests` since no test files exist yet.
- The security validator blocks any argument/tool name containing send-related substrings (including "mail" which appears in "email"). This is intentional - the server only manages drafts.

### MuleSoft API (Requires External Dependencies)

The MuleSoft API requires Mule Runtime 4.9.x and Maven, plus Azure AD OAuth credentials for Microsoft Graph. It cannot be fully built/run locally without MuleSoft Enterprise credentials and an Anypoint Platform account.

### Environment Variables

Required for MCP server (see `.env.template`):
- `MULESOFT_API_URL` - URL of the MuleSoft API (default: `http://localhost:8081/api`)
- `MULESOFT_API_KEY` - API key for authenticating with MuleSoft

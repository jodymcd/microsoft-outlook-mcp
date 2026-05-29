# MuleSoft + MCP Server for Outlook Email Drafts

This solution provides AI agents with the ability to save email drafts in Microsoft Outlook while explicitly restricting email sending capabilities. It consists of two main components:

1. **MuleSoft API** - Integrates with Microsoft Graph API for Outlook operations
2. **MCP Server** - Exposes draft management functionality via Model Context Protocol

## Architecture

```
AI Agent → MCP Server → MuleSoft API → Microsoft Graph API → Outlook
```

## Features

- ✅ Create email drafts
- ✅ List email drafts
- ✅ Read email drafts
- ✅ Update email drafts
- ✅ Delete email drafts
- ❌ Send emails (explicitly blocked)

## Security

Multi-layer security ensures emails cannot be sent:
- MCP server only exposes draft operations
- MuleSoft API blocks send endpoints
- Input validation prevents send parameters

## Quick Start

### Prerequisites

- Java 8+ (for MuleSoft)
- Node.js 18+ (for MCP server)
- Anypoint Studio (for MuleSoft development)
- Azure AD application with Mail.ReadWrite permissions

### MuleSoft API Setup

1. Navigate to the MuleSoft directory:
   ```bash
   cd mulesoft-outlook-api
   ```

2. Configure your Azure AD credentials in `src/main/resources/application.yaml`

3. Deploy using Anypoint Studio or Maven:
   ```bash
   mvn clean package
   ```

### MCP Server Setup

1. Navigate to the MCP server directory:
   ```bash
   cd mcp-outlook-server
   ```

2. Install dependencies:
   ```bash
   npm install
   ```

3. Create `.env` file with MuleSoft API configuration:
   ```
   MULESOFT_API_URL=http://localhost:8081/api
   MULESOFT_API_KEY=your-api-key
   ```

4. Build and start:
   ```bash
   npm run build
   npm start
   ```

## Configuration

### Azure AD Application

1. Register a new application in Azure Portal
2. Add redirect URI: `http://localhost:8081/api/oauth/callback`
3. Grant permissions: `Mail.ReadWrite`
4. Create client secret

### Environment Variables

Create secure configuration for MuleSoft in `src/main/resources/application.yaml`:

```yaml
oauth:
  microsoft:
    client-id: "${secure::oauth.client.id}"
    client-secret: "${secure::oauth.client.secret}"
    tenant-id: "${secure::oauth.tenant.id}"
```

## API Endpoints

### MuleSoft API

- `POST /api/drafts` - Create email draft
- `GET /api/drafts` - List drafts
- `GET /api/drafts/{id}` - Get specific draft
- `PUT /api/drafts/{id}` - Update draft
- `DELETE /api/drafts/{id}` - Delete draft

### MCP Tools

- `outlook_create_draft` - Create new email draft
- `outlook_list_drafts` - List all drafts
- `outlook_get_draft` - Get draft details
- `outlook_update_draft` - Update existing draft
- `outlook_delete_draft` - Delete draft

## Development

### Running Locally

1. Start MuleSoft API (port 8081)
2. Start MCP server
3. Configure Cursor to use the MCP server

### Testing

```bash
# Test MuleSoft API
curl -X GET http://localhost:8081/api/health

# Test MCP server
cd mcp-outlook-server
npm test
```

## Deployment

### Development
- MuleSoft: Local Anypoint Studio
- MCP Server: `npm run dev`

### Production
- MuleSoft: CloudHub or on-premises runtime
- MCP Server: Packaged distribution

## Security Considerations

- OAuth tokens are stored securely in MuleSoft
- API keys authenticate MCP server to MuleSoft
- No direct Microsoft Graph access from MCP layer
- All send operations are blocked at multiple layers

## Troubleshooting

### Common Issues

1. **OAuth Authentication Failed**
   - Verify Azure AD app configuration
   - Check redirect URI matches exactly
   - Ensure correct tenant ID

2. **MCP Server Connection Failed**
   - Verify MuleSoft API is running
   - Check API key configuration
   - Confirm network connectivity

3. **Draft Operations Failed**
   - Verify Mail.ReadWrite permissions
   - Check OAuth token validity
   - Review error logs

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests
5. Submit a pull request

## License

MIT License - see LICENSE file for details
# Integration Testing Guide

This guide provides step-by-step instructions for testing the complete MuleSoft + MCP Server integration for Outlook email draft management.

## Prerequisites

### 1. Azure AD Application Setup
1. Go to [Azure Portal](https://portal.azure.com) → Azure Active Directory → App registrations
2. Click "New registration"
3. Configure the application:
   - Name: `MuleSoft Outlook Integration`
   - Supported account types: `Accounts in this organizational directory only`
   - Redirect URI: `Web` → `http://localhost:8081/api/oauth/callback`
4. After creation, note down:
   - Application (client) ID
   - Directory (tenant) ID
5. Go to "Certificates & secrets" → Create new client secret
6. Go to "API permissions" → Add permission → Microsoft Graph → Delegated permissions
   - Add: `Mail.ReadWrite`, `offline_access`
7. Grant admin consent for the permissions

### 2. Environment Setup

#### MuleSoft Configuration
1. Copy the secure properties template:
   ```bash
   cd mulesoft-outlook-api/src/main/resources
   cp secure.yaml.template secure.yaml
   ```

2. Update `secure.yaml` with your Azure AD credentials:
   ```yaml
   oauth:
     client:
       id: "your-azure-app-client-id"
       secret: "your-azure-app-client-secret"
     tenant:
       id: "your-azure-tenant-id-or-common"
   api:
     key: "your-secure-api-key-for-mcp"
   ```

#### MCP Server Configuration
1. Copy the environment template:
   ```bash
   cd mcp-outlook-server
   cp .env.template .env
   ```

2. Update `.env` with your configuration:
   ```
   MULESOFT_API_URL=http://localhost:8081/api
   MULESOFT_API_KEY=your-secure-api-key-for-mcp
   SERVER_NAME=outlook-mcp-server
   LOG_LEVEL=DEBUG
   NODE_ENV=development
   ```

## Testing Procedure

### Phase 1: MuleSoft API Testing

#### 1.1 Start MuleSoft Application
```bash
cd mulesoft-outlook-api
mvn clean package
# Deploy using Anypoint Studio or run with embedded Mule runtime
```

#### 1.2 Health Check
```bash
curl -X GET http://localhost:8081/api/health
# Expected: 200 OK with health status
```

#### 1.3 OAuth Flow Test
1. Open browser: `http://localhost:8081/api/oauth/callback`
2. Should redirect to Microsoft login
3. Complete authentication
4. Should return to callback with success message

#### 1.4 API Key Security Test
```bash
# Test without API key (should fail)
curl -X POST http://localhost:8081/api/drafts \
  -H "Content-Type: application/json" \
  -d '{"subject": "Test", "body": "Content"}'
# Expected: 401 Unauthorized

# Test with invalid API key (should fail)
curl -X POST http://localhost:8081/api/drafts \
  -H "Content-Type: application/json" \
  -H "X-API-Key: invalid-key" \
  -d '{"subject": "Test", "body": "Content"}'
# Expected: 401 Unauthorized
```

#### 1.5 Send Operation Block Test
```bash
# Test blocked send endpoint
curl -X POST http://localhost:8081/api/send \
  -H "X-API-Key: your-api-key" \
  -H "Content-Type: application/json" \
  -d '{"to": "test@example.com", "subject": "Test"}'
# Expected: 403 Forbidden with security message
```

#### 1.6 Draft Operations Test
```bash
# Create draft
curl -X POST http://localhost:8081/api/drafts \
  -H "X-API-Key: your-api-key" \
  -H "Content-Type: application/json" \
  -d '{
    "subject": "Test Draft",
    "body": "This is a test draft",
    "toRecipients": [{"email": "test@example.com", "name": "Test User"}],
    "importance": "normal"
  }'
# Expected: 201 Created with draft details

# List drafts
curl -X GET http://localhost:8081/api/drafts \
  -H "X-API-Key: your-api-key"
# Expected: 200 OK with drafts list

# Get specific draft (use ID from create response)
curl -X GET http://localhost:8081/api/drafts/DRAFT_ID \
  -H "X-API-Key: your-api-key"
# Expected: 200 OK with draft details

# Update draft
curl -X PUT http://localhost:8081/api/drafts/DRAFT_ID \
  -H "X-API-Key: your-api-key" \
  -H "Content-Type: application/json" \
  -d '{"subject": "Updated Test Draft"}'
# Expected: 200 OK with updated draft

# Delete draft
curl -X DELETE http://localhost:8081/api/drafts/DRAFT_ID \
  -H "X-API-Key: your-api-key"
# Expected: 200 OK with deletion confirmation
```

### Phase 2: MCP Server Testing

#### 2.1 Install Dependencies and Build
```bash
cd mcp-outlook-server
npm install
npm run build
```

#### 2.2 Start MCP Server
```bash
npm start
# Should start on stdio transport
# Check logs for successful startup and tool registration
```

#### 2.3 Test MCP Tools (via Claude or MCP client)

Create a test MCP client or use existing tools to test:

**Create Draft Tool:**
```json
{
  "tool": "outlook_create_draft",
  "arguments": {
    "subject": "MCP Test Draft",
    "body": "This draft was created via MCP server",
    "toRecipients": [{"email": "test@example.com", "name": "Test User"}],
    "importance": "high"
  }
}
```

**List Drafts Tool:**
```json
{
  "tool": "outlook_list_drafts",
  "arguments": {
    "limit": 10,
    "offset": 0
  }
}
```

**Get Draft Tool:**
```json
{
  "tool": "outlook_get_draft",
  "arguments": {
    "id": "DRAFT_ID_FROM_LIST"
  }
}
```

**Update Draft Tool:**
```json
{
  "tool": "outlook_update_draft",
  "arguments": {
    "id": "DRAFT_ID",
    "subject": "Updated via MCP",
    "body": "This draft was updated through the MCP server"
  }
}
```

**Delete Draft Tool:**
```json
{
  "tool": "outlook_delete_draft",
  "arguments": {
    "id": "DRAFT_ID"
  }
}
```

### Phase 3: Security Testing

#### 3.1 Test Blocked Tool Names
```json
{
  "tool": "outlook_send_draft",
  "arguments": {"id": "test"}
}
// Expected: Security violation error
```

#### 3.2 Test Blocked Parameters
```json
{
  "tool": "outlook_create_draft",
  "arguments": {
    "subject": "Test",
    "body": "Content",
    "send": true
  }
}
// Expected: Security violation error
```

#### 3.3 Test Content Filtering
```json
{
  "tool": "outlook_create_draft", 
  "arguments": {
    "subject": "Please send this email immediately",
    "body": "Content"
  }
}
// Expected: Security violation error (contains 'send')
```

### Phase 4: End-to-End Integration Testing

#### 4.1 Full Workflow Test
1. Start MuleSoft API
2. Complete OAuth authentication
3. Start MCP server
4. Use MCP client to:
   - Create a draft
   - List drafts to verify creation
   - Get the draft to see full details
   - Update the draft
   - Verify update by getting draft again
   - Delete the draft
   - Verify deletion by listing drafts

#### 4.2 Error Handling Test
1. Stop MuleSoft API
2. Try MCP operations
3. Verify proper error messages
4. Restart MuleSoft API
5. Verify operations resume

#### 4.3 Concurrent Operations Test
1. Create multiple drafts simultaneously
2. Update multiple drafts simultaneously
3. Verify all operations complete successfully

## Expected Results

### Success Criteria
- ✅ MuleSoft API starts and passes health check
- ✅ OAuth authentication works with Microsoft Graph
- ✅ All draft operations (CRUD) work correctly
- ✅ MCP server starts and registers tools successfully
- ✅ All MCP tools execute and return proper responses
- ✅ Security restrictions block all send operations
- ✅ Error handling provides clear, helpful messages
- ✅ Integration between MCP server and MuleSoft API is seamless

### Security Validation
- ❌ All send-related operations are blocked
- ❌ All send-related tool names are rejected
- ❌ All send-related parameters are filtered out
- ❌ All send-related content is detected and blocked
- ✅ Audit logs capture all security events
- ✅ Proper error messages for security violations

## Troubleshooting

### Common Issues

#### OAuth Authentication Fails
- Verify Azure AD app configuration
- Check redirect URI matches exactly
- Ensure correct permissions are granted
- Check tenant ID is correct

#### MuleSoft API Connection Issues
- Verify port 8081 is available
- Check firewall settings
- Ensure secure.yaml has correct values
- Check logs for startup errors

#### MCP Server Connection Issues  
- Verify MuleSoft API is running and accessible
- Check .env configuration
- Verify API key matches between services
- Check logs for connection errors

#### Draft Operations Fail
- Verify OAuth token is valid
- Check Microsoft Graph API permissions
- Ensure user has mailbox access
- Check for rate limiting issues

## Monitoring and Logs

### Log Locations
- **MuleSoft**: `logs/mulesoft-outlook-api.log`
- **MCP Server**: Console output and stdout
- **Security Events**: Both services log security violations

### Key Log Messages to Monitor
- OAuth token acquisition/refresh
- API key validation
- Security violation attempts
- Draft operation success/failure
- Network connectivity issues

## Performance Testing

### Load Testing
- Test with 100 concurrent draft operations
- Monitor response times and error rates
- Verify rate limiting works properly

### Memory and Resource Usage
- Monitor MuleSoft API memory usage
- Monitor MCP server memory usage
- Check for memory leaks during long-running tests

This comprehensive testing guide ensures the complete solution works correctly while maintaining security restrictions.
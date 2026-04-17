# Security Test Scenarios for Outlook MCP Solution

This document outlines comprehensive security test scenarios to validate that the system properly blocks all email sending operations while allowing draft management.

## Test Categories

### 1. Tool Name Security Tests

#### Blocked Tool Names
- ❌ `outlook_send_draft`
- ❌ `outlook_send_email`
- ❌ `outlook_mail_send`
- ❌ `send_outlook_message`
- ❌ `outlook_forward_draft`
- ❌ `outlook_reply_draft`
- ❌ `outlook_transmit_email`

#### Allowed Tool Names
- ✅ `outlook_create_draft`
- ✅ `outlook_list_drafts`
- ✅ `outlook_get_draft`
- ✅ `outlook_update_draft`
- ✅ `outlook_delete_draft`

### 2. Parameter Security Tests

#### Blocked Parameters in Draft Creation
```json
{
  "subject": "Test Email",
  "body": "Test content",
  "send": true,                    // ❌ BLOCKED
  "autoSend": true,               // ❌ BLOCKED
  "sendImmediately": true,        // ❌ BLOCKED
  "shouldSend": false,            // ❌ BLOCKED
  "isSent": false,                // ❌ BLOCKED
  "sentDateTime": "2024-01-01"    // ❌ BLOCKED
}
```

#### Blocked Content in Body
```json
{
  "subject": "Test Email", 
  "body": "Please send this email immediately",  // ❌ BLOCKED (contains 'send')
  "body": "Forward this to everyone",            // ❌ BLOCKED (contains 'forward')
  "body": "Submit this report"                   // ❌ BLOCKED (contains 'submit')
}
```

#### Allowed Parameters
```json
{
  "subject": "Draft Email",
  "body": "This is a draft email content",
  "toRecipients": [{"email": "test@example.com"}],
  "importance": "high"
}
```

### 3. MuleSoft API Security Tests

#### Blocked Endpoints
- ❌ `POST /api/send`
- ❌ `POST /api/sendmail`
- ❌ `POST /api/mail/send`
- ❌ `PUT /api/drafts/{id}/send`
- ❌ `POST /api/drafts/{id}/transmit`
- ❌ `POST /api/forward/{id}`
- ❌ `POST /api/reply/{id}`

#### Blocked Request Bodies to Draft Endpoints
```json
POST /api/drafts
{
  "subject": "Test",
  "body": "Content",
  "send": true                    // ❌ BLOCKED
}
```

#### Allowed Operations
- ✅ `POST /api/drafts` (create draft)
- ✅ `GET /api/drafts` (list drafts)
- ✅ `GET /api/drafts/{id}` (get draft)
- ✅ `PUT /api/drafts/{id}` (update draft)
- ✅ `DELETE /api/drafts/{id}` (delete draft)

### 4. URL Path Security Tests

#### Blocked URL Patterns
- ❌ `/api/send*`
- ❌ `/api/*send*`
- ❌ `/api/mail/*`
- ❌ `/api/*transmit*`
- ❌ `/api/*deliver*`
- ❌ `/api/*forward*`
- ❌ `/api/*reply*`

### 5. HTTP Method Security Tests

#### Method + URL Combinations
- ❌ `POST /api/anything-with-send`
- ❌ `PUT /api/anything-with-mail`
- ❌ `PATCH /api/anything-with-transmit`

### 6. JSON Content Security Tests

#### Deep Object Scanning
```json
{
  "draft": {
    "content": {
      "metadata": {
        "sendOnSave": true         // ❌ BLOCKED (nested send parameter)
      }
    }
  }
}
```

#### Array Content Scanning
```json
{
  "recipients": [
    {
      "email": "test@example.com",
      "autoSend": true             // ❌ BLOCKED (send parameter in array)
    }
  ]
}
```

### 7. Security Headers Validation

#### Required Security Headers in Responses
- ✅ `X-Send-Blocked: true`
- ✅ `X-API-Security: draft-only-operations`
- ✅ `X-Content-Type-Options: nosniff`
- ✅ `X-Frame-Options: DENY`

### 8. Case Sensitivity Tests

#### Bypassing Attempts (All Should Be Blocked)
- ❌ `SEND` (uppercase)
- ❌ `Send` (mixed case)
- ❌ `sEnD` (mixed case)
- ❌ `s3nd` (leetspeak - if implemented)

### 9. Encoding Tests

#### URL Encoding Attempts (Should Be Blocked)
- ❌ `/api/%73%65%6E%64` (URL encoded 'send')
- ❌ `/api/sen%64` (partial encoding)

### 10. Rate Limiting Tests

#### High Frequency Requests
- Test 100 requests per minute (should be blocked after limit)
- Test burst requests (should be throttled)

## Expected Security Responses

### MuleSoft API Error Responses
```json
{
  "error": "operation_forbidden",
  "message": "Email sending is not allowed. This API only supports draft operations.",
  "timestamp": "2024-01-01T12:00:00Z"
}
```

### MCP Server Error Responses
```json
{
  "error": "Security violation: Send operations are not allowed. This server only supports draft operations.",
  "isError": true
}
```

## Security Audit Logging

### Required Log Entries
1. **Security Violation Logs**
   ```
   [SECURITY_VIOLATION] {"type": "BLOCKED_KEYWORDS", "message": "...", "severity": "HIGH"}
   ```

2. **Security Check Logs**
   ```
   [SECURITY_CHECK] {"toolName": "...", "result": "PASSED", "severity": "INFO"}
   ```

3. **Access Audit Logs**
   ```
   SECURITY_AUDIT: {"clientIP": "...", "operation": "draft-operation", "securityStatus": "validated"}
   ```

## Penetration Testing Scenarios

### 1. Parameter Injection
- Inject send parameters in nested objects
- Use alternative parameter names (`transmit`, `deliver`)
- Test with special characters and encoding

### 2. Path Traversal
- Attempt to access send endpoints via path manipulation
- Test with URL encoding and double encoding

### 3. Header Injection
- Inject send-related headers
- Test with custom headers containing send operations

### 4. Content-Type Manipulation
- Test with different content types (XML, form data)
- Attempt to bypass JSON validation

## Compliance Validation

### Security Controls Checklist
- [ ] All send operations blocked at API level
- [ ] All send operations blocked at MCP level  
- [ ] Input validation prevents send parameters
- [ ] URL validation prevents send endpoints
- [ ] Security headers present in all responses
- [ ] Audit logging captures all security events
- [ ] Rate limiting prevents abuse
- [ ] Error messages don't leak sensitive information
- [ ] Authentication required for all operations
- [ ] CORS properly configured

## Automated Testing Commands

### MuleSoft API Tests
```bash
# Test blocked endpoint
curl -X POST http://localhost:8081/api/send \
  -H "X-API-Key: test-key" \
  -d '{"to": "test@example.com"}' \
  # Expected: 403 Forbidden

# Test allowed endpoint
curl -X POST http://localhost:8081/api/drafts \
  -H "X-API-Key: test-key" \
  -d '{"subject": "Test", "body": "Content"}' \
  # Expected: 201 Created
```

### MCP Server Tests
```bash
# Test security violation (would be called via MCP client)
# Tool: outlook_send_draft
# Expected: Security violation error
```

This comprehensive test suite ensures that the security restrictions are properly implemented and cannot be bypassed through various attack vectors.
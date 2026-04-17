// Security validation utilities for the MCP Outlook Server

import { z } from 'zod';

/**
 * List of blocked operations and keywords that indicate send functionality
 */
export const BLOCKED_SEND_OPERATIONS = [
  'send', 'sendmail', 'sendemail', 'mail', 'forward', 'reply',
  'transmit', 'deliver', 'dispatch', 'post', 'submit', 'relay',
  'route', 'transfer', 'convey', 'ship', 'export', 'push',
  'issent', 'sentdatetime', 'deliveryreceipt', 'readreceipt',
  'sendimmediately', 'schedulesend', 'delaysend'
];

/**
 * List of blocked HTTP methods for certain operations
 */
export const BLOCKED_METHODS_FOR_SEND = ['POST', 'PUT', 'PATCH'];

/**
 * Security violation error class
 */
export class SecurityViolationError extends Error {
  constructor(message: string, public readonly violationType: string) {
    super(message);
    this.name = 'SecurityViolationError';
  }
}

/**
 * Validates that a string doesn't contain send-related keywords
 */
export function validateNoSendKeywords(text: string, context: string = 'input'): void {
  const lowerText = text.toLowerCase();
  
  const foundKeywords = BLOCKED_SEND_OPERATIONS.filter(keyword => 
    lowerText.includes(keyword.toLowerCase())
  );
  
  if (foundKeywords.length > 0) {
    throw new SecurityViolationError(
      `Send-related keywords detected in ${context}: ${foundKeywords.join(', ')}. ` +
      `This server only supports draft operations.`,
      'BLOCKED_KEYWORDS'
    );
  }
}

/**
 * Validates that an object doesn't contain send-related properties
 */
export function validateNoSendProperties(obj: any, context: string = 'object'): void {
  if (!obj || typeof obj !== 'object') {
    return;
  }
  
  const jsonString = JSON.stringify(obj).toLowerCase();
  validateNoSendKeywords(jsonString, context);
  
  // Additional check for property names
  const propertyNames = getAllPropertyNames(obj);
  const foundProperties = propertyNames.filter(prop => 
    BLOCKED_SEND_OPERATIONS.some(blocked => 
      prop.toLowerCase().includes(blocked.toLowerCase())
    )
  );
  
  if (foundProperties.length > 0) {
    throw new SecurityViolationError(
      `Send-related properties detected in ${context}: ${foundProperties.join(', ')}`,
      'BLOCKED_PROPERTIES'
    );
  }
}

/**
 * Gets all property names from an object recursively
 */
function getAllPropertyNames(obj: any, visited = new WeakSet()): string[] {
  if (!obj || typeof obj !== 'object' || visited.has(obj)) {
    return [];
  }
  
  visited.add(obj);
  const properties: string[] = [];
  
  try {
    // Get own property names
    properties.push(...Object.getOwnPropertyNames(obj));
    
    // Get properties from nested objects
    for (const key of Object.keys(obj)) {
      try {
        const value = obj[key];
        if (value && typeof value === 'object') {
          properties.push(...getAllPropertyNames(value, visited));
        }
      } catch (error) {
        // Ignore errors accessing properties
      }
    }
  } catch (error) {
    // Ignore errors in property enumeration
  }
  
  return properties;
}

/**
 * Validates that a tool name is not send-related
 */
export function validateToolName(toolName: string): void {
  validateNoSendKeywords(toolName, 'tool name');
  
  // Additional specific checks for tool names
  if (toolName.toLowerCase().startsWith('send_') || 
      toolName.toLowerCase().endsWith('_send') ||
      toolName.toLowerCase().includes('_send_')) {
    throw new SecurityViolationError(
      `Tool name '${toolName}' is not allowed. Send operations are blocked.`,
      'BLOCKED_TOOL_NAME'
    );
  }
}

/**
 * Validates an HTTP method and URL combination
 */
export function validateHttpOperation(method: string, url: string): void {
  validateNoSendKeywords(url, 'URL');
  
  if (BLOCKED_METHODS_FOR_SEND.includes(method.toUpperCase())) {
    const urlLower = url.toLowerCase();
    if (BLOCKED_SEND_OPERATIONS.some(blocked => urlLower.includes(blocked))) {
      throw new SecurityViolationError(
        `HTTP ${method} to send-related endpoint is blocked: ${url}`,
        'BLOCKED_HTTP_OPERATION'
      );
    }
  }
}

/**
 * Comprehensive security validation for MCP tool calls
 */
export function validateMcpToolCall(toolName: string, args: any): void {
  // Validate tool name
  validateToolName(toolName);
  
  // Validate arguments
  validateNoSendProperties(args, 'tool arguments');
  
  // Additional validation for specific patterns
  if (args && typeof args === 'object') {
    // Check for send-related flags
    const sendFlags = ['send', 'autoSend', 'sendImmediately', 'shouldSend'];
    const foundFlags = sendFlags.filter(flag => flag in args);
    if (foundFlags.length > 0) {
      throw new SecurityViolationError(
        `Send flags are not allowed: ${foundFlags.join(', ')}`,
        'BLOCKED_SEND_FLAGS'
      );
    }
    
    // Check for send-related boolean values
    for (const [key, value] of Object.entries(args)) {
      if (typeof value === 'boolean' && key.toLowerCase().includes('send')) {
        throw new SecurityViolationError(
          `Send-related boolean parameter '${key}' is not allowed`,
          'BLOCKED_SEND_BOOLEAN'
        );
      }
    }
  }
}

/**
 * Security audit logger
 */
export class SecurityAuditor {
  private static instance: SecurityAuditor;
  
  public static getInstance(): SecurityAuditor {
    if (!SecurityAuditor.instance) {
      SecurityAuditor.instance = new SecurityAuditor();
    }
    return SecurityAuditor.instance;
  }
  
  private constructor() {}
  
  logSecurityViolation(violation: SecurityViolationError, context: any): void {
    const auditEntry = {
      timestamp: new Date().toISOString(),
      type: 'SECURITY_VIOLATION',
      violationType: violation.violationType,
      message: violation.message,
      context: this.sanitizeContext(context),
      severity: 'HIGH'
    };
    
    console.error('[SECURITY_VIOLATION]', JSON.stringify(auditEntry, null, 2));
  }
  
  logSecurityCheck(toolName: string, args: any, result: 'PASSED' | 'FAILED'): void {
    const auditEntry = {
      timestamp: new Date().toISOString(),
      type: 'SECURITY_CHECK',
      toolName,
      args: this.sanitizeContext(args),
      result,
      severity: result === 'FAILED' ? 'HIGH' : 'INFO'
    };
    
    console.log('[SECURITY_CHECK]', JSON.stringify(auditEntry, null, 2));
  }
  
  private sanitizeContext(context: any): any {
    if (!context || typeof context !== 'object') {
      return context;
    }
    
    // Remove sensitive information from context
    const sanitized = { ...context };
    const sensitiveKeys = ['password', 'token', 'key', 'secret', 'auth'];
    
    for (const key of Object.keys(sanitized)) {
      if (sensitiveKeys.some(sensitive => key.toLowerCase().includes(sensitive))) {
        sanitized[key] = '[REDACTED]';
      }
    }
    
    return sanitized;
  }
}

/**
 * Main security validation function for MCP server
 */
export function validateMcpSecurity(toolName: string, args: unknown): void {
  const auditor = SecurityAuditor.getInstance();
  
  try {
    validateMcpToolCall(toolName, args);
    auditor.logSecurityCheck(toolName, args, 'PASSED');
  } catch (error) {
    if (error instanceof SecurityViolationError) {
      auditor.logSecurityViolation(error, { toolName, args });
      auditor.logSecurityCheck(toolName, args, 'FAILED');
    }
    throw error;
  }
}

/**
 * Schema for additional security validation
 */
export const securityValidationSchema = z.object({
  operation: z.string().refine(
    (val) => !BLOCKED_SEND_OPERATIONS.some(blocked => 
      val.toLowerCase().includes(blocked.toLowerCase())
    ),
    { message: 'Send operations are not allowed' }
  ),
  parameters: z.record(z.any()).refine(
    (val) => {
      const jsonStr = JSON.stringify(val).toLowerCase();
      return !BLOCKED_SEND_OPERATIONS.some(blocked => 
        jsonStr.includes(blocked.toLowerCase())
      );
    },
    { message: 'Send-related parameters are not allowed' }
  )
});

export type SecurityValidation = z.infer<typeof securityValidationSchema>;
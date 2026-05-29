// Type definitions for the MCP Outlook Server

export interface EmailRecipient {
  email: string;
  name?: string;
}

export interface EmailDraft {
  id?: string;
  subject: string;
  body: string;
  toRecipients?: EmailRecipient[];
  ccRecipients?: EmailRecipient[];
  bccRecipients?: EmailRecipient[];
  importance?: 'low' | 'normal' | 'high';
  isDraft?: boolean;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  bodyPreview?: string;
}

export interface DraftListResponse {
  drafts: EmailDraft[];
  count: number;
  hasMore: boolean;
}

export interface MuleSoftApiError {
  error: string;
  message: string;
  details?: string;
  timestamp: string;
}

export interface MuleSoftConfig {
  baseUrl: string;
  apiKey: string;
  timeout?: number;
  retries?: number;
}

export interface CreateDraftRequest {
  subject: string;
  body: string;
  toRecipients?: EmailRecipient[];
  ccRecipients?: EmailRecipient[];
  bccRecipients?: EmailRecipient[];
  importance?: 'low' | 'normal' | 'high';
}

export interface UpdateDraftRequest {
  subject?: string;
  body?: string;
  toRecipients?: EmailRecipient[];
  ccRecipients?: EmailRecipient[];
  bccRecipients?: EmailRecipient[];
  importance?: 'low' | 'normal' | 'high';
}

export interface ListDraftsOptions {
  limit?: number;
  offset?: number;
}

// Tool result types for MCP
export interface ToolResult {
  content: Array<{
    type: 'text';
    text: string;
  }>;
  isError?: boolean;
}

// Configuration interface
export interface ServerConfig {
  serverName: string;
  serverVersion: string;
  mulesoft: MuleSoftConfig;
  logging: {
    level: string;
  };
}
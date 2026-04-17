import { z } from 'zod';

// Email recipient schema
export const emailRecipientSchema = z.object({
  email: z.string().email('Invalid email address'),
  name: z.string().optional()
});

// Email importance levels
export const importanceSchema = z.enum(['low', 'normal', 'high']);

// Create draft request schema
export const createDraftRequestSchema = z.object({
  subject: z.string().min(1, 'Subject is required').max(255, 'Subject too long'),
  body: z.string().max(1000000, 'Body too long'), // 1MB limit
  toRecipients: z.array(emailRecipientSchema).optional().default([]),
  ccRecipients: z.array(emailRecipientSchema).optional().default([]),
  bccRecipients: z.array(emailRecipientSchema).optional().default([]),
  importance: importanceSchema.optional().default('normal')
});

// Update draft request schema (all fields optional except at least one must be provided)
export const updateDraftRequestSchema = z.object({
  subject: z.string().min(1, 'Subject cannot be empty').max(255, 'Subject too long').optional(),
  body: z.string().max(1000000, 'Body too long').optional(),
  toRecipients: z.array(emailRecipientSchema).optional(),
  ccRecipients: z.array(emailRecipientSchema).optional(),
  bccRecipients: z.array(emailRecipientSchema).optional(),
  importance: importanceSchema.optional()
}).refine((data) => {
  // At least one field must be provided for update
  return Object.values(data).some(value => value !== undefined);
}, {
  message: 'At least one field must be provided for update'
});

// Draft ID parameter schema
export const draftIdSchema = z.string().min(1, 'Draft ID is required');

// List drafts options schema
export const listDraftsOptionsSchema = z.object({
  limit: z.number().min(1).max(100).optional().default(25),
  offset: z.number().min(0).optional().default(0)
});

// Security validation schemas to prevent send operations
export const blockSendValidationSchema = z.object({
  operation: z.string().refine((val) => {
    const blockedOperations = [
      'send', 'sendmail', 'sendemail', 'mail', 'forward', 'reply',
      'transmit', 'deliver', 'dispatch', 'post', 'submit'
    ];
    const lowerVal = val.toLowerCase();
    return !blockedOperations.some(blocked => lowerVal.includes(blocked));
  }, {
    message: 'Send operations are not allowed. This server only supports draft operations.'
  })
});

// Validate that no send-related parameters are included
export const validateNoSendParameters = (data: any): void => {
  const sendRelatedKeys = [
    'send', 'sendmail', 'sendemail', 'issent', 'sentdatetime',
    'deliveryreceipt', 'readreceipt', 'sendimmediately'
  ];
  
  const foundKeys = Object.keys(data || {}).filter(key => 
    sendRelatedKeys.some(blocked => key.toLowerCase().includes(blocked.toLowerCase()))
  );
  
  if (foundKeys.length > 0) {
    throw new Error(`Send-related parameters are not allowed: ${foundKeys.join(', ')}`);
  }
};

// Email draft response schema (for validation of responses from MuleSoft)
export const emailDraftResponseSchema = z.object({
  id: z.string().optional(),
  subject: z.string(),
  body: z.string(),
  bodyPreview: z.string().optional(),
  toRecipients: z.array(emailRecipientSchema).optional().default([]),
  ccRecipients: z.array(emailRecipientSchema).optional().default([]),
  bccRecipients: z.array(emailRecipientSchema).optional().default([]),
  importance: importanceSchema.optional(),
  isDraft: z.boolean().optional(),
  createdDateTime: z.string().optional(),
  lastModifiedDateTime: z.string().optional()
});

// Draft list response schema
export const draftListResponseSchema = z.object({
  drafts: z.array(emailDraftResponseSchema),
  count: z.number(),
  hasMore: z.boolean()
});

// Error response schema
export const errorResponseSchema = z.object({
  error: z.string(),
  message: z.string(),
  details: z.string().optional(),
  timestamp: z.string().optional()
});

// Type exports for use in the application
export type CreateDraftRequest = z.infer<typeof createDraftRequestSchema>;
export type UpdateDraftRequest = z.infer<typeof updateDraftRequestSchema>;
export type ListDraftsOptions = z.infer<typeof listDraftsOptionsSchema>;
export type EmailRecipient = z.infer<typeof emailRecipientSchema>;
export type EmailDraft = z.infer<typeof emailDraftResponseSchema>;
export type DraftListResponse = z.infer<typeof draftListResponseSchema>;
export type ErrorResponse = z.infer<typeof errorResponseSchema>;
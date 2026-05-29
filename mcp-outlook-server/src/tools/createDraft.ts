import { z } from 'zod';
import { MuleSoftClient } from '../client/mulesoftClient.js';
import { ToolResult } from '../types/index.js';
import { createDraftRequestSchema } from '../schemas/draftSchemas.js';

// Tool schema for creating email drafts
export const createDraftToolSchema = {
  name: 'outlook_create_draft',
  description: 'Create a new email draft in Microsoft Outlook. The draft will be saved but NOT sent automatically.',
  inputSchema: {
    type: 'object',
    properties: {
      subject: {
        type: 'string',
        description: 'Email subject line',
        maxLength: 255
      },
      body: {
        type: 'string', 
        description: 'Email body content (supports HTML)',
        maxLength: 1000000
      },
      toRecipients: {
        type: 'array',
        description: 'Primary recipients of the email',
        items: {
          type: 'object',
          properties: {
            email: {
              type: 'string',
              format: 'email',
              description: 'Email address'
            },
            name: {
              type: 'string',
              description: 'Display name (optional)'
            }
          },
          required: ['email']
        },
        default: []
      },
      ccRecipients: {
        type: 'array',
        description: 'CC recipients of the email',
        items: {
          type: 'object',
          properties: {
            email: {
              type: 'string',
              format: 'email',
              description: 'Email address'
            },
            name: {
              type: 'string',
              description: 'Display name (optional)'
            }
          },
          required: ['email']
        },
        default: []
      },
      bccRecipients: {
        type: 'array',
        description: 'BCC recipients of the email',
        items: {
          type: 'object',
          properties: {
            email: {
              type: 'string',
              format: 'email',
              description: 'Email address'
            },
            name: {
              type: 'string',
              description: 'Display name (optional)'
            }
          },
          required: ['email']
        },
        default: []
      },
      importance: {
        type: 'string',
        description: 'Email importance level',
        enum: ['low', 'normal', 'high'],
        default: 'normal'
      }
    },
    required: ['subject', 'body']
  }
};

export async function createDraftTool(
  client: MuleSoftClient,
  args: unknown
): Promise<ToolResult> {
  try {
    console.log('[CreateDraft] Processing create draft request');
    
    // Validate input arguments
    const validatedArgs = createDraftRequestSchema.parse(args);
    
    // Security check: ensure no send-related operations
    if (JSON.stringify(validatedArgs).toLowerCase().includes('send')) {
      throw new Error('Send operations are not allowed. This tool only creates drafts.');
    }
    
    // Create the draft
    const draft = await client.createDraft(validatedArgs);
    
    // Format successful response
    const responseText = `✅ Email draft created successfully!

📧 Draft Details:
• ID: ${draft.id}
• Subject: "${draft.subject}"
• Body Preview: ${draft.bodyPreview || draft.body.substring(0, 100) + '...'}
• Recipients: ${draft.toRecipients?.length || 0} TO, ${draft.ccRecipients?.length || 0} CC, ${draft.bccRecipients?.length || 0} BCC
• Importance: ${draft.importance || 'normal'}
• Created: ${draft.createdDateTime ? new Date(draft.createdDateTime).toLocaleString() : 'N/A'}

The draft has been saved in your Outlook drafts folder and is ready for review or further editing.

🔒 Security Note: This draft has NOT been sent automatically. Email sending is explicitly blocked for security.`;

    return {
      content: [
        {
          type: 'text',
          text: responseText
        }
      ]
    };
    
  } catch (error) {
    console.error('[CreateDraft] Error creating draft:', error);
    
    let errorMessage = 'Failed to create email draft';
    if (error instanceof z.ZodError) {
      const issues = error.issues.map(issue => `${issue.path.join('.')}: ${issue.message}`);
      errorMessage = `Validation error: ${issues.join(', ')}`;
    } else if (error instanceof Error) {
      errorMessage = error.message;
    }
    
    return {
      content: [
        {
          type: 'text',
          text: `❌ Error creating email draft: ${errorMessage}`
        }
      ],
      isError: true
    };
  }
}
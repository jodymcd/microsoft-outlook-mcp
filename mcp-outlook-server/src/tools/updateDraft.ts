import { z } from 'zod';
import { MuleSoftClient } from '../client/mulesoftClient.js';
import { ToolResult } from '../types/index.js';
import { updateDraftRequestSchema, draftIdSchema } from '../schemas/draftSchemas.js';

// Tool schema for updating email drafts
export const updateDraftToolSchema = {
  name: 'outlook_update_draft',
  description: 'Update an existing email draft in Microsoft Outlook. You can modify any aspect of the draft including subject, body, and recipients.',
  inputSchema: {
    type: 'object',
    properties: {
      id: {
        type: 'string',
        description: 'The unique ID of the email draft to update'
      },
      subject: {
        type: 'string',
        description: 'New email subject line (optional)',
        maxLength: 255
      },
      body: {
        type: 'string',
        description: 'New email body content (supports HTML) (optional)',
        maxLength: 1000000
      },
      toRecipients: {
        type: 'array',
        description: 'New primary recipients list (optional)',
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
        }
      },
      ccRecipients: {
        type: 'array',
        description: 'New CC recipients list (optional)',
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
        }
      },
      bccRecipients: {
        type: 'array',
        description: 'New BCC recipients list (optional)',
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
        }
      },
      importance: {
        type: 'string',
        description: 'New email importance level (optional)',
        enum: ['low', 'normal', 'high']
      }
    },
    required: ['id']
  }
};

export async function updateDraftTool(
  client: MuleSoftClient,
  args: unknown
): Promise<ToolResult> {
  try {
    console.log('[UpdateDraft] Processing update draft request');
    
    // Parse and validate input arguments
    const input = z.object({
      id: draftIdSchema,
      ...updateDraftRequestSchema.omit({ id: true }).shape
    }).parse(args);
    
    const { id, ...updates } = input;
    
    // Security check: ensure no send-related operations
    if (JSON.stringify(updates).toLowerCase().includes('send')) {
      throw new Error('Send operations are not allowed. This tool only updates drafts.');
    }
    
    // Validate that at least one field is being updated
    const hasUpdates = Object.values(updates).some(value => value !== undefined);
    if (!hasUpdates) {
      throw new Error('At least one field must be provided for update');
    }
    
    // Update the draft
    const updatedDraft = await client.updateDraft(id, updates);
    
    // Create a summary of what was changed
    const changes: string[] = [];
    if (updates.subject !== undefined) changes.push(`Subject: "${updates.subject}"`);
    if (updates.body !== undefined) changes.push(`Body content (${updates.body.length} characters)`);
    if (updates.toRecipients !== undefined) changes.push(`TO recipients (${updates.toRecipients.length})`);
    if (updates.ccRecipients !== undefined) changes.push(`CC recipients (${updates.ccRecipients.length})`);
    if (updates.bccRecipients !== undefined) changes.push(`BCC recipients (${updates.bccRecipients.length})`);
    if (updates.importance !== undefined) changes.push(`Importance: ${updates.importance}`);
    
    const responseText = `✅ Email draft updated successfully!

📧 Updated Draft Details:
• ID: ${updatedDraft.id}
• Subject: "${updatedDraft.subject}"
• Body Preview: ${updatedDraft.bodyPreview || updatedDraft.body.substring(0, 100) + '...'}
• Recipients: ${updatedDraft.toRecipients?.length || 0} TO, ${updatedDraft.ccRecipients?.length || 0} CC, ${updatedDraft.bccRecipients?.length || 0} BCC
• Importance: ${updatedDraft.importance || 'normal'}
• Last Modified: ${updatedDraft.lastModifiedDateTime ? new Date(updatedDraft.lastModifiedDateTime).toLocaleString() : 'N/A'}

🔄 Changes Made:
${changes.map(change => `• ${change}`).join('\n')}

The draft has been updated and saved in your Outlook drafts folder.

💡 Next actions:
• Use outlook_get_draft to view the complete updated draft
• Use outlook_update_draft again to make further changes
• Use outlook_delete_draft to remove the draft if no longer needed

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
    console.error('[UpdateDraft] Error updating draft:', error);
    
    let errorMessage = 'Failed to update email draft';
    if (error instanceof z.ZodError) {
      const issues = error.issues.map(issue => `${issue.path.join('.')}: ${issue.message}`);
      errorMessage = `Validation error: ${issues.join(', ')}`;
    } else if (error instanceof Error) {
      errorMessage = error.message;
      
      // Handle specific error cases
      if (errorMessage.includes('404') || errorMessage.includes('not found')) {
        errorMessage = 'Draft not found. The draft may have been deleted or the ID is incorrect.';
      } else if (errorMessage.includes('403') || errorMessage.includes('forbidden')) {
        errorMessage = 'Access denied. You may not have permission to modify this draft.';
      }
    }
    
    return {
      content: [
        {
          type: 'text',
          text: `❌ Error updating email draft: ${errorMessage}`
        }
      ],
      isError: true
    };
  }
}
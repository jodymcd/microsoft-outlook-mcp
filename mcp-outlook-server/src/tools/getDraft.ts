import { z } from 'zod';
import { MuleSoftClient } from '../client/mulesoftClient.js';
import { ToolResult } from '../types/index.js';
import { draftIdSchema } from '../schemas/draftSchemas.js';

// Tool schema for getting a specific email draft
export const getDraftToolSchema = {
  name: 'outlook_get_draft',
  description: 'Retrieve the full details of a specific email draft by its ID. Returns complete draft information including body content.',
  inputSchema: {
    type: 'object',
    properties: {
      id: {
        type: 'string',
        description: 'The unique ID of the email draft to retrieve'
      }
    },
    required: ['id']
  }
};

export async function getDraftTool(
  client: MuleSoftClient,
  args: unknown
): Promise<ToolResult> {
  try {
    console.log('[GetDraft] Processing get draft request');
    
    // Validate input arguments
    const parsedArgs = z.object({ id: draftIdSchema }).parse(args);
    const draftId = parsedArgs.id;
    
    // Get draft from MuleSoft API
    const draft = await client.getDraft(draftId);
    
    // Format recipients for display
    const formatRecipients = (recipients: any[] | undefined, label: string) => {
      if (!recipients || recipients.length === 0) return '';
      
      const recipientList = recipients.map(r => {
        return r.name ? `${r.name} <${r.email}>` : r.email;
      }).join(', ');
      
      return `• ${label}: ${recipientList}\n`;
    };
    
    // Format the body content (truncate if very long)
    const bodyContent = draft.body || '';
    const isHtml = bodyContent.includes('<') && bodyContent.includes('>');
    const displayBody = bodyContent.length > 2000 
      ? bodyContent.substring(0, 2000) + '\n\n[Content truncated - full email body is longer]'
      : bodyContent;
    
    const responseText = `📧 Email Draft Details

📋 Basic Information:
• ID: ${draft.id}
• Subject: "${draft.subject || '(No Subject)'}"
• Importance: ${draft.importance || 'normal'}
• Created: ${draft.createdDateTime ? new Date(draft.createdDateTime).toLocaleString() : 'Unknown'}
• Modified: ${draft.lastModifiedDateTime ? new Date(draft.lastModifiedDateTime).toLocaleString() : 'Unknown'}
• Status: ${draft.isDraft ? '📝 Draft' : '❓ Unknown'}

👥 Recipients:
${formatRecipients(draft.toRecipients, 'TO')}${formatRecipients(draft.ccRecipients, 'CC')}${formatRecipients(draft.bccRecipients, 'BCC')}${!draft.toRecipients?.length && !draft.ccRecipients?.length && !draft.bccRecipients?.length ? '• No recipients specified\n' : ''}

💬 Body Content (${isHtml ? 'HTML format' : 'Plain text'}):
${displayBody || '(No content)'}

${draft.bodyPreview ? `📄 Preview: ${draft.bodyPreview}` : ''}

💡 Actions available:
• Use outlook_update_draft to modify this draft
• Use outlook_delete_draft to remove this draft
• 🔒 Note: Sending emails is not available for security reasons`;

    return {
      content: [
        {
          type: 'text',
          text: responseText
        }
      ]
    };
    
  } catch (error) {
    console.error('[GetDraft] Error getting draft:', error);
    
    let errorMessage = 'Failed to retrieve email draft';
    if (error instanceof z.ZodError) {
      const issues = error.issues.map(issue => `${issue.path.join('.')}: ${issue.message}`);
      errorMessage = `Validation error: ${issues.join(', ')}`;
    } else if (error instanceof Error) {
      errorMessage = error.message;
      
      // Handle specific error cases
      if (errorMessage.includes('404') || errorMessage.includes('not found')) {
        errorMessage = 'Draft not found. The draft may have been deleted or the ID is incorrect.';
      } else if (errorMessage.includes('403') || errorMessage.includes('forbidden')) {
        errorMessage = 'Access denied. You may not have permission to access this draft.';
      }
    }
    
    return {
      content: [
        {
          type: 'text',
          text: `❌ Error retrieving email draft: ${errorMessage}`
        }
      ],
      isError: true
    };
  }
}
import { z } from 'zod';
import { MuleSoftClient } from '../client/mulesoftClient.js';
import { ToolResult } from '../types/index.js';
import { listDraftsOptionsSchema } from '../schemas/draftSchemas.js';

// Tool schema for listing email drafts
export const listDraftsToolSchema = {
  name: 'outlook_list_drafts',
  description: 'List all email drafts in Microsoft Outlook. Returns a summary of each draft with basic details.',
  inputSchema: {
    type: 'object',
    properties: {
      limit: {
        type: 'number',
        description: 'Maximum number of drafts to return (1-100)',
        minimum: 1,
        maximum: 100,
        default: 25
      },
      offset: {
        type: 'number',
        description: 'Number of drafts to skip (for pagination)',
        minimum: 0,
        default: 0
      }
    }
  }
};

export async function listDraftsTool(
  client: MuleSoftClient,
  args: unknown
): Promise<ToolResult> {
  try {
    console.log('[ListDrafts] Processing list drafts request');
    
    // Validate input arguments
    const validatedArgs = listDraftsOptionsSchema.parse(args || {});
    
    // Get drafts from MuleSoft API
    const response = await client.listDrafts(validatedArgs);
    
    if (response.drafts.length === 0) {
      return {
        content: [
          {
            type: 'text',
            text: '📭 No email drafts found.\n\nYour drafts folder is empty. Use the create_draft tool to create a new email draft.'
          }
        ]
      };
    }
    
    // Format draft list
    const draftsList = response.drafts.map((draft, index) => {
      const recipientCount = (draft.toRecipients?.length || 0) + 
                           (draft.ccRecipients?.length || 0) + 
                           (draft.bccRecipients?.length || 0);
      
      const createdDate = draft.createdDateTime 
        ? new Date(draft.createdDateTime).toLocaleDateString()
        : 'Unknown';
      
      const recipients = draft.toRecipients?.length 
        ? draft.toRecipients.map(r => r.name || r.email).join(', ')
        : 'No recipients';
      
      return `${index + 1}. 📧 "${draft.subject || '(No Subject)'}"
   • ID: ${draft.id}
   • To: ${recipients}
   • Recipients: ${recipientCount} total
   • Preview: ${draft.bodyPreview || 'No preview available'}
   • Created: ${createdDate}
   • Importance: ${draft.importance || 'normal'}`;
    }).join('\n\n');
    
    const responseText = `📋 Email Drafts (${response.count} found)

${draftsList}

${response.hasMore ? '📄 More drafts available. Use offset parameter to load more.' : ''}

💡 Use outlook_get_draft with the ID to view full details of any draft.
✏️ Use outlook_update_draft to modify a draft.
🗑️ Use outlook_delete_draft to remove a draft.`;

    return {
      content: [
        {
          type: 'text',
          text: responseText
        }
      ]
    };
    
  } catch (error) {
    console.error('[ListDrafts] Error listing drafts:', error);
    
    let errorMessage = 'Failed to list email drafts';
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
          text: `❌ Error listing email drafts: ${errorMessage}`
        }
      ],
      isError: true
    };
  }
}
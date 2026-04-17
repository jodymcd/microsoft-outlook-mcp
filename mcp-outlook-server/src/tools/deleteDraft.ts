import { z } from 'zod';
import { MuleSoftClient } from '../client/mulesoftClient.js';
import { ToolResult } from '../types/index.js';
import { draftIdSchema } from '../schemas/draftSchemas.js';

// Tool schema for deleting email drafts
export const deleteDraftToolSchema = {
  name: 'outlook_delete_draft',
  description: 'Delete an email draft from Microsoft Outlook. This action is permanent and cannot be undone.',
  inputSchema: {
    type: 'object',
    properties: {
      id: {
        type: 'string',
        description: 'The unique ID of the email draft to delete'
      }
    },
    required: ['id']
  }
};

export async function deleteDraftTool(
  client: MuleSoftClient,
  args: unknown
): Promise<ToolResult> {
  try {
    console.log('[DeleteDraft] Processing delete draft request');
    
    // Validate input arguments
    const parsedArgs = z.object({ id: draftIdSchema }).parse(args);
    const draftId = parsedArgs.id;
    
    // First, try to get the draft to show what we're deleting
    let draftInfo = '';
    try {
      const draft = await client.getDraft(draftId);
      draftInfo = `• Subject: "${draft.subject || '(No Subject)'}"
• Recipients: ${draft.toRecipients?.length || 0} TO, ${draft.ccRecipients?.length || 0} CC, ${draft.bccRecipients?.length || 0} BCC
• Created: ${draft.createdDateTime ? new Date(draft.createdDateTime).toLocaleString() : 'Unknown'}`;
    } catch (error) {
      // If we can't get draft info, continue with deletion anyway
      console.log('[DeleteDraft] Could not retrieve draft info before deletion:', error);
      draftInfo = '• Draft information could not be retrieved';
    }
    
    // Delete the draft
    await client.deleteDraft(draftId);
    
    const responseText = `✅ Email draft deleted successfully!

🗑️ Deleted Draft:
• ID: ${draftId}
${draftInfo}

The draft has been permanently removed from your Outlook drafts folder.

⚠️ Important: This action cannot be undone. The draft and all its content have been permanently deleted.

💡 Next actions:
• Use outlook_list_drafts to see your remaining drafts
• Use outlook_create_draft to create a new draft if needed`;

    return {
      content: [
        {
          type: 'text',
          text: responseText
        }
      ]
    };
    
  } catch (error) {
    console.error('[DeleteDraft] Error deleting draft:', error);
    
    let errorMessage = 'Failed to delete email draft';
    if (error instanceof z.ZodError) {
      const issues = error.issues.map(issue => `${issue.path.join('.')}: ${issue.message}`);
      errorMessage = `Validation error: ${issues.join(', ')}`;
    } else if (error instanceof Error) {
      errorMessage = error.message;
      
      // Handle specific error cases
      if (errorMessage.includes('404') || errorMessage.includes('not found')) {
        errorMessage = 'Draft not found. The draft may have already been deleted or the ID is incorrect.';
      } else if (errorMessage.includes('403') || errorMessage.includes('forbidden')) {
        errorMessage = 'Access denied. You may not have permission to delete this draft.';
      }
    }
    
    return {
      content: [
        {
          type: 'text',
          text: `❌ Error deleting email draft: ${errorMessage}`
        }
      ],
      isError: true
    };
  }
}
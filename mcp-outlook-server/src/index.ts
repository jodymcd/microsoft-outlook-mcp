#!/usr/bin/env node

import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { 
  CallToolRequestSchema,
  ErrorCode,
  ListToolsRequestSchema,
  McpError
} from '@modelcontextprotocol/sdk/types.js';
import * as dotenv from 'dotenv';

import { MuleSoftClient } from './client/mulesoftClient.js';
import { ServerConfig } from './types/index.js';
import { validateMcpSecurity, SecurityViolationError } from './security/securityValidator.js';

// Import tool handlers and schemas
import { createDraftTool, createDraftToolSchema } from './tools/createDraft.js';
import { listDraftsTool, listDraftsToolSchema } from './tools/listDrafts.js';
import { getDraftTool, getDraftToolSchema } from './tools/getDraft.js';
import { updateDraftTool, updateDraftToolSchema } from './tools/updateDraft.js';
import { deleteDraftTool, deleteDraftToolSchema } from './tools/deleteDraft.js';

// Load environment variables
dotenv.config();

class OutlookMcpServer {
  private server: Server;
  private client: MuleSoftClient;
  private config: ServerConfig;

  constructor() {
    this.config = this.loadConfig();
    this.client = new MuleSoftClient(this.config.mulesoft);
    this.server = new Server(
      {
        name: this.config.serverName,
        version: this.config.serverVersion
      },
      {
        capabilities: {
          tools: {}
        }
      }
    );

    this.setupErrorHandling();
    this.setupToolHandlers();
    
    console.log(`[${this.config.serverName}] Server initialized`);
  }

  private loadConfig(): ServerConfig {
    const requiredEnvVars = ['MULESOFT_API_URL', 'MULESOFT_API_KEY'];
    const missing = requiredEnvVars.filter(env => !process.env[env]);
    
    if (missing.length > 0) {
      throw new Error(`Missing required environment variables: ${missing.join(', ')}`);
    }

    return {
      serverName: process.env.SERVER_NAME || 'outlook-mcp-server',
      serverVersion: process.env.SERVER_VERSION || '1.0.0',
      mulesoft: {
        baseUrl: process.env.MULESOFT_API_URL!,
        apiKey: process.env.MULESOFT_API_KEY!,
        timeout: parseInt(process.env.MULESOFT_TIMEOUT || '30000'),
        retries: parseInt(process.env.MULESOFT_RETRIES || '3')
      },
      logging: {
        level: process.env.LOG_LEVEL || 'INFO'
      }
    };
  }

  private setupErrorHandling(): void {
    process.on('SIGINT', async () => {
      console.log(`[${this.config.serverName}] Received SIGINT, shutting down gracefully...`);
      await this.server.close();
      process.exit(0);
    });

    process.on('SIGTERM', async () => {
      console.log(`[${this.config.serverName}] Received SIGTERM, shutting down gracefully...`);
      await this.server.close();
      process.exit(0);
    });

    process.on('uncaughtException', (error) => {
      console.error(`[${this.config.serverName}] Uncaught exception:`, error);
      process.exit(1);
    });

    process.on('unhandledRejection', (reason, promise) => {
      console.error(`[${this.config.serverName}] Unhandled rejection at:`, promise, 'reason:', reason);
      process.exit(1);
    });
  }

  private setupToolHandlers(): void {
    // List available tools
    this.server.setRequestHandler(ListToolsRequestSchema, async () => {
      console.log(`[${this.config.serverName}] Listing available tools`);
      
      return {
        tools: [
          createDraftToolSchema,
          listDraftsToolSchema,
          getDraftToolSchema,
          updateDraftToolSchema,
          deleteDraftToolSchema
        ]
      };
    });

    // Handle tool calls
    this.server.setRequestHandler(CallToolRequestSchema, async (request) => {
      const { name, arguments: args } = request.params;
      
      console.log(`[${this.config.serverName}] Tool called: ${name}`);

      // Comprehensive security validation
      try {
        validateMcpSecurity(name, args);
      } catch (error) {
        if (error instanceof SecurityViolationError) {
          console.error(`[${this.config.serverName}] Security violation:`, error.message);
          throw new McpError(
            ErrorCode.InvalidRequest,
            `Security violation: ${error.message}`
          );
        }
        throw error;
      }

      // Verify MuleSoft API connectivity before processing tools
      try {
        const isHealthy = await this.client.healthCheck();
        if (!isHealthy) {
          throw new McpError(
            ErrorCode.InternalError,
            'MuleSoft API is not accessible. Please check the service status and configuration.'
          );
        }
      } catch (error) {
        console.error(`[${this.config.serverName}] Health check failed:`, error);
        throw new McpError(
          ErrorCode.InternalError,
          'Unable to connect to MuleSoft API. Please verify the service is running and accessible.'
        );
      }

      // Route to appropriate tool handler
      try {
        switch (name) {
          case 'outlook_create_draft':
            return await createDraftTool(this.client, args);

          case 'outlook_list_drafts':
            return await listDraftsTool(this.client, args);

          case 'outlook_get_draft':
            return await getDraftTool(this.client, args);

          case 'outlook_update_draft':
            return await updateDraftTool(this.client, args);

          case 'outlook_delete_draft':
            return await deleteDraftTool(this.client, args);

          default:
            throw new McpError(
              ErrorCode.MethodNotFound,
              `Unknown tool: ${name}`
            );
        }
      } catch (error) {
        console.error(`[${this.config.serverName}] Tool error:`, error);
        
        if (error instanceof McpError) {
          throw error;
        }
        
        // Convert other errors to MCP errors
        throw new McpError(
          ErrorCode.InternalError,
          error instanceof Error ? error.message : 'Unknown error occurred'
        );
      }
    });
  }

  async run(): Promise<void> {
    console.log(`[${this.config.serverName}] Starting server...`);
    console.log(`[${this.config.serverName}] MuleSoft API: ${this.config.mulesoft.baseUrl}`);
    
    const transport = new StdioServerTransport();
    await this.server.connect(transport);
    
    console.log(`[${this.config.serverName}] Server running on stdio transport`);
    console.log(`[${this.config.serverName}] Available tools: outlook_create_draft, outlook_list_drafts, outlook_get_draft, outlook_update_draft, outlook_delete_draft`);
    console.log(`[${this.config.serverName}] 🔒 Security: Email sending is explicitly blocked`);
  }
}

// Main execution
async function main() {
  try {
    const server = new OutlookMcpServer();
    await server.run();
  } catch (error) {
    console.error('Failed to start MCP server:', error);
    process.exit(1);
  }
}

// Only run if this file is executed directly
if (import.meta.url === `file://${process.argv[1]}`) {
  main().catch(console.error);
}

export { OutlookMcpServer };
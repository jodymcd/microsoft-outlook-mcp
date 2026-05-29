import axios, { AxiosInstance, AxiosError, AxiosResponse } from 'axios';
import { MuleSoftConfig, EmailDraft, DraftListResponse, MuleSoftApiError } from '../types/index.js';
import { 
  CreateDraftRequest, 
  UpdateDraftRequest, 
  ListDraftsOptions,
  createDraftRequestSchema,
  updateDraftRequestSchema,
  listDraftsOptionsSchema,
  draftIdSchema,
  emailDraftResponseSchema,
  draftListResponseSchema,
  validateNoSendParameters
} from '../schemas/draftSchemas.js';

export class MuleSoftClient {
  private client: AxiosInstance;
  private config: MuleSoftConfig;

  constructor(config: MuleSoftConfig) {
    this.config = config;
    this.client = axios.create({
      baseURL: config.baseUrl,
      timeout: config.timeout || 30000,
      headers: {
        'Content-Type': 'application/json',
        'X-API-Key': config.apiKey,
        'User-Agent': 'MCP-Outlook-Server/1.0.0'
      }
    });

    this.setupInterceptors();
  }

  private setupInterceptors(): void {
    // Request interceptor for logging and validation
    this.client.interceptors.request.use(
      (config) => {
        console.log(`[MuleSoft] ${config.method?.toUpperCase()} ${config.url}`);
        
        // Additional security check for send operations
        if (config.url?.includes('send') || config.data) {
          try {
            validateNoSendParameters(config.data);
          } catch (error) {
            throw new Error(`Security violation: ${error}`);
          }
        }
        
        return config;
      },
      (error) => {
        console.error('[MuleSoft] Request error:', error);
        return Promise.reject(error);
      }
    );

    // Response interceptor for error handling
    this.client.interceptors.response.use(
      (response: AxiosResponse) => {
        console.log(`[MuleSoft] Response ${response.status} from ${response.config.url}`);
        return response;
      },
      (error: AxiosError) => {
        return this.handleError(error);
      }
    );
  }

  private async handleError(error: AxiosError): Promise<never> {
    console.error('[MuleSoft] API Error:', error.message);

    if (error.response) {
      const status = error.response.status;
      const data = error.response.data as MuleSoftApiError;
      
      let message = `MuleSoft API error (${status})`;
      if (data?.message) {
        message = data.message;
      } else if (data?.error) {
        message = data.error;
      }

      // Handle specific error cases
      switch (status) {
        case 401:
          throw new Error(`Authentication failed: ${message}`);
        case 403:
          throw new Error(`Access forbidden: ${message}`);
        case 404:
          throw new Error(`Resource not found: ${message}`);
        case 429:
          throw new Error(`Rate limit exceeded: ${message}`);
        case 500:
          throw new Error(`Server error: ${message}`);
        default:
          throw new Error(`HTTP ${status}: ${message}`);
      }
    } else if (error.request) {
      throw new Error('Network error: Unable to connect to MuleSoft API');
    } else {
      throw new Error(`Request setup error: ${error.message}`);
    }
  }

  async createDraft(draft: CreateDraftRequest): Promise<EmailDraft> {
    console.log('[MuleSoft] Creating email draft');
    
    // Validate input
    const validatedDraft = createDraftRequestSchema.parse(draft);
    
    // Security check
    validateNoSendParameters(validatedDraft);
    
    try {
      const response = await this.client.post('/drafts', validatedDraft);
      const result = emailDraftResponseSchema.parse(response.data);
      
      console.log(`[MuleSoft] Draft created successfully with ID: ${result.id}`);
      return result;
    } catch (error) {
      console.error('[MuleSoft] Failed to create draft:', error);
      throw error;
    }
  }

  async listDrafts(options: ListDraftsOptions = {}): Promise<DraftListResponse> {
    console.log('[MuleSoft] Listing email drafts');
    
    // Validate options
    const validatedOptions = listDraftsOptionsSchema.parse(options);
    
    try {
      const params = new URLSearchParams();
      if (validatedOptions.limit) {
        params.append('$top', validatedOptions.limit.toString());
      }
      if (validatedOptions.offset) {
        params.append('$skip', validatedOptions.offset.toString());
      }

      const response = await this.client.get(`/drafts?${params.toString()}`);
      const result = draftListResponseSchema.parse(response.data);
      
      console.log(`[MuleSoft] Retrieved ${result.count} drafts`);
      return result;
    } catch (error) {
      console.error('[MuleSoft] Failed to list drafts:', error);
      throw error;
    }
  }

  async getDraft(id: string): Promise<EmailDraft> {
    console.log(`[MuleSoft] Getting draft with ID: ${id}`);
    
    // Validate ID
    const validatedId = draftIdSchema.parse(id);
    
    try {
      const response = await this.client.get(`/drafts/${encodeURIComponent(validatedId)}`);
      const result = emailDraftResponseSchema.parse(response.data);
      
      console.log(`[MuleSoft] Retrieved draft: ${result.subject}`);
      return result;
    } catch (error) {
      console.error(`[MuleSoft] Failed to get draft ${id}:`, error);
      throw error;
    }
  }

  async updateDraft(id: string, updates: UpdateDraftRequest): Promise<EmailDraft> {
    console.log(`[MuleSoft] Updating draft with ID: ${id}`);
    
    // Validate inputs
    const validatedId = draftIdSchema.parse(id);
    const validatedUpdates = updateDraftRequestSchema.parse(updates);
    
    // Security check
    validateNoSendParameters(validatedUpdates);
    
    try {
      const response = await this.client.put(`/drafts/${encodeURIComponent(validatedId)}`, validatedUpdates);
      const result = emailDraftResponseSchema.parse(response.data);
      
      console.log(`[MuleSoft] Draft updated successfully: ${result.subject}`);
      return result;
    } catch (error) {
      console.error(`[MuleSoft] Failed to update draft ${id}:`, error);
      throw error;
    }
  }

  async deleteDraft(id: string): Promise<void> {
    console.log(`[MuleSoft] Deleting draft with ID: ${id}`);
    
    // Validate ID
    const validatedId = draftIdSchema.parse(id);
    
    try {
      await this.client.delete(`/drafts/${encodeURIComponent(validatedId)}`);
      console.log(`[MuleSoft] Draft deleted successfully: ${id}`);
    } catch (error) {
      console.error(`[MuleSoft] Failed to delete draft ${id}:`, error);
      throw error;
    }
  }

  async healthCheck(): Promise<boolean> {
    try {
      const response = await this.client.get('/health');
      return response.status === 200;
    } catch (error) {
      console.error('[MuleSoft] Health check failed:', error);
      return false;
    }
  }
}
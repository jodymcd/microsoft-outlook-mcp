#!/usr/bin/env node

/**
 * Simple integration test script for MCP Outlook Server
 * This script tests the basic functionality without requiring full MCP client setup
 */

import { spawn } from 'child_process';
import { writeFileSync, readFileSync } from 'fs';
import { join, dirname } from 'path';
import { fileURLToPath } from 'url';

const __dirname = dirname(fileURLToPath(import.meta.url));

// Test configuration
const TEST_CONFIG = {
  timeout: 10000, // 10 seconds timeout for each test
  serverStartTimeout: 5000 // 5 seconds to start server
};

// Test cases
const TEST_CASES = [
  {
    name: 'List Tools',
    request: {
      jsonrpc: '2.0',
      id: 1,
      method: 'tools/list'
    },
    expectedTools: [
      'outlook_create_draft',
      'outlook_list_drafts', 
      'outlook_get_draft',
      'outlook_update_draft',
      'outlook_delete_draft'
    ]
  },
  {
    name: 'Create Draft - Valid Request',
    request: {
      jsonrpc: '2.0',
      id: 2,
      method: 'tools/call',
      params: {
        name: 'outlook_create_draft',
        arguments: {
          subject: 'Test Draft from MCP',
          body: 'This is a test draft created via MCP server',
          toRecipients: [{ email: 'test@example.com', name: 'Test User' }],
          importance: 'normal'
        }
      }
    },
    expectSuccess: true
  },
  {
    name: 'List Drafts',
    request: {
      jsonrpc: '2.0',
      id: 3,
      method: 'tools/call',
      params: {
        name: 'outlook_list_drafts',
        arguments: {
          limit: 10
        }
      }
    },
    expectSuccess: true
  },
  {
    name: 'Security Test - Blocked Tool Name',
    request: {
      jsonrpc: '2.0',
      id: 4,
      method: 'tools/call',
      params: {
        name: 'outlook_send_draft',
        arguments: {
          id: 'test-id'
        }
      }
    },
    expectSuccess: false,
    expectedError: 'Security violation'
  },
  {
    name: 'Security Test - Blocked Parameters',
    request: {
      jsonrpc: '2.0',
      id: 5,
      method: 'tools/call',
      params: {
        name: 'outlook_create_draft',
        arguments: {
          subject: 'Test',
          body: 'Content',
          send: true // This should be blocked
        }
      }
    },
    expectSuccess: false,
    expectedError: 'Security violation'
  }
];

class MCPServerTester {
  constructor() {
    this.serverProcess = null;
    this.results = [];
  }

  async runTests() {
    console.log('🚀 Starting MCP Outlook Server Integration Tests\n');

    try {
      // Check if environment is configured
      await this.checkEnvironment();
      
      // Start MCP server
      await this.startServer();
      
      // Run test cases
      for (const testCase of TEST_CASES) {
        await this.runTestCase(testCase);
      }
      
      // Generate report
      this.generateReport();
      
    } catch (error) {
      console.error('❌ Test execution failed:', error.message);
      process.exit(1);
    } finally {
      // Cleanup
      await this.cleanup();
    }
  }

  async checkEnvironment() {
    console.log('🔍 Checking environment configuration...');
    
    try {
      const envContent = readFileSync(join(__dirname, '.env'), 'utf8');
      const hasApiUrl = envContent.includes('MULESOFT_API_URL=');
      const hasApiKey = envContent.includes('MULESOFT_API_KEY=');
      
      if (!hasApiUrl || !hasApiKey) {
        throw new Error('Missing required environment variables in .env file');
      }
      
      console.log('✅ Environment configuration found');
    } catch (error) {
      console.log('⚠️  Environment file not found, using defaults');
      
      // Create minimal .env for testing
      writeFileSync(join(__dirname, '.env'), `
MULESOFT_API_URL=http://localhost:8081/api
MULESOFT_API_KEY=test-api-key
SERVER_NAME=test-outlook-mcp-server
LOG_LEVEL=DEBUG
NODE_ENV=test
`);
    }
  }

  async startServer() {
    console.log('🔧 Starting MCP server...');
    
    return new Promise((resolve, reject) => {
      // Start the server process
      this.serverProcess = spawn('node', ['build/index.js'], {
        cwd: __dirname,
        stdio: ['pipe', 'pipe', 'pipe'],
        env: { ...process.env, NODE_ENV: 'test' }
      });

      let serverOutput = '';
      let errorOutput = '';

      this.serverProcess.stdout.on('data', (data) => {
        serverOutput += data.toString();
        console.log(`[SERVER] ${data.toString().trim()}`);
      });

      this.serverProcess.stderr.on('data', (data) => {
        errorOutput += data.toString();
        console.error(`[SERVER ERROR] ${data.toString().trim()}`);
      });

      this.serverProcess.on('error', (error) => {
        reject(new Error(`Failed to start server: ${error.message}`));
      });

      // Wait for server to start
      setTimeout(() => {
        if (serverOutput.includes('Server running on stdio transport')) {
          console.log('✅ MCP server started successfully');
          resolve();
        } else if (errorOutput) {
          reject(new Error(`Server failed to start: ${errorOutput}`));
        } else {
          console.log('⚠️  Server may be starting (no confirmation message yet)');
          resolve(); // Continue with tests anyway
        }
      }, TEST_CONFIG.serverStartTimeout);
    });
  }

  async runTestCase(testCase) {
    console.log(`\n📋 Running test: ${testCase.name}`);
    
    try {
      const result = await this.sendRequest(testCase.request);
      
      // Validate result
      const success = this.validateResponse(result, testCase);
      
      this.results.push({
        name: testCase.name,
        success,
        result,
        expected: testCase.expectSuccess !== false
      });
      
      if (success) {
        console.log(`✅ ${testCase.name} - PASSED`);
      } else {
        console.log(`❌ ${testCase.name} - FAILED`);
      }
      
    } catch (error) {
      console.log(`❌ ${testCase.name} - ERROR: ${error.message}`);
      this.results.push({
        name: testCase.name,
        success: false,
        error: error.message,
        expected: testCase.expectSuccess !== false
      });
    }
  }

  async sendRequest(request) {
    return new Promise((resolve, reject) => {
      if (!this.serverProcess) {
        reject(new Error('Server not running'));
        return;
      }

      const requestStr = JSON.stringify(request) + '\n';
      let responseData = '';
      
      const timeout = setTimeout(() => {
        reject(new Error('Request timeout'));
      }, TEST_CONFIG.timeout);

      const dataHandler = (data) => {
        responseData += data.toString();
        
        // Check if we have a complete JSON response
        try {
          const response = JSON.parse(responseData.trim());
          clearTimeout(timeout);
          this.serverProcess.stdout.removeListener('data', dataHandler);
          resolve(response);
        } catch (e) {
          // Not complete JSON yet, continue collecting data
        }
      };

      this.serverProcess.stdout.on('data', dataHandler);
      this.serverProcess.stdin.write(requestStr);
    });
  }

  validateResponse(response, testCase) {
    if (testCase.name === 'List Tools') {
      // Validate tools list
      if (!response.result || !response.result.tools) {
        console.log('  ❌ No tools in response');
        return false;
      }
      
      const toolNames = response.result.tools.map(t => t.name);
      const missingTools = testCase.expectedTools.filter(t => !toolNames.includes(t));
      
      if (missingTools.length > 0) {
        console.log(`  ❌ Missing tools: ${missingTools.join(', ')}`);
        return false;
      }
      
      console.log(`  ✅ Found all expected tools: ${toolNames.join(', ')}`);
      return true;
    }
    
    if (testCase.expectSuccess === false) {
      // Should be an error response
      if (response.error) {
        if (testCase.expectedError && !response.error.message.includes(testCase.expectedError)) {
          console.log(`  ❌ Expected error containing "${testCase.expectedError}", got: ${response.error.message}`);
          return false;
        }
        console.log(`  ✅ Got expected error: ${response.error.message}`);
        return true;
      } else {
        console.log('  ❌ Expected error response but got success');
        return false;
      }
    }
    
    // Should be success
    if (response.error) {
      console.log(`  ❌ Unexpected error: ${response.error.message}`);
      return false;
    }
    
    if (response.result) {
      console.log('  ✅ Got successful response');
      return true;
    }
    
    console.log('  ❌ No result in response');
    return false;
  }

  generateReport() {
    console.log('\n📊 Test Results Summary');
    console.log('========================');
    
    const passed = this.results.filter(r => r.success).length;
    const total = this.results.length;
    
    console.log(`Total Tests: ${total}`);
    console.log(`Passed: ${passed}`);
    console.log(`Failed: ${total - passed}`);
    console.log(`Success Rate: ${((passed / total) * 100).toFixed(1)}%`);
    
    console.log('\nDetailed Results:');
    this.results.forEach(result => {
      const status = result.success ? '✅ PASS' : '❌ FAIL';
      console.log(`  ${status} - ${result.name}`);
      if (!result.success && result.error) {
        console.log(`    Error: ${result.error}`);
      }
    });
    
    // Overall result
    if (passed === total) {
      console.log('\n🎉 All tests passed! The MCP server is working correctly.');
    } else {
      console.log('\n⚠️  Some tests failed. Please check the configuration and logs.');
    }
  }

  async cleanup() {
    console.log('\n🧹 Cleaning up...');
    
    if (this.serverProcess) {
      this.serverProcess.kill('SIGINT');
      
      // Wait for graceful shutdown
      await new Promise((resolve) => {
        this.serverProcess.on('exit', () => {
          console.log('✅ Server stopped');
          resolve();
        });
        
        // Force kill after 5 seconds
        setTimeout(() => {
          if (!this.serverProcess.killed) {
            this.serverProcess.kill('SIGKILL');
          }
          resolve();
        }, 5000);
      });
    }
  }
}

// Run tests if this file is executed directly
if (import.meta.url === `file://${process.argv[1]}`) {
  const tester = new MCPServerTester();
  tester.runTests().catch(console.error);
}

export { MCPServerTester };
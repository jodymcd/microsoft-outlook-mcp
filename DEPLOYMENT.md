# Deployment Guide

This guide covers deploying the MuleSoft + MCP Server solution for Outlook email draft management in both development and production environments.

## Prerequisites

- Java 8+ (for MuleSoft)
- Node.js 18+ (for MCP server)
- Anypoint Studio (for MuleSoft development)
- Azure AD tenant with admin access
- Maven 3.6+ (for MuleSoft builds)

## Azure AD Application Setup

### 1. Create Azure AD Application

1. Go to [Azure Portal](https://portal.azure.com) → Azure Active Directory → App registrations
2. Click "New registration"
3. Configure:
   - **Name**: `MuleSoft Outlook Integration`
   - **Supported account types**: `Accounts in this organizational directory only`
   - **Redirect URI**: 
     - Development: `http://localhost:8081/api/oauth/callback`
     - Production: `https://your-domain.com/api/oauth/callback`

### 2. Configure Application

1. **Application Settings:**
   - Copy Application (client) ID
   - Copy Directory (tenant) ID

2. **Client Secret:**
   - Go to "Certificates & secrets"
   - Create new client secret
   - Copy the secret value immediately (it won't be shown again)

3. **API Permissions:**
   - Go to "API permissions"
   - Add permission → Microsoft Graph → Delegated permissions
   - Add: `Mail.ReadWrite`, `offline_access`
   - Click "Grant admin consent"

4. **Authentication:**
   - Go to "Authentication"
   - Under "Advanced settings", enable "Allow public client flows": No
   - Under "Implicit grant and hybrid flows": Uncheck all options

## Development Deployment

### MuleSoft API Development Setup

1. **Clone and Configure:**
   ```bash
   cd mulesoft-outlook-api
   cp src/main/resources/secure.yaml.template src/main/resources/secure.yaml
   ```

2. **Update Configuration:**
   Edit `src/main/resources/secure.yaml`:
   ```yaml
   oauth:
     client:
       id: "your-azure-app-client-id"
       secret: "your-azure-app-client-secret"
     tenant:
       id: "your-azure-tenant-id"
   api:
     key: "your-secure-api-key-min-32-chars"
   ```

3. **Build and Run:**
   ```bash
   mvn clean package
   # Run in Anypoint Studio or with embedded runtime
   ```

### MCP Server Development Setup

1. **Configure Environment:**
   ```bash
   cd mcp-outlook-server
   cp .env.template .env
   ```

2. **Update Configuration:**
   Edit `.env`:
   ```
   MULESOFT_API_URL=http://localhost:8081/api
   MULESOFT_API_KEY=your-secure-api-key-min-32-chars
   SERVER_NAME=outlook-mcp-server-dev
   LOG_LEVEL=DEBUG
   NODE_ENV=development
   ```

3. **Install and Build:**
   ```bash
   npm install
   npm run build
   npm start
   ```

## Production Deployment

### MuleSoft API Production Deployment

#### Option 1: CloudHub Deployment

1. **Prepare for CloudHub:**
   ```bash
   mvn clean package
   ```

2. **Deploy to CloudHub:**
   - Upload JAR to Anypoint Platform
   - Configure environment variables:
     - `ENCRYPTION_KEY`: Your encryption key for secure properties
     - `env`: `prod`
   - Set runtime version: 4.4.x
   - Set memory allocation: 1GB+ recommended

3. **Configure Domain:**
   - Set custom domain if needed
   - Update Azure AD redirect URI to match

#### Option 2: On-Premises Deployment

1. **Prepare Runtime:**
   - Install Mule Runtime 4.4.x on server
   - Configure Mule as a service

2. **Deploy Application:**
   ```bash
   cp target/mulesoft-outlook-api-1.0.0-mule-application.jar $MULE_HOME/apps/
   ```

3. **Configure Properties:**
   - Set environment variables or update config files
   - Ensure secure properties are encrypted

### MCP Server Production Deployment

#### Docker Deployment

1. **Create Dockerfile:**
   ```dockerfile
   FROM node:18-alpine

   WORKDIR /app

   COPY package*.json ./
   RUN npm ci --only=production

   COPY . .
   RUN npm run build

   USER node

   CMD ["npm", "start"]
   ```

2. **Build and Deploy:**
   ```bash
   docker build -t mcp-outlook-server .
   docker run -d \
     --name mcp-outlook-server \
     -e MULESOFT_API_URL=https://your-mulesoft-api.com/api \
     -e MULESOFT_API_KEY=your-secure-api-key \
     -e LOG_LEVEL=INFO \
     -e NODE_ENV=production \
     mcp-outlook-server
   ```

#### PM2 Deployment

1. **Install PM2:**
   ```bash
   npm install -g pm2
   ```

2. **Create Ecosystem File:**
   ```javascript
   // ecosystem.config.js
   module.exports = {
     apps: [{
       name: 'mcp-outlook-server',
       script: 'build/index.js',
       instances: 1,
       autorestart: true,
       watch: false,
       max_memory_restart: '1G',
       env: {
         NODE_ENV: 'production',
         MULESOFT_API_URL: 'https://your-mulesoft-api.com/api',
         MULESOFT_API_KEY: 'your-secure-api-key',
         LOG_LEVEL: 'INFO'
       }
     }]
   };
   ```

3. **Deploy:**
   ```bash
   pm2 start ecosystem.config.js
   pm2 save
   pm2 startup
   ```

#### Systemd Service

1. **Create Service File:**
   ```ini
   # /etc/systemd/system/mcp-outlook-server.service
   [Unit]
   Description=MCP Outlook Server
   After=network.target

   [Service]
   Type=simple
   User=mcpuser
   WorkingDirectory=/opt/mcp-outlook-server
   ExecStart=/usr/bin/node build/index.js
   Restart=on-failure
   RestartSec=5s
   Environment=NODE_ENV=production
   Environment=MULESOFT_API_URL=https://your-mulesoft-api.com/api
   Environment=MULESOFT_API_KEY=your-secure-api-key
   Environment=LOG_LEVEL=INFO

   [Install]
   WantedBy=multi-user.target
   ```

2. **Enable and Start:**
   ```bash
   sudo systemctl daemon-reload
   sudo systemctl enable mcp-outlook-server
   sudo systemctl start mcp-outlook-server
   ```

## Configuration Management

### Environment Variables

#### MuleSoft API
| Variable | Description | Default | Required |
|----------|-------------|---------|----------|
| `env` | Environment (dev/prod) | dev | No |
| `ENCRYPTION_KEY` | Secure properties key | - | Yes (prod) |
| `http.port` | HTTP listener port | 8081 | No |

#### MCP Server
| Variable | Description | Default | Required |
|----------|-------------|---------|----------|
| `MULESOFT_API_URL` | MuleSoft API base URL | - | Yes |
| `MULESOFT_API_KEY` | API key for authentication | - | Yes |
| `SERVER_NAME` | MCP server name | outlook-mcp-server | No |
| `SERVER_VERSION` | MCP server version | 1.0.0 | No |
| `LOG_LEVEL` | Logging level | INFO | No |
| `NODE_ENV` | Node environment | development | No |

### Security Best Practices

#### Secrets Management
- Use Azure Key Vault for production secrets
- Rotate API keys regularly (quarterly recommended)
- Use different API keys per environment
- Never commit secrets to version control

#### Network Security
- Use HTTPS in production
- Implement proper firewall rules
- Use VPN for internal communications
- Enable CORS only for required origins

#### Authentication & Authorization
- Use separate Azure AD apps per environment
- Implement proper scope restrictions
- Monitor authentication logs
- Set up alerts for failed authentication

## Monitoring & Logging

### MuleSoft Monitoring

1. **CloudHub Monitoring:**
   - Enable application logs
   - Set up log levels appropriately
   - Configure alerts for errors

2. **On-Premises Monitoring:**
   - Configure log aggregation (ELK stack)
   - Set up health checks
   - Monitor JVM metrics

### MCP Server Monitoring

1. **Application Monitoring:**
   ```bash
   # PM2 monitoring
   pm2 monit

   # Systemd monitoring
   journalctl -u mcp-outlook-server -f
   ```

2. **Health Checks:**
   - Implement health check endpoint
   - Monitor MuleSoft API connectivity
   - Set up uptime monitoring

### Log Management

#### Centralized Logging
```yaml
# docker-compose.yml example
version: '3'
services:
  mcp-server:
    image: mcp-outlook-server
    logging:
      driver: "json-file"
      options:
        max-size: "10m"
        max-file: "3"
```

#### Log Levels by Environment
- **Development**: DEBUG
- **Staging**: INFO  
- **Production**: WARN

## Backup & Recovery

### Configuration Backup
- Backup secure configuration files
- Version control all configuration templates
- Document all environment-specific settings

### Disaster Recovery
- Maintain deployment runbooks
- Test recovery procedures quarterly
- Keep offline copies of critical configurations

## Scaling Considerations

### MuleSoft Scaling
- **CloudHub**: Use multiple workers for high availability
- **On-Premises**: Use clustering for load distribution
- **Rate Limiting**: Configure appropriate limits for Microsoft Graph API

### MCP Server Scaling
- Use load balancers for multiple instances
- Implement connection pooling
- Monitor memory usage and optimize as needed

## Troubleshooting

### Common Issues

#### OAuth Authentication Failures
```bash
# Check Azure AD configuration
# Verify redirect URI matches exactly
# Check client secret expiration
# Verify permissions are granted
```

#### API Connectivity Issues
```bash
# Test MuleSoft API health
curl -X GET https://your-api.com/api/health

# Test MCP server connectivity
# Check logs for connection errors
```

#### Performance Issues
```bash
# Monitor MuleSoft API response times
# Check Microsoft Graph API rate limits
# Monitor MCP server memory usage
```

## Maintenance

### Regular Maintenance Tasks

#### Weekly
- Review error logs
- Check API rate limiting metrics
- Verify OAuth token refresh

#### Monthly
- Update dependencies (security patches)
- Review access logs
- Performance optimization

#### Quarterly
- Rotate API keys
- Update documentation
- Disaster recovery testing
- Security audit

### Updates and Patches

1. **Test in development first**
2. **Backup current configuration**
3. **Deploy to staging for validation**
4. **Schedule production deployment**
5. **Monitor post-deployment**

## Security Checklist

- [ ] All secrets stored securely
- [ ] HTTPS enabled in production
- [ ] Proper CORS configuration
- [ ] API keys rotated regularly
- [ ] Security headers implemented
- [ ] Audit logging enabled
- [ ] Access controls implemented
- [ ] Network security configured
- [ ] Regular security updates applied
- [ ] Penetration testing completed

This deployment guide ensures a secure, scalable, and maintainable production deployment of the MuleSoft + MCP Server solution.
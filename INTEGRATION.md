# Outlook MCP Server Integration Guide

This guide explains how to integrate the Outlook MCP Server into your application.

## Table of Contents

1. [Overview](#overview)
2. [Prerequisites](#prerequisites)
3. [Microsoft App Registration](#microsoft-app-registration)
4. [Server Setup](#server-setup)
5. [OAuth Flow](#oauth-flow)
6. [MCP Tools](#mcp-tools)
7. [Frontend Integration](#frontend-integration)
8. [Cloudflare Workers Deployment](#cloudflare-workers-deployment)
9. [Testing](#testing)
10. [Troubleshooting](#troubleshooting)

## Overview

The Outlook MCP Server provides 6 tools for managing Microsoft Outlook emails:

1. **outlook_get_profile** - Get user profile information
2. **outlook_list_messages** - List emails from folders
3. **outlook_search_messages** - Search emails with queries
4. **outlook_get_recent_emails** - Get recent emails quickly
5. **outlook_fetch_message** - Fetch single email by ID
6. **outlook_fetch_messages_batch** - Fetch multiple emails efficiently

## Prerequisites

- Node.js 18 or higher
- Microsoft Azure account
- Frontend application (React, Vue, etc.)
- Basic understanding of OAuth 2.0

## Microsoft App Registration

### Step 1: Create Azure AD App

1. Go to [Azure Portal](https://portal.azure.com)
2. Navigate to **Azure Active Directory** > **App registrations**
3. Click **New registration**
4. Fill in the details:
   ```
   Name: Outlook MCP Server
   Supported account types: Accounts in any organizational directory and personal Microsoft accounts
   Redirect URI: Web - http://localhost:3003/oauth/callback
   ```
5. Click **Register**

### Step 2: Configure Application

1. Note the **Application (client) ID** - you'll need this
2. Note the **Directory (tenant) ID** - you'll need this
3. Go to **Certificates & secrets**
4. Click **New client secret**
5. Add description: `MCP Server Secret`
6. Set expiration (recommend 24 months)
7. Click **Add**
8. **Copy the secret value immediately** (shown only once)

### Step 3: Configure API Permissions

1. Go to **API permissions**
2. Click **Add a permission**
3. Select **Microsoft Graph**
4. Select **Delegated permissions**
5. Add these permissions:
   - `User.Read` (Sign in and read user profile)
   - `Mail.Read` (Read user mail)
   - `offline_access` (Maintain access to data you have given it access to)
6. Click **Add permissions**
7. Click **Grant admin consent** (if you have admin rights)

### Step 4: Configure Authentication

1. Go to **Authentication**
2. Under **Platform configurations**, ensure Web platform is added
3. Set Redirect URIs:
   - `http://localhost:3003/oauth/callback` (development)
   - `https://your-domain.com/oauth/callback` (production)
4. Under **Implicit grant and hybrid flows**, enable:
   - ID tokens (for authentication)
5. Under **Allow public client flows**, set to **No**
6. Save changes

## Server Setup

### 1. Clone and Install

```bash
cd /Users/reedvogt/Documents/GitHub/outlook-mcp-server
npm install
```

### 2. Configure Environment

Create a `.env` file:

```env
# Server Configuration
PORT=3003
NODE_ENV=development

# Microsoft OAuth Configuration
MICROSOFT_CLIENT_ID=your_application_client_id_here
MICROSOFT_CLIENT_SECRET=your_client_secret_here
MICROSOFT_TENANT_ID=common
MICROSOFT_REDIRECT_URI=http://localhost:3003/oauth/callback

# Frontend URL
FRONTEND_URL=http://localhost:5173

# MCP Server Configuration
MCP_SERVER_NAME=outlook-mcp-server
MCP_SERVER_VERSION=1.0.0
```

**Tenant ID Options:**
- `common` - Multi-tenant (personal + work accounts)
- `organizations` - Work/school accounts only
- `consumers` - Personal Microsoft accounts only
- `{tenant-id}` - Specific organization only

### 3. Start Server

**Development:**
```bash
npm run dev
```

**Production:**
```bash
npm run build
npm start
```

Server will be available at: `http://localhost:3003`

## OAuth Flow

### Architecture

```
┌─────────┐      ┌──────────────┐      ┌─────────────┐
│ Client  │ ────▶│ MCP Server   │ ────▶│ Microsoft   │
│ (React) │      │ /oauth/*     │      │ Identity    │
└─────────┘      └──────────────┘      └─────────────┘
     │                  │                      │
     │    Auth URL      │                      │
     │◀─────────────────│                      │
     │                                          │
     │          Opens browser to MS login      │
     │─────────────────────────────────────────▶
     │                                          │
     │          User authenticates              │
     │◀─────────────────────────────────────────│
     │                                          │
     │    Redirect to callback with code        │
     └───────────────────▶                      │
                         │   Exchange code      │
                         │─────────────────────▶
                         │   Return tokens      │
                         │◀─────────────────────│
                         │                      │
          Store session  │                      │
          Return success │                      │
```

### Implementation

#### 1. Initialize OAuth Flow

```typescript
// Frontend code
async function connectOutlook(userId: string) {
  const state = generateRandomState(); // Generate secure random state
  
  const response = await fetch(
    `http://localhost:3003/oauth/authorize?userId=${userId}&state=${state}`
  );
  
  const { authorizationUrl } = await response.json();
  
  // Open authorization URL in popup or redirect
  window.open(authorizationUrl, '_blank', 'width=600,height=700');
}
```

#### 2. Handle Callback

The server handles the callback automatically and redirects to your frontend:

```
Success: http://localhost:5173/settings?oauth_success=true&provider=outlook
Error:   http://localhost:5173/settings?oauth_error=error_message
```

Frontend callback handler:

```typescript
// In your settings page
useEffect(() => {
  const params = new URLSearchParams(window.location.search);
  
  if (params.get('oauth_success') === 'true') {
    const provider = params.get('provider');
    if (provider === 'outlook') {
      // Show success message
      console.log('Outlook connected successfully!');
    }
  }
  
  if (params.has('oauth_error')) {
    const error = params.get('oauth_error');
    console.error('OAuth error:', error);
    // Show error message
  }
}, []);
```

#### 3. Refresh Tokens (Automatic)

The server automatically refreshes tokens when they expire. If you need to manually refresh:

```typescript
async function refreshOutlookToken(userId: string, refreshToken: string) {
  const response = await fetch('http://localhost:3003/oauth/refresh', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ userId, refreshToken })
  });
  
  return await response.json();
}
```

#### 4. Disconnect

```typescript
async function disconnectOutlook(userId: string) {
  await fetch('http://localhost:3003/oauth/disconnect', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ userId })
  });
}
```

## MCP Tools

### Using MCP Client

```typescript
import { McpClient } from '@modelcontextprotocol/sdk/client';

// Initialize client
const client = new McpClient({
  url: 'http://localhost:3003/mcp'
});

await client.connect();
```

### Tool Examples

#### 1. Get Profile

```typescript
const result = await client.callTool('outlook_get_profile', {
  userId: 'user123'
});

console.log(result.structuredContent.profile);
// {
//   id: "...",
//   displayName: "John Doe",
//   mail: "john@company.com",
//   userPrincipalName: "john@company.com",
//   jobTitle: "Software Engineer",
//   officeLocation: "Building 1"
// }
```

#### 2. List Messages

```typescript
const result = await client.callTool('outlook_list_messages', {
  userId: 'user123',
  folderId: 'inbox', // or specific folder ID
  maxResults: 20,
  orderBy: 'receivedDateTime DESC'
});

console.log(result.structuredContent.messages);
```

#### 3. Search Messages

```typescript
const result = await client.callTool('outlook_search_messages', {
  userId: 'user123',
  query: 'from:boss@company.com subject:urgent',
  maxResults: 20
});

console.log(`Found ${result.structuredContent.count} messages`);
```

#### 4. Get Recent Emails

```typescript
const result = await client.callTool('outlook_get_recent_emails', {
  userId: 'user123',
  maxResults: 10
});

console.log('Recent emails:', result.structuredContent.messages);
```

#### 5. Fetch Single Message

```typescript
const result = await client.callTool('outlook_fetch_message', {
  userId: 'user123',
  messageId: 'AAMkAGI2TG93AAA='
});

const message = result.structuredContent.message;
console.log('Subject:', message.subject);
console.log('Body:', message.body.content);
```

#### 6. Fetch Messages Batch

```typescript
const result = await client.callTool('outlook_fetch_messages_batch', {
  userId: 'user123',
  messageIds: [
    'AAMkAGI2TG93AAA=',
    'AAMkAGI2TG94AAA=',
    'AAMkAGI2TG95AAA='
  ]
});

console.log(`Fetched ${result.structuredContent.count} messages`);
```

## Frontend Integration

### React Hook Example

```typescript
import { useState, useEffect } from 'react';

function useOutlookMCP(userId: string) {
  const [client, setClient] = useState<McpClient | null>(null);
  const [connected, setConnected] = useState(false);

  useEffect(() => {
    const mcpClient = new McpClient({
      url: 'http://localhost:3003/mcp'
    });

    mcpClient.connect().then(() => {
      setClient(mcpClient);
      setConnected(true);
    });

    return () => {
      mcpClient.disconnect();
    };
  }, []);

  const getProfile = async () => {
    if (!client) throw new Error('Client not connected');
    return await client.callTool('outlook_get_profile', { userId });
  };

  const listMessages = async (options = {}) => {
    if (!client) throw new Error('Client not connected');
    return await client.callTool('outlook_list_messages', {
      userId,
      ...options
    });
  };

  const searchMessages = async (query: string, options = {}) => {
    if (!client) throw new Error('Client not connected');
    return await client.callTool('outlook_search_messages', {
      userId,
      query,
      ...options
    });
  };

  return {
    connected,
    getProfile,
    listMessages,
    searchMessages
  };
}

// Usage
function EmailComponent() {
  const { connected, listMessages } = useOutlookMCP('user123');
  const [emails, setEmails] = useState([]);

  useEffect(() => {
    if (connected) {
      listMessages({ maxResults: 10 })
        .then(result => setEmails(result.structuredContent.messages));
    }
  }, [connected]);

  return (
    <div>
      {emails.map(email => (
        <div key={email.id}>
          <h3>{email.subject}</h3>
          <p>From: {email.from.name}</p>
        </div>
      ))}
    </div>
  );
}
```

## Cloudflare Workers Deployment

### 1. Create KV Namespace

```bash
wrangler kv:namespace create SESSIONS
```

Copy the namespace ID to `wrangler.toml`:

```toml
[[kv_namespaces]]
binding = "SESSIONS"
id = "your_namespace_id_here"
```

### 2. Set Production Secrets

```bash
wrangler secret put MICROSOFT_CLIENT_ID
wrangler secret put MICROSOFT_CLIENT_SECRET
wrangler secret put MICROSOFT_TENANT_ID
wrangler secret put MICROSOFT_REDIRECT_URI
wrangler secret put FRONTEND_URL
```

### 3. Update Redirect URI

In Azure Portal, add production redirect URI:
```
https://outlook-mcp.zerotwo.app/oauth/callback
```

### 4. Deploy

```bash
npm run deploy
```

## Testing

### 1. Test Health Endpoint

```bash
curl http://localhost:3003/health
```

Expected response:
```json
{
  "status": "healthy",
  "server": "outlook-mcp-server",
  "version": "1.0.0",
  "timestamp": "2024-01-01T00:00:00.000Z"
}
```

### 2. Test OAuth Flow

1. Start the server: `npm run dev`
2. Open: `http://localhost:3003/oauth/authorize?userId=test&state=test123`
3. You should receive an authorization URL
4. Follow the OAuth flow

### 3. Test MCP Tools

Use the MCP inspector or write a test client:

```typescript
import { McpClient } from '@modelcontextprotocol/sdk/client';

async function testTools() {
  const client = new McpClient({
    url: 'http://localhost:3003/mcp'
  });

  await client.connect();

  // Test get profile
  const profile = await client.callTool('outlook_get_profile', {
    userId: 'test'
  });
  console.log('Profile:', profile);

  // Test list messages
  const messages = await client.callTool('outlook_list_messages', {
    userId: 'test',
    maxResults: 5
  });
  console.log('Messages:', messages);

  await client.disconnect();
}

testTools();
```

## Troubleshooting

### Common Issues

#### 1. "Invalid client" error

**Cause:** Client ID or secret is incorrect

**Solution:**
- Verify `MICROSOFT_CLIENT_ID` in `.env`
- Verify `MICROSOFT_CLIENT_SECRET` in `.env`
- Check Azure Portal app registration

#### 2. "Redirect URI mismatch" error

**Cause:** Redirect URI doesn't match Azure configuration

**Solution:**
- In Azure Portal, check **Authentication** > **Redirect URIs**
- Ensure it matches `MICROSOFT_REDIRECT_URI` in `.env`
- Must be exact match (including protocol and port)

#### 3. "Insufficient permissions" error

**Cause:** Required scopes not granted

**Solution:**
- In Azure Portal, check **API permissions**
- Ensure `User.Read`, `Mail.Read`, and `offline_access` are added
- Click **Grant admin consent**

#### 4. Token refresh fails

**Cause:** `offline_access` scope not included

**Solution:**
- Add `offline_access` to API permissions in Azure Portal
- Re-authenticate to get new refresh token

#### 5. "Authentication required" error

**Cause:** User hasn't authenticated or session expired

**Solution:**
- Call OAuth flow to authenticate user
- Check if refresh token is valid
- Re-authenticate if necessary

### Debug Mode

Enable debug logging:

```env
NODE_ENV=development
```

This will show detailed logs for:
- OAuth flow
- Token refresh
- API calls
- MCP requests

### Check Logs

```bash
# View server logs
npm run dev

# Check for errors
grep "ERROR" logs/*
```

## Security Best Practices

1. **Never commit secrets** - Use `.env` files and `.gitignore`
2. **Use HTTPS in production** - Required for OAuth
3. **Validate state parameter** - Prevent CSRF attacks
4. **Rotate secrets regularly** - Update client secrets periodically
5. **Use least privilege** - Only request necessary scopes
6. **Implement rate limiting** - Prevent abuse
7. **Monitor for anomalies** - Track unusual activity

## Support

- **Microsoft Graph API**: https://docs.microsoft.com/graph
- **MSAL Node**: https://github.com/AzureAD/microsoft-authentication-library-for-js
- **MCP Protocol**: https://modelcontextprotocol.io
- **Azure Portal**: https://portal.azure.com

## Next Steps

1. Register your Microsoft app
2. Configure environment variables
3. Start the server
4. Test OAuth flow
5. Integrate with your frontend
6. Deploy to Cloudflare Workers (optional)
7. Monitor and maintain

For production deployment, ensure you:
- Use HTTPS
- Enable proper CORS
- Implement rate limiting
- Set up monitoring
- Configure proper error handling
- Use production secrets management (Azure Key Vault, etc.)








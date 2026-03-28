# Outlook MCP Server

Microsoft Outlook MCP Server with OAuth 2.0 authentication using Microsoft Identity Platform (MSAL).

## Features

- **OAuth 2.0 Authentication** - Secure authentication with Microsoft Identity Platform
- **6 MCP Tools** - Complete email management capabilities
- **Session Management** - Automatic token refresh
- **Express-based** - RESTful API with MCP protocol support
- **Cloudflare Workers Ready** - Deploy to the edge

## Tools

### 1. `outlook_get_profile`
Get user profile information from Microsoft Graph.
- **Scope**: `User.Read`
- **Returns**: User profile with display name, email, job title, etc.

### 2. `outlook_list_messages`
List messages from a specific folder or inbox.
- **Scope**: `Mail.Read`
- **Parameters**: folderId, maxResults, orderBy, filter, search, skip
- **Returns**: Array of messages with metadata

### 3. `outlook_search_messages`
Search messages with query and filters.
- **Scope**: `Mail.Read`
- **Parameters**: query, maxResults, folderId, orderBy
- **Returns**: Array of matching messages

### 4. `outlook_get_recent_emails`
Get the most recently received emails.
- **Scope**: `Mail.Read`
- **Parameters**: maxResults (default: 10)
- **Returns**: Array of recent messages

### 5. `outlook_fetch_message`
Fetch a single email by ID with full details.
- **Scope**: `Mail.Read`
- **Parameters**: messageId
- **Returns**: Complete message object with body content

### 6. `outlook_fetch_messages_batch`
Fetch multiple emails efficiently in one request.
- **Scope**: `Mail.Read`
- **Parameters**: messageIds (array, max 20)
- **Returns**: Array of messages

## Setup

### Prerequisites

- Node.js 18+
- Microsoft Azure account for app registration
- npm or yarn

### 1. Microsoft App Registration

1. Go to [Azure Portal](https://portal.azure.com)
2. Navigate to **Azure Active Directory** > **App registrations**
3. Click **New registration**
4. Configure:
   - **Name**: `Outlook MCP Server`
   - **Supported account types**: Choose based on your needs
   - **Redirect URI**: `http://localhost:3003/oauth/callback` (or your domain)
5. After creation, note the **Application (client) ID** and **Directory (tenant) ID**
6. Go to **Certificates & secrets** and create a new **Client secret**
7. Note the secret value (only shown once)
8. Go to **API permissions** and add:
   - `User.Read`
   - `Mail.Read`
   - `offline_access` (for refresh tokens)
9. Grant admin consent for the permissions

### 2. Installation

```bash
cd outlook-mcp-server
npm install
```

### 3. Configuration

Copy the example environment file:

```bash
cp env.example .env
```

Edit `.env` with your values:

```env
PORT=3003
NODE_ENV=development

# Microsoft OAuth Configuration
MICROSOFT_CLIENT_ID=your_application_client_id
MICROSOFT_CLIENT_SECRET=your_client_secret
MICROSOFT_TENANT_ID=common  # or your specific tenant ID
MICROSOFT_REDIRECT_URI=http://localhost:3003/oauth/callback

# Frontend URL (where to redirect after OAuth)
FRONTEND_URL=http://localhost:5173

# MCP Server Configuration
MCP_SERVER_NAME=outlook-mcp-server
MCP_SERVER_VERSION=1.0.0
```

### 4. Run Locally

**Development mode with auto-reload:**

```bash
npm run dev
```

**Build and run production:**

```bash
npm run build
npm start
```

The server will start on `http://localhost:3003`

## API Endpoints

### Health Check
```
GET /health
```

### OAuth Flow

**1. Get Authorization URL**
```
GET /oauth/authorize?userId=user123&state=random_state
```

**2. OAuth Callback** (automatic redirect)
```
GET /oauth/callback?code=xxx&state=xxx
```

**3. Refresh Token**
```
POST /oauth/refresh
Body: { "userId": "user123", "refreshToken": "xxx" }
```

**4. Disconnect**
```
POST /oauth/disconnect
Body: { "userId": "user123" }
```

### MCP Protocol

**Initialize Session**
```
POST /mcp
Body: MCP initialize request
```

**Tool Execution**
```
POST /mcp
Header: mcp-session-id: xxx
Body: MCP tool call request
```

## Cloudflare Workers Deployment

### Setup

1. Create KV namespace:
```bash
npm run kv:create
```

2. Update `wrangler.toml` with your KV namespace ID

3. Set secrets:
```bash
wrangler secret put MICROSOFT_CLIENT_ID
wrangler secret put MICROSOFT_CLIENT_SECRET
wrangler secret put MICROSOFT_TENANT_ID
wrangler secret put MICROSOFT_REDIRECT_URI
wrangler secret put FRONTEND_URL
```

### Deploy

```bash
npm run deploy
```

## Usage Example

```typescript
// Initialize MCP client
const client = new McpClient({
  url: 'http://localhost:3003/mcp'
});

// Get user profile
const profile = await client.callTool('outlook_get_profile', {
  userId: 'user123'
});

// List recent emails
const emails = await client.callTool('outlook_get_recent_emails', {
  userId: 'user123',
  maxResults: 10
});

// Search emails
const results = await client.callTool('outlook_search_messages', {
  userId: 'user123',
  query: 'from:boss@company.com',
  maxResults: 20
});

// Fetch specific message
const message = await client.callTool('outlook_fetch_message', {
  userId: 'user123',
  messageId: 'AAMkAGI...'
});
```

## Architecture

```
src/
├── auth/
│   └── oauth-manager.ts    # Microsoft OAuth & MSAL integration
├── config/
│   └── index.ts            # Configuration management
├── mcp/
│   ├── server.ts           # MCP server implementation
│   └── tools.ts            # MCP tool definitions
├── outlook/
│   └── client.ts           # Microsoft Graph API client
├── types/
│   └── index.ts            # TypeScript type definitions
├── utils/
│   └── logger.ts           # Logging utility
└── index.ts                # Entry point
```

## Microsoft Graph API Scopes

- **User.Read**: Read user profile
- **Mail.Read**: Read user's mailbox
- **offline_access**: Maintain access via refresh token

## Error Handling

All tools return consistent error responses:

```json
{
  "content": [
    {
      "type": "text",
      "text": "Error message here"
    }
  ],
  "isError": true
}
```

## Security

- OAuth 2.0 with PKCE flow
- Automatic token refresh
- Secure session storage
- CORS protection
- No credentials in code

## Development

**Watch mode:**
```bash
npm run dev
```

**Type checking:**
```bash
npm run build
```

**Lint:**
```bash
npm run lint
```

**Format:**
```bash
npm run format
```

## Troubleshooting

### Authentication Issues

1. Verify your Microsoft app registration settings
2. Check redirect URI matches exactly
3. Ensure all required scopes are added and consented
4. Check tenant ID is correct (`common` for multi-tenant)

### API Errors

- Check access token validity
- Verify user has granted permissions
- Review Microsoft Graph API limits
- Check network connectivity

### Token Refresh

If refresh tokens aren't working:
1. Ensure `offline_access` scope is included
2. Verify `prompt: 'consent'` is used in auth URL
3. Check refresh token is stored correctly

## License

MIT

## Support

For issues and questions:
- Microsoft Graph API: https://docs.microsoft.com/graph
- MSAL Node: https://github.com/AzureAD/microsoft-authentication-library-for-js
- MCP Protocol: https://modelcontextprotocol.io








---

## Powered by ZeroTwo

This Outlook MCP connector is part of the [ZeroTwo AI platform](https://zerotwo.ai) — the all-in-one AI workspace that lets you read, write, and manage your Microsoft Outlook email through GPT-5, Claude, and Gemini.

| | |
|---|---|
| 🌐 **[ZeroTwo — All AI Models in One App](https://zerotwo.ai)** | Read, draft, and send Outlook emails with GPT-5, Claude, and Gemini — all in one place. |
| ✨ **[ZeroTwo Features](https://zerotwo.ai/features)** | AI email management, document analysis, web search, and MCP-powered Outlook tools. |
| 🤖 **[AI Models — GPT-5, Claude & Gemini](https://zerotwo.ai/zerotwo-models)** | Use the world's best AI to draft emails, summarize threads, and manage your inbox. |
| 🔌 **[ZeroTwo Connectors & Integrations](https://zerotwo.ai/connectors)** | Connect Outlook, Gmail, Teams, Outlook Calendar, and more to your AI workflow. |
| 💰 **[ZeroTwo Pricing](https://zerotwo.ai/pricing)** | One subscription that replaces ChatGPT Plus, Claude Pro, and Gemini Advanced. |
| 📝 **[ZeroTwo Blog](https://zerotwo.ai/blog)** | AI email productivity tips, Microsoft 365 guides, and ZeroTwo product updates. |
| 🚀 **[Try ZeroTwo Free](https://app.zerotwo.ai/auth/login)** | Let AI handle your Outlook inbox — get started free today. |

> **Built for ZeroTwo** — Use this Outlook MCP server with [ZeroTwo's AI connector system](https://zerotwo.ai/connectors) to read, search, send, and draft emails through natural language in your AI assistant.

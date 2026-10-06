/**
 * MCP Tool definitions for Outlook operations
 */

import { z } from 'zod';
import { outlookClient } from '../outlook/client.js';
import { oauthManager } from '../auth/oauth-manager.js';
import { logger } from '../utils/logger.js';

/**
 * Get Profile Tool
 * Scope: User.Read
 */
export const outlookGetProfileTool = {
  name: 'outlook_email_get_profile',
  definition: {
    title: 'Return profile info for the Outlook account',
    description: 'Use this when you need the authenticated Outlook mailbox/user identity and basic profile metadata. It does not list or read messages.',
    inputSchema: {
      userId: z.string().describe('User ID for authentication'),
    },
    outputSchema: {
      profile: z.object({
        id: z.string(),
        displayName: z.string(),
        mail: z.string(),
        userPrincipalName: z.string(),
        jobTitle: z.string().optional(),
        officeLocation: z.string().optional(),
        mobilePhone: z.string().optional(),
        businessPhones: z.array(z.string()).optional(),
      }),
    },
  },
  handler: async (args: any, oauthManagerOverride?: any) => {
    try {
      const { userId } = args;

      logger.info('[Tool:outlook_email_get_profile] Executing', { userId });

      const manager = oauthManagerOverride || oauthManager;

      // Get valid access token
      const accessToken = await manager.getValidAccessToken(userId);
      if (!accessToken) {
        return {
          content: [
            {
              type: 'text',
              text: 'Authentication required. Please authenticate with Outlook first.',
            },
          ],
          isError: true,
        };
      }

      // Get profile
      const profile = await outlookClient.getProfile(accessToken);

      const output = { profile };

      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify(output, null, 2),
          },
        ],
        structuredContent: output,
      };
    } catch (error: any) {
      logger.error('[Tool:outlook_email_get_profile] Error:', error);
      return {
        content: [
          {
            type: 'text',
            text: `Error getting profile: ${error.message}`,
          },
        ],
        isError: true,
      };
    }
  },
};

/**
 * List Messages Tool
 * Scope: Mail.Read
 */
export const outlookListMessagesTool = {
  name: 'outlook_email_list_messages',
  definition: {
    title: 'Retrieve Outlook emails from a folder',
    description: 'Use this to browse messages in a specific Outlook folder such as `inbox`. It returns message IDs and previews; follow with `outlook_email_fetch_message` when full message bodies are needed.',
    inputSchema: {
      userId: z.string().describe('User ID for authentication'),
      folderId: z.string().optional().default('inbox').describe('Folder ID or "inbox"'),
      maxResults: z.number().min(1).max(100).default(20).describe('Maximum number of messages to return'),
      orderBy: z.string().optional().default('receivedDateTime DESC').describe('Sort order'),
      filter: z.string().optional().describe('OData filter expression'),
      search: z.string().optional().describe('Search query'),
      skip: z.number().optional().default(0).describe('Number of messages to skip for pagination'),
    },
    outputSchema: {
      messages: z.array(
        z.object({
          id: z.string(),
          conversationId: z.string(),
          subject: z.string(),
          from: z.object({
            name: z.string(),
            address: z.string(),
          }),
          receivedDateTime: z.string(),
          bodyPreview: z.string(),
          isRead: z.boolean(),
          hasAttachments: z.boolean(),
        })
      ),
      count: z.number(),
    },
  },
  handler: async (args: any, oauthManagerOverride?: any) => {
    try {
      const { userId, folderId, maxResults, orderBy, filter, search, skip } = args;

      logger.info('[Tool:outlook_email_list_messages] Executing', { userId, folderId, maxResults });

      const manager = oauthManagerOverride || oauthManager;

      const accessToken = await manager.getValidAccessToken(userId);
      if (!accessToken) {
        return {
          content: [
            {
              type: 'text',
              text: 'Authentication required. Please authenticate with Outlook first.',
            },
          ],
          isError: true,
        };
      }

      const messages = await outlookClient.listMessages(accessToken, {
        folderId,
        maxResults,
        orderBy,
        filter,
        search,
        skip,
      });

      const output = {
        messages: messages.map((msg) => ({
          id: msg.id,
          conversationId: msg.conversationId,
          subject: msg.subject,
          from: msg.from,
          receivedDateTime: msg.receivedDateTime,
          bodyPreview: msg.bodyPreview,
          isRead: msg.isRead,
          hasAttachments: msg.hasAttachments,
        })),
        count: messages.length,
      };

      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify(output, null, 2),
          },
        ],
        structuredContent: output,
      };
    } catch (error: any) {
      logger.error('[Tool:outlook_email_list_messages] Error:', error);
      return {
        content: [
          {
            type: 'text',
            text: `Error listing messages: ${error.message}`,
          },
        ],
        isError: true,
      };
    }
  },
};

/**
 * Search Messages Tool
 * Scope: Mail.Read
 */
export const outlookSearchMessagesTool = {
  name: 'outlook_email_search_messages',
  definition: {
    title: 'Search Outlook emails with optional filters',
    description: 'Use this to search Outlook email by query and get matching message IDs plus previews. It is the right discovery step before calling `outlook_email_fetch_message` or `outlook_email_fetch_messages_batch` for full content.',
    inputSchema: {
      userId: z.string().describe('User ID for authentication'),
      query: z.string().describe('Search query'),
      maxResults: z.number().min(1).max(100).default(20).describe('Maximum number of messages to return'),
      folderId: z.string().optional().describe('Folder ID to search within'),
      orderBy: z.string().optional().default('receivedDateTime DESC').describe('Sort order'),
    },
    outputSchema: {
      messages: z.array(
        z.object({
          id: z.string(),
          conversationId: z.string(),
          subject: z.string(),
          from: z.object({
            name: z.string(),
            address: z.string(),
          }),
          receivedDateTime: z.string(),
          bodyPreview: z.string(),
          isRead: z.boolean(),
          hasAttachments: z.boolean(),
        })
      ),
      count: z.number(),
    },
  },
  handler: async (args: any, oauthManagerOverride?: any) => {
    try {
      const { userId, query, maxResults, folderId, orderBy } = args;

      logger.info('[Tool:outlook_email_search_messages] Executing', { userId, query, maxResults });

      const manager = oauthManagerOverride || oauthManager;

      const accessToken = await manager.getValidAccessToken(userId);
      if (!accessToken) {
        return {
          content: [
            {
              type: 'text',
              text: 'Authentication required. Please authenticate with Outlook first.',
            },
          ],
          isError: true,
        };
      }

      const messages = await outlookClient.searchMessages(accessToken, {
        query,
        maxResults,
        folderId,
        orderBy,
      });

      const output = {
        messages: messages.map((msg) => ({
          id: msg.id,
          conversationId: msg.conversationId,
          subject: msg.subject,
          from: msg.from,
          receivedDateTime: msg.receivedDateTime,
          bodyPreview: msg.bodyPreview,
          isRead: msg.isRead,
          hasAttachments: msg.hasAttachments,
        })),
        count: messages.length,
      };

      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify(output, null, 2),
          },
        ],
        structuredContent: output,
      };
    } catch (error: any) {
      logger.error('[Tool:outlook_email_search_messages] Error:', error);
      return {
        content: [
          {
            type: 'text',
            text: `Error searching messages: ${error.message}`,
          },
        ],
        isError: true,
      };
    }
  },
};

/**
 * Get Recent Emails Tool
 * Scope: Mail.Read
 */
export const outlookGetRecentEmailsTool = {
  name: 'outlook_email_get_recent_emails',
  definition: {
    title: 'Return the most recently received emails',
    description: 'Use this to get the latest received Outlook messages when there is no search query. It returns message IDs and previews for follow-up fetches.',
    inputSchema: {
      userId: z.string().describe('User ID for authentication'),
      maxResults: z.number().min(1).max(50).default(10).describe('Maximum number of recent emails to return'),
    },
    outputSchema: {
      messages: z.array(
        z.object({
          id: z.string(),
          conversationId: z.string(),
          subject: z.string(),
          from: z.object({
            name: z.string(),
            address: z.string(),
          }),
          receivedDateTime: z.string(),
          bodyPreview: z.string(),
          isRead: z.boolean(),
          hasAttachments: z.boolean(),
        })
      ),
      count: z.number(),
    },
  },
  handler: async (args: any, oauthManagerOverride?: any) => {
    try {
      const { userId, maxResults } = args;

      logger.info('[Tool:outlook_email_get_recent_emails] Executing', { userId, maxResults });

      const manager = oauthManagerOverride || oauthManager;

      const accessToken = await manager.getValidAccessToken(userId);
      if (!accessToken) {
        return {
          content: [
            {
              type: 'text',
              text: 'Authentication required. Please authenticate with Outlook first.',
            },
          ],
          isError: true,
        };
      }

      const messages = await outlookClient.getRecentEmails(accessToken, maxResults);

      const output = {
        messages: messages.map((msg) => ({
          id: msg.id,
          conversationId: msg.conversationId,
          subject: msg.subject,
          from: msg.from,
          receivedDateTime: msg.receivedDateTime,
          bodyPreview: msg.bodyPreview,
          isRead: msg.isRead,
          hasAttachments: msg.hasAttachments,
        })),
        count: messages.length,
      };

      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify(output, null, 2),
          },
        ],
        structuredContent: output,
      };
    } catch (error: any) {
      logger.error('[Tool:outlook_email_get_recent_emails] Error:', error);
      return {
        content: [
          {
            type: 'text',
            text: `Error getting recent emails: ${error.message}`,
          },
        ],
        isError: true,
      };
    }
  },
};

/**
 * Fetch Message Tool
 * Scope: Mail.Read
 */
export const outlookFetchMessageTool = {
  name: 'outlook_email_fetch_message',
  definition: {
    title: 'Fetch a single email by ID',
    description: 'Use this to read one specific Outlook email, including the full body, when you already have its `messageId` from `outlook_email_list_messages`, `outlook_email_search_messages`, or `outlook_email_get_recent_emails`.',
    inputSchema: {
      userId: z.string().describe('User ID for authentication'),
      messageId: z.string().describe('Outlook message ID returned by `outlook_email_list_messages`, `outlook_email_search_messages`, or `outlook_email_get_recent_emails`.'),
    },
    outputSchema: {
      message: z.object({
        id: z.string(),
        conversationId: z.string(),
        subject: z.string(),
        from: z.object({
          name: z.string(),
          address: z.string(),
        }),
        toRecipients: z.array(z.object({
          name: z.string(),
          address: z.string(),
        })),
        ccRecipients: z.array(z.object({
          name: z.string(),
          address: z.string(),
        })),
        receivedDateTime: z.string(),
        sentDateTime: z.string(),
        body: z.object({
          contentType: z.string(),
          content: z.string(),
        }),
        bodyPreview: z.string(),
        isRead: z.boolean(),
        hasAttachments: z.boolean(),
        importance: z.string(),
        webLink: z.string(),
      }),
    },
  },
  handler: async (args: any, oauthManagerOverride?: any) => {
    try {
      const { userId, messageId } = args;

      logger.info('[Tool:outlook_email_fetch_message] Executing', { userId, messageId });

      const manager = oauthManagerOverride || oauthManager;

      const accessToken = await manager.getValidAccessToken(userId);
      if (!accessToken) {
        return {
          content: [
            {
              type: 'text',
              text: 'Authentication required. Please authenticate with Outlook first.',
            },
          ],
          isError: true,
        };
      }

      const message = await outlookClient.fetchMessage(accessToken, messageId);

      const output = { message };

      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify(output, null, 2),
          },
        ],
        structuredContent: output,
      };
    } catch (error: any) {
      logger.error('[Tool:outlook_email_fetch_message] Error:', error);
      return {
        content: [
          {
            type: 'text',
            text: `Error fetching message: ${error.message}`,
          },
        ],
        isError: true,
      };
    }
  },
};

/**
 * Fetch Messages Batch Tool
 * Scope: Mail.Read
 */
export const outlookFetchMessagesBatchTool = {
  name: 'outlook_email_fetch_messages_batch',
  definition: {
    title: 'Retrieve multiple emails in one request',
    description: 'Use this to fetch the full details for multiple known Outlook message IDs in one request after a list, search, or recent-email step.',
    inputSchema: {
      userId: z.string().describe('User ID for authentication'),
      messageIds: z.array(z.string()).min(1).max(20).describe('Array of Outlook message IDs returned by `outlook_email_list_messages`, `outlook_email_search_messages`, or `outlook_email_get_recent_emails`.'),
    },
    outputSchema: {
      messages: z.array(
        z.object({
          id: z.string(),
          conversationId: z.string(),
          subject: z.string(),
          from: z.object({
            name: z.string(),
            address: z.string(),
          }),
          receivedDateTime: z.string(),
          bodyPreview: z.string(),
          isRead: z.boolean(),
          hasAttachments: z.boolean(),
        })
      ),
      count: z.number(),
    },
  },
  handler: async (args: any, oauthManagerOverride?: any) => {
    try {
      const { userId, messageIds } = args;

      logger.info('[Tool:outlook_email_fetch_messages_batch] Executing', { userId, count: messageIds.length });

      const manager = oauthManagerOverride || oauthManager;

      const accessToken = await manager.getValidAccessToken(userId);
      if (!accessToken) {
        return {
          content: [
            {
              type: 'text',
              text: 'Authentication required. Please authenticate with Outlook first.',
            },
          ],
          isError: true,
        };
      }

      const messages = await outlookClient.fetchMessagesBatch(accessToken, messageIds);

      const output = {
        messages: messages.map((msg) => ({
          id: msg.id,
          conversationId: msg.conversationId,
          subject: msg.subject,
          from: msg.from,
          receivedDateTime: msg.receivedDateTime,
          bodyPreview: msg.bodyPreview,
          isRead: msg.isRead,
          hasAttachments: msg.hasAttachments,
        })),
        count: messages.length,
      };

      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify(output, null, 2),
          },
        ],
        structuredContent: output,
      };
    } catch (error: any) {
      logger.error('[Tool:outlook_email_fetch_messages_batch] Error:', error);
      return {
        content: [
          {
            type: 'text',
            text: `Error fetching messages batch: ${error.message}`,
          },
        ],
        isError: true,
      };
    }
  },
};

/**
 * Export all tools
 */
export const outlookTools = [
  outlookGetProfileTool,
  outlookListMessagesTool,
  outlookSearchMessagesTool,
  outlookGetRecentEmailsTool,
  outlookFetchMessageTool,
  outlookFetchMessagesBatchTool,
];







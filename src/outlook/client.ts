/**
 * Microsoft Graph API Client for Outlook operations
 */

import { Client } from '@microsoft/microsoft-graph-client';
import { logger } from '../utils/logger.js';
import { 
  OutlookMessage, 
  OutlookFolder, 
  UserProfile,
  ListMessagesOptions,
  SearchMessagesOptions 
} from '../types/index.js';

export class OutlookClient {
  /**
   * Create Microsoft Graph client with access token
   */
  private getClient(accessToken: string): Client {
    return Client.init({
      authProvider: (done) => {
        done(null, accessToken);
      },
    });
  }

  /**
   * Get user profile information
   */
  async getProfile(accessToken: string): Promise<UserProfile> {
    try {
      logger.info('[OutlookClient] Getting user profile');

      const client = this.getClient(accessToken);
      const user = await client.api('/me').get();

      logger.info('[OutlookClient] Successfully retrieved user profile');

      return {
        id: user.id,
        displayName: user.displayName,
        mail: user.mail || user.userPrincipalName,
        userPrincipalName: user.userPrincipalName,
        jobTitle: user.jobTitle,
        officeLocation: user.officeLocation,
        mobilePhone: user.mobilePhone,
        businessPhones: user.businessPhones,
      };
    } catch (error) {
      logger.error('[OutlookClient] Error getting user profile:', error);
      throw new Error('Failed to get user profile');
    }
  }

  /**
   * List messages from a specific folder or inbox
   */
  async listMessages(
    accessToken: string,
    options: ListMessagesOptions = {}
  ): Promise<OutlookMessage[]> {
    try {
      const {
        folderId = 'inbox',
        maxResults = 20,
        orderBy = 'receivedDateTime DESC',
        select,
        filter,
        search,
        skip = 0,
      } = options;

      logger.info('[OutlookClient] Listing messages', { folderId, maxResults });

      const client = this.getClient(accessToken);
      
      let endpoint = folderId === 'inbox' 
        ? '/me/mailFolders/inbox/messages'
        : `/me/mailFolders/${folderId}/messages`;

      let query = client.api(endpoint)
        .top(Math.min(Math.max(1, maxResults), 100))
        .skip(skip)
        .orderby(orderBy);

      if (select && select.length > 0) {
        query = query.select(select.join(','));
      }

      if (filter) {
        query = query.filter(filter);
      }

      if (search) {
        query = query.search(search);
      }

      const response = await query.get();
      const messages = response.value || [];

      logger.info('[OutlookClient] Successfully retrieved messages', {
        count: messages.length,
      });

      return messages.map((msg: any) => this.parseMessage(msg));
    } catch (error) {
      logger.error('[OutlookClient] Error listing messages:', error);
      throw new Error('Failed to list messages');
    }
  }

  /**
   * Search messages with query
   */
  async searchMessages(
    accessToken: string,
    options: SearchMessagesOptions
  ): Promise<OutlookMessage[]> {
    try {
      const {
        query,
        maxResults = 20,
        folderId,
        orderBy = 'receivedDateTime DESC',
      } = options;

      logger.info('[OutlookClient] Searching messages', { query, maxResults });

      const client = this.getClient(accessToken);
      
      let endpoint = folderId
        ? `/me/mailFolders/${folderId}/messages`
        : '/me/messages';

      const response = await client.api(endpoint)
        .search(query)
        .top(Math.min(Math.max(1, maxResults), 100))
        .orderby(orderBy)
        .get();

      const messages = response.value || [];

      logger.info('[OutlookClient] Successfully searched messages', {
        count: messages.length,
      });

      return messages.map((msg: any) => this.parseMessage(msg));
    } catch (error) {
      logger.error('[OutlookClient] Error searching messages:', error);
      throw new Error('Failed to search messages');
    }
  }

  /**
   * Get recent emails (convenience method)
   */
  async getRecentEmails(
    accessToken: string,
    maxResults: number = 10
  ): Promise<OutlookMessage[]> {
    try {
      logger.info('[OutlookClient] Getting recent emails', { maxResults });

      return await this.listMessages(accessToken, {
        folderId: 'inbox',
        maxResults,
        orderBy: 'receivedDateTime DESC',
      });
    } catch (error) {
      logger.error('[OutlookClient] Error getting recent emails:', error);
      throw new Error('Failed to get recent emails');
    }
  }

  /**
   * Fetch a single message by ID
   */
  async fetchMessage(
    accessToken: string,
    messageId: string
  ): Promise<OutlookMessage> {
    try {
      logger.info('[OutlookClient] Fetching message', { messageId });

      const client = this.getClient(accessToken);
      const message = await client.api(`/me/messages/${messageId}`).get();

      logger.info('[OutlookClient] Successfully fetched message');

      return this.parseMessage(message);
    } catch (error) {
      logger.error('[OutlookClient] Error fetching message:', error);
      throw new Error('Failed to fetch message');
    }
  }

  /**
   * Fetch multiple messages by IDs (batch request)
   */
  async fetchMessagesBatch(
    accessToken: string,
    messageIds: string[]
  ): Promise<OutlookMessage[]> {
    try {
      logger.info('[OutlookClient] Fetching messages batch', { count: messageIds.length });

      const client = this.getClient(accessToken);
      
      // Use $batch endpoint for efficient multi-request
      const batchRequestContent = {
        requests: messageIds.map((id, index) => ({
          id: index.toString(),
          method: 'GET',
          url: `/me/messages/${id}`,
        })),
      };

      const batchResponse = await client.api('/$batch').post(batchRequestContent);
      
      const messages = batchResponse.responses
        .filter((resp: any) => resp.status === 200)
        .map((resp: any) => this.parseMessage(resp.body));

      logger.info('[OutlookClient] Successfully fetched messages batch', {
        count: messages.length,
      });

      return messages;
    } catch (error) {
      logger.error('[OutlookClient] Error fetching messages batch:', error);
      throw new Error('Failed to fetch messages batch');
    }
  }

  /**
   * Get mail folders
   */
  async getFolders(accessToken: string): Promise<OutlookFolder[]> {
    try {
      logger.info('[OutlookClient] Getting mail folders');

      const client = this.getClient(accessToken);
      const response = await client.api('/me/mailFolders').get();

      const folders = response.value || [];
      logger.info('[OutlookClient] Successfully retrieved folders', { count: folders.length });

      return folders.map((folder: any) => ({
        id: folder.id,
        displayName: folder.displayName,
        parentFolderId: folder.parentFolderId,
        childFolderCount: folder.childFolderCount,
        unreadItemCount: folder.unreadItemCount,
        totalItemCount: folder.totalItemCount,
      }));
    } catch (error) {
      logger.error('[OutlookClient] Error getting folders:', error);
      throw new Error('Failed to get folders');
    }
  }

  /**
   * Parse Microsoft Graph message to OutlookMessage format
   */
  private parseMessage(message: any): OutlookMessage {
    return {
      id: message.id,
      conversationId: message.conversationId,
      subject: message.subject || '',
      from: message.from?.emailAddress || { name: '', address: '' },
      toRecipients: message.toRecipients?.map((r: any) => r.emailAddress) || [],
      ccRecipients: message.ccRecipients?.map((r: any) => r.emailAddress) || [],
      bccRecipients: message.bccRecipients?.map((r: any) => r.emailAddress) || [],
      receivedDateTime: message.receivedDateTime,
      sentDateTime: message.sentDateTime,
      hasAttachments: message.hasAttachments || false,
      importance: message.importance || 'normal',
      isRead: message.isRead || false,
      isDraft: message.isDraft || false,
      body: {
        contentType: message.body?.contentType || 'text',
        content: message.body?.content || '',
      },
      bodyPreview: message.bodyPreview || '',
      parentFolderId: message.parentFolderId,
      webLink: message.webLink || '',
    };
  }
}

// Singleton instance
export const outlookClient = new OutlookClient();








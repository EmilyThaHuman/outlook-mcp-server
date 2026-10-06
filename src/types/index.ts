/**
 * Type definitions for Outlook MCP Server
 */

export interface OutlookMessage {
  id: string;
  conversationId: string;
  subject: string;
  from: EmailAddress;
  toRecipients: EmailAddress[];
  ccRecipients: EmailAddress[];
  bccRecipients: EmailAddress[];
  receivedDateTime: string;
  sentDateTime: string;
  hasAttachments: boolean;
  importance: string;
  isRead: boolean;
  isDraft: boolean;
  body: {
    contentType: string;
    content: string;
  };
  bodyPreview: string;
  parentFolderId: string;
  webLink: string;
}

export interface EmailAddress {
  name: string;
  address: string;
}

export interface OutlookFolder {
  id: string;
  displayName: string;
  parentFolderId: string;
  childFolderCount: number;
  unreadItemCount: number;
  totalItemCount: number;
}

export interface UserProfile {
  id: string;
  displayName: string;
  mail: string;
  userPrincipalName: string;
  jobTitle?: string;
  officeLocation?: string;
  mobilePhone?: string;
  businessPhones?: string[];
}

export interface OAuthTokens {
  access_token: string;
  refresh_token?: string;
  expires_in?: number;
  token_type?: string;
  scope?: string;
  id_token?: string;
}

export interface SessionData {
  userId: string;
  accessToken: string;
  refreshToken?: string;
  expiresAt?: Date;
  createdAt: Date;
}

export interface ListMessagesOptions {
  folderId?: string;
  maxResults?: number;
  orderBy?: string;
  select?: string[];
  filter?: string;
  search?: string;
  skip?: number;
}

export interface SearchMessagesOptions {
  query: string;
  maxResults?: number;
  folderId?: string;
  orderBy?: string;
}








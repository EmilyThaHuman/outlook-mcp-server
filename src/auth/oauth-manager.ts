/**
 * OAuth Manager for handling Microsoft OAuth 2.0 authentication
 */

import { ConfidentialClientApplication, AuthorizationUrlRequest, AuthorizationCodeRequest } from '@azure/msal-node';
import { config } from '../config/index.js';
import { logger } from '../utils/logger.js';
import { OAuthTokens, SessionData } from '../types/index.js';

export class OAuthManager {
  private msalClient?: ConfidentialClientApplication;
  private sessions: Map<string, SessionData>;

  constructor() {
    // Don't initialize MSAL here - it will be lazily initialized
    this.sessions = new Map();
  }

  /**
   * Get or create MSAL client (lazy initialization)
   */
  private getMsalClient(): ConfidentialClientApplication {
    if (!this.msalClient) {
      const msalConfig = {
        auth: {
          clientId: config.microsoft.clientId,
          authority: `https://login.microsoftonline.com/${config.microsoft.tenantId}`,
          clientSecret: config.microsoft.clientSecret,
        },
      };

      this.msalClient = new ConfidentialClientApplication(msalConfig);
    }

    return this.msalClient;
  }

  /**
   * Generate OAuth authorization URL
   */
  getAuthorizationUrl(state: string): string {
    const msalClient = this.getMsalClient();
    const authCodeUrlParameters: AuthorizationUrlRequest = {
      scopes: config.outlook.scopes,
      redirectUri: config.microsoft.redirectUri,
      state,
      prompt: 'consent', // Force consent to get refresh token
    };

    const authUrl = msalClient.getAuthCodeUrl(authCodeUrlParameters);
    logger.info('[OAuthManager] Generated authorization URL', { state });
    
    return authUrl.toString();
  }

  /**
   * Exchange authorization code for tokens
   */
  async exchangeCodeForTokens(code: string): Promise<OAuthTokens> {
    try {
      logger.info('[OAuthManager] Exchanging code for tokens');

      const msalClient = this.getMsalClient();
      const tokenRequest: AuthorizationCodeRequest = {
        code,
        scopes: config.outlook.scopes,
        redirectUri: config.microsoft.redirectUri,
      };

      const response = await msalClient.acquireTokenByCode(tokenRequest);

      logger.info('[OAuthManager] Successfully exchanged code for tokens');

      // Note: MSAL may not return refresh_token in the response object
      // The refresh token is managed internally by MSAL
      return {
        access_token: response.accessToken,
        refresh_token: undefined, // MSAL manages refresh tokens internally
        expires_in: response.expiresOn
          ? Math.floor((response.expiresOn.getTime() - Date.now()) / 1000)
          : 3600,
        token_type: response.tokenType || 'Bearer',
        scope: response.scopes?.join(' '),
        id_token: response.idToken,
      };
    } catch (error) {
      logger.error('[OAuthManager] Error exchanging code for tokens:', error);
      throw new Error('Failed to exchange authorization code for tokens');
    }
  }

  /**
   * Refresh access token using refresh token
   */
  async refreshAccessToken(refreshToken: string): Promise<OAuthTokens> {
    try {
      logger.info('[OAuthManager] Refreshing access token');

      const msalClient = this.getMsalClient();
      const refreshTokenRequest = {
        refreshToken,
        scopes: config.outlook.scopes,
      };

      const response = await msalClient.acquireTokenByRefreshToken(refreshTokenRequest);

      if (!response) {
        throw new Error('No response from token refresh');
      }

      logger.info('[OAuthManager] Successfully refreshed access token');

      return {
        access_token: response.accessToken,
        refresh_token: refreshToken, // MSAL doesn't return new refresh tokens, keep the same one
        expires_in: response.expiresOn
          ? Math.floor((response.expiresOn.getTime() - Date.now()) / 1000)
          : 3600,
        token_type: response.tokenType || 'Bearer',
        scope: response.scopes?.join(' '),
        id_token: response.idToken,
      };
    } catch (error) {
      logger.error('[OAuthManager] Error refreshing access token:', error);
      throw new Error('Failed to refresh access token');
    }
  }

  /**
   * Store session data
   */
  storeSession(userId: string, tokens: OAuthTokens): void {
    const expiresAt = tokens.expires_in
      ? new Date(Date.now() + tokens.expires_in * 1000)
      : undefined;

    const sessionData: SessionData = {
      userId,
      accessToken: tokens.access_token,
      refreshToken: tokens.refresh_token,
      expiresAt,
      createdAt: new Date(),
    };

    this.sessions.set(userId, sessionData);
    logger.info('[OAuthManager] Stored session for user', { userId });
  }

  /**
   * Get session data
   */
  getSession(userId: string): SessionData | undefined {
    return this.sessions.get(userId);
  }

  /**
   * Check if session is valid (not expired)
   */
  isSessionValid(userId: string): boolean {
    const session = this.sessions.get(userId);
    if (!session) {
      return false;
    }

    if (!session.expiresAt) {
      return true; // No expiration set
    }

    // Add 5 minute buffer
    return session.expiresAt.getTime() > Date.now() + 5 * 60 * 1000;
  }

  /**
   * Get valid access token (refresh if needed)
   */
  async getValidAccessToken(userId: string): Promise<string | null> {
    const session = this.sessions.get(userId);
    if (!session) {
      logger.warn('[OAuthManager] No session found for user', { userId });
      return null;
    }

    // Check if token is still valid
    if (this.isSessionValid(userId)) {
      return session.accessToken;
    }

    // Token expired, try to refresh
    if (!session.refreshToken) {
      logger.warn('[OAuthManager] No refresh token available for user', { userId });
      return null;
    }

    try {
      const newTokens = await this.refreshAccessToken(session.refreshToken);
      this.storeSession(userId, newTokens);
      return newTokens.access_token;
    } catch (error) {
      logger.error('[OAuthManager] Failed to refresh token for user', { userId, error });
      return null;
    }
  }

  /**
   * Remove session
   */
  removeSession(userId: string): void {
    this.sessions.delete(userId);
    logger.info('[OAuthManager] Removed session for user', { userId });
  }

  /**
   * Get all active sessions
   */
  getActiveSessions(): string[] {
    return Array.from(this.sessions.keys());
  }
}

// Singleton instance
export const oauthManager = new OAuthManager();


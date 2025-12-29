import { google } from 'googleapis';
import OAuthToken from '../models/OAuthToken.js';
import dotenv from 'dotenv';

dotenv.config();

const GOOGLE_CLIENT_ID = process.env.GOOGLE_CLIENT_ID;
const GOOGLE_CLIENT_SECRET = process.env.GOOGLE_CLIENT_SECRET;
const FRONTEND_URL = process.env.FRONTEND_URL || 'http://localhost:5173';

class TokenManager {
  constructor() {
    this.oauth2Client = new google.auth.OAuth2(
      GOOGLE_CLIENT_ID,
      GOOGLE_CLIENT_SECRET,
      FRONTEND_URL
    );
  }

  /**
   * Get valid access token for a user, refreshing if necessary
   * @param {string} userId - User ID
   * @param {string} provider - OAuth provider (default: 'google')
   * @returns {Promise<string>} - Valid access token
   */
  async getValidAccessToken(userId, provider = 'google') {
    try {
      // Get token from database
      const tokenRecord = await OAuthToken.findOne({
        where: {
          userId,
          provider,
        },
      });

      if (!tokenRecord) {
        throw new Error(`No OAuth token found for user ${userId} with provider ${provider}`);
      }

      // Check if token is expired or will expire soon (within 5 minutes)
      const now = new Date();
      const expiresAt = tokenRecord.expiresAt ? new Date(tokenRecord.expiresAt) : null;
      const fiveMinutesFromNow = new Date(now.getTime() + 5 * 60 * 1000);

      // If token is expired or will expire soon, refresh it
      if (!expiresAt || expiresAt <= fiveMinutesFromNow) {
        if (!tokenRecord.refreshToken) {
          throw new Error('Token expired and no refresh token available');
        }

        console.log(`🔄 Refreshing token for user ${userId}`);
        const refreshedToken = await this.refreshAccessToken(tokenRecord.refreshToken);
        
        // Update token in database
        await this.updateToken(userId, provider, refreshedToken);
        
        return refreshedToken.access_token;
      }

      return tokenRecord.accessToken;
    } catch (error) {
      console.error('Error getting valid access token:', error);
      throw error;
    }
  }

  /**
   * Refresh an access token using refresh token
   * @param {string} refreshToken - Refresh token
   * @returns {Promise<Object>} - New token object
   */
  async refreshAccessToken(refreshToken) {
    try {
      this.oauth2Client.setCredentials({
        refresh_token: refreshToken,
      });

      const { credentials } = await this.oauth2Client.refreshAccessToken();
      return credentials;
    } catch (error) {
      console.error('Error refreshing access token:', error);
      throw new Error(`Failed to refresh access token: ${error.message}`);
    }
  }

  /**
   * Store or update OAuth tokens in database
   * @param {string} userId - User ID
   * @param {string} provider - OAuth provider
   * @param {Object} tokens - Token object from OAuth provider
   * @returns {Promise<OAuthToken>} - Token record
   */
  async storeTokens(userId, provider, tokens) {
    try {
      const expiresAt = tokens.expiry_date
        ? new Date(tokens.expiry_date)
        : tokens.expires_in
        ? new Date(Date.now() + tokens.expires_in * 1000)
        : null;

      // Find existing token record
      let tokenRecord = await OAuthToken.findOne({
        where: { userId, provider },
      });

      // Prepare token update data
      const tokenData = {
        accessToken: tokens.access_token,
        expiresAt,
        tokenType: tokens.token_type || 'Bearer',
        scope: tokens.scope || null,
      };

      // Only update refresh_token if provided by Google
      // This is important because Google only sends refresh_token on first authorization
      // or when using prompt: 'consent'. If not provided, preserve existing refresh_token.
      if (tokens.refresh_token) {
        tokenData.refreshToken = tokens.refresh_token;
      }

      if (tokenRecord) {
        // Update existing record, preserving refresh_token if not provided
        Object.assign(tokenRecord, tokenData);
        await tokenRecord.save();
      } else {
        // Create new record
        tokenRecord = await OAuthToken.create({
          userId,
          provider,
          ...tokenData,
          refreshToken: tokens.refresh_token || null,
        });
      }

      return tokenRecord;
    } catch (error) {
      console.error('Error storing tokens:', error);
      throw error;
    }
  }

  /**
   * Update existing token record
   * @param {string} userId - User ID
   * @param {string} provider - OAuth provider
   * @param {Object} tokens - New token object
   * @returns {Promise<OAuthToken>} - Updated token record
   */
  async updateToken(userId, provider, tokens) {
    try {
      const expiresAt = tokens.expiry_date
        ? new Date(tokens.expiry_date)
        : tokens.expires_in
        ? new Date(Date.now() + tokens.expires_in * 1000)
        : null;

      const tokenRecord = await OAuthToken.findOne({
        where: { userId, provider },
      });

      if (!tokenRecord) {
        throw new Error(`Token record not found for user ${userId} with provider ${provider}`);
      }

      // Update only provided fields
      if (tokens.access_token) tokenRecord.accessToken = tokens.access_token;
      if (tokens.refresh_token) tokenRecord.refreshToken = tokens.refresh_token;
      if (expiresAt) tokenRecord.expiresAt = expiresAt;
      if (tokens.token_type) tokenRecord.tokenType = tokens.token_type;
      if (tokens.scope) tokenRecord.scope = tokens.scope;

      await tokenRecord.save();
      return tokenRecord;
    } catch (error) {
      console.error('Error updating token:', error);
      throw error;
    }
  }

  /**
   * Get OAuth2 client with valid credentials for a user
   * @param {string} userId - User ID
   * @param {string} provider - OAuth provider
   * @returns {Promise<google.auth.OAuth2Client>} - Configured OAuth2 client
   */
  async getOAuth2Client(userId, provider = 'google') {
    const accessToken = await this.getValidAccessToken(userId, provider);
    
    this.oauth2Client.setCredentials({
      access_token: accessToken,
    });

    return this.oauth2Client;
  }

  /**
   * Delete tokens for a user
   * @param {string} userId - User ID
   * @param {string} provider - OAuth provider (optional, deletes all if not provided)
   * @returns {Promise<number>} - Number of deleted records
   */
  async deleteTokens(userId, provider = null) {
    try {
      const whereClause = { userId };
      if (provider) {
        whereClause.provider = provider;
      }

      const deletedCount = await OAuthToken.destroy({
        where: whereClause,
      });

      return deletedCount;
    } catch (error) {
      console.error('Error deleting tokens:', error);
      throw error;
    }
  }

  /**
   * Check if user has valid tokens
   * @param {string} userId - User ID
   * @param {string} provider - OAuth provider
   * @returns {Promise<boolean>} - True if valid tokens exist
   */
  async hasValidTokens(userId, provider = 'google') {
    try {
      const tokenRecord = await OAuthToken.findOne({
        where: { userId, provider },
      });

      if (!tokenRecord) {
        return false;
      }

      // Check if token is expired
      if (tokenRecord.expiresAt) {
        const now = new Date();
        const expiresAt = new Date(tokenRecord.expiresAt);
        return expiresAt > now;
      }

      // If no expiry date, assume valid (but should have refresh token)
      return !!tokenRecord.refreshToken;
    } catch (error) {
      console.error('Error checking token validity:', error);
      return false;
    }
  }
}

export default new TokenManager();


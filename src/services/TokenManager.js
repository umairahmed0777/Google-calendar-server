import { google } from 'googleapis';
import OAuthToken from '../models/OAuthToken.js';
import dotenv from 'dotenv';

dotenv.config();

const GOOGLE_CLIENT_ID = process.env.GOOGLE_CLIENT_ID;
const GOOGLE_CLIENT_SECRET = process.env.GOOGLE_CLIENT_SECRET;
const MICROSOFT_CLIENT_ID = process.env.MICROSOFT_CLIENT_ID;
const MICROSOFT_CLIENT_SECRET = process.env.MICROSOFT_CLIENT_SECRET;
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
      // Ensure userId is a string (UUIDs from Sequelize might be objects)
      const userIdString = userId?.toString() || userId;
      console.log(`🔍 Looking for tokens - userId: ${userIdString} (type: ${typeof userIdString}), provider: ${provider}`);
      
      // Get token from database - try both string and UUID format
      let tokenRecord = await OAuthToken.findOne({
        where: {
          userId: userIdString,
          provider,
        },
      });


      if (!tokenRecord) {
        // Try to find all tokens for debugging
        const allTokens = await OAuthToken.findAll({
          where: { provider },
          attributes: ['userId', 'id', 'createdAt'],
        });
        console.error(`❌ No OAuth token found for user ${userIdString} with provider ${provider}`);
        console.log(`📊 Found ${allTokens.length} tokens for provider ${provider}:`, 
          allTokens.map(t => ({ 
            userId: t.userId, 
            userIdType: typeof t.userId,
            userIdString: t.userId?.toString(),
            id: t.id 
          }))
        );
        throw new Error(`No OAuth token found. Please sign in again.`);
      }
      
      console.log(`✅ Found token record for user ${userIdString}`);

      // Check if token is expired or will expire soon (within 5 minutes)
      const now = new Date();
      const expiresAt = tokenRecord.expiresAt ? new Date(tokenRecord.expiresAt) : null;
      const fiveMinutesFromNow = new Date(now.getTime() + 5 * 60 * 1000);

      // If token is expired or will expire soon, refresh it
      if (!expiresAt || expiresAt <= fiveMinutesFromNow) {
        if (!tokenRecord.refreshToken) {
          console.error(`❌ Token expired and no refresh token available for user ${userIdString}`);
          throw new Error('Token expired and no refresh token available. Please sign in again.');
        }

        console.log(`🔄 Refreshing token for user ${userIdString} (expiresAt: ${expiresAt}, now: ${now})`);
        try {
          const refreshedToken = await this.refreshAccessToken(tokenRecord.refreshToken, provider);
          
          if (!refreshedToken || !refreshedToken.access_token) {
            throw new Error('Refresh token returned invalid response');
          }
          
          // Update token in database
          await this.updateToken(userIdString, provider, refreshedToken);
          
          console.log(`✅ Token refreshed successfully for user ${userIdString}`);
          return refreshedToken.access_token;
        } catch (refreshError) {
          console.error(`❌ Failed to refresh token for user ${userIdString}:`, refreshError);
          console.error(`   Error details:`, refreshError.message);
          throw new Error(`Failed to refresh token: ${refreshError.message}. Please sign in again.`);
        }
      }

      console.log(`✅ Using existing valid token for user ${userIdString} (expires: ${expiresAt})`);
      return tokenRecord.accessToken;
    } catch (error) {
      console.error('Error getting valid access token:', error);
      throw error;
    }
  }

  /**
   * Refresh an access token using refresh token
   * @param {string} refreshToken - Refresh token
   * @param {string} provider - OAuth provider ('google' or 'outlook')
   * @returns {Promise<Object>} - New token object
   */
  async refreshAccessToken(refreshToken, provider = 'google') {
    try {
      if (provider === 'google' || provider === 'microsoft' || provider === 'outlook' || provider === 'teams') {
        // Handle Microsoft/Outlook token refresh
        if (provider === 'microsoft' || provider === 'outlook' || provider === 'teams') {
          return await this._refreshMicrosoftToken(refreshToken);
        }
        
        // Handle Google token refresh
        this.oauth2Client.setCredentials({
          refresh_token: refreshToken,
        });

        const { credentials } = await this.oauth2Client.refreshAccessToken();
        return credentials;
      } else {
        throw new Error(`Unsupported provider for token refresh: ${provider}`);
      }
    } catch (error) {
      console.error('Error refreshing access token:', error);
      throw new Error(`Failed to refresh access token: ${error.message}`);
    }
  }

  /**
   * Refresh Microsoft/Outlook access token
   * @param {string} refreshToken - Microsoft refresh token
   * @returns {Promise<Object>} - New token object
   * @private
   */
  async _refreshMicrosoftToken(refreshToken) {
    try {
      const tokenUrl = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';
      
      const params = new URLSearchParams({
        client_id: MICROSOFT_CLIENT_ID,
        client_secret: MICROSOFT_CLIENT_SECRET,
        grant_type: 'refresh_token',
        refresh_token: refreshToken,
        scope: 'https://graph.microsoft.com/Calendars.ReadWrite https://graph.microsoft.com/User.Read offline_access',
      });

      const response = await fetch(tokenUrl, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded',
        },
        body: params.toString(),
      });

      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Microsoft token refresh failed: ${response.status} ${errorText}`);
      }

      const data = await response.json();
      
      // Convert Microsoft token format to standard format
      return {
        access_token: data.access_token,
        refresh_token: data.refresh_token || refreshToken, // Use existing if not provided
        expires_in: data.expires_in,
        token_type: data.token_type || 'Bearer',
        scope: data.scope,
        expiry_date: data.expires_in ? Date.now() + (data.expires_in * 1000) : null,
      };
    } catch (error) {
      console.error('Error refreshing Microsoft token:', error);
      throw error;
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
      // Ensure userId is a string
      const userIdString = userId?.toString() || userId;
      console.log(`💾 Storing tokens - userId: ${userIdString} (type: ${typeof userIdString})`);
      
      const expiresAt = tokens.expiry_date
        ? new Date(tokens.expiry_date)
        : tokens.expires_in
        ? new Date(Date.now() + tokens.expires_in * 1000)
        : null;

      // Find existing token record
      let tokenRecord = await OAuthToken.findOne({
        where: { userId: userIdString, provider },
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
        console.log(`✅ Updated existing token record for user ${userIdString}`);
      } else {
        // Create new record
        tokenRecord = await OAuthToken.create({
          userId: userIdString,
          provider,
          ...tokenData,
          refreshToken: tokens.refresh_token || null,
        });
        console.log(`✅ Created new token record for user ${userIdString}`);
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
    const userIdString = userId?.toString() || userId;
    
    // Get token record to access both access and refresh tokens
    const tokenRecord = await OAuthToken.findOne({
      where: {
        userId: userIdString,
        provider,
      },
    });

    if (!tokenRecord) {
      throw new Error(`No OAuth token found. Please sign in again.`);
    }

    // Get valid access token (will refresh if needed)
    const accessToken = await this.getValidAccessToken(userIdString, provider);
    
    // Get refresh token from database (needed for auto-refresh)
    const refreshToken = tokenRecord.refreshToken;

    // Set credentials with both access and refresh tokens
    // This allows Google client to auto-refresh if access token expires
    this.oauth2Client.setCredentials({
      access_token: accessToken,
      refresh_token: refreshToken || undefined,
    });

    console.log(`✅ OAuth2 client configured for user ${userIdString}`);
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


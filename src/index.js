import express from 'express';
import cors from 'cors';
import dotenv from 'dotenv';
import { google } from 'googleapis';
import { Op } from 'sequelize';
import { initializeDatabase } from './models/index.js';
import { runMigrations } from './utils/runMigrations.js';
import User from './models/User.js';
import TokenManager from './services/TokenManager.js';
import CalendarController from './controllers/calendarController.js';
import { CalendarError } from './calendar/errors.js';
import { errorHandler, notFoundHandler, asyncHandler } from './middleware/errorHandler.js';
import { validateEventData, validateUserId } from './middleware/validation.js';

dotenv.config();

const app = express();
const PORT = process.env.PORT || 3000;

// Google OAuth configuration
const GOOGLE_CLIENT_ID = process.env.GOOGLE_CLIENT_ID;
const GOOGLE_CLIENT_SECRET = process.env.GOOGLE_CLIENT_SECRET;
const FRONTEND_URL = process.env.FRONTEND_URL || 'http://localhost:5173';
const REDIRECT_URI = `${FRONTEND_URL}`; // Google will redirect to frontend with code

// Microsoft OAuth configuration
const MICROSOFT_CLIENT_ID = process.env.MICROSOFT_CLIENT_ID;
const MICROSOFT_CLIENT_SECRET = process.env.MICROSOFT_CLIENT_SECRET;
const MICROSOFT_REDIRECT_URI = `${FRONTEND_URL}`; // Microsoft will redirect to frontend with code

// Initialize OAuth2 client
const oauth2Client = new google.auth.OAuth2(
  GOOGLE_CLIENT_ID,
  GOOGLE_CLIENT_SECRET,
  REDIRECT_URI
);

// Middleware
app.use(cors({
  origin: process.env.FRONTEND_URL || 'http://localhost:5173',
  credentials: true,
}));
app.use(express.json());
app.use(express.urlencoded({ extended: true }));

// Routes
app.get('/', (req, res) => {
  res.json({ message: 'Google Calendar API Server is running!!!' });
});

app.get('/api/health', (req, res) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

// Get Google OAuth authorization URL
app.get('/api/auth/google', (req, res) => {
  const scopes = [
    'https://www.googleapis.com/auth/calendar',
    'https://www.googleapis.com/auth/userinfo.email',
    'https://www.googleapis.com/auth/userinfo.profile',
  ];

  const authUrl = oauth2Client.generateAuthUrl({
    access_type: 'offline',
    scope: scopes,
    prompt: 'consent', // Force consent screen to get refresh token
  });

  res.json({ authUrl });
});

// Handle OAuth callback - exchange code for tokens
app.post('/api/auth/google/callback', async (req, res) => {
  try {
    const { code, userId: providedUserId } = req.body;

    if (!code) {
      return res.status(400).json({ 
        success: false, 
        error: 'Authorization code is required' 
      });
    }

    // Exchange authorization code for tokens
    const { tokens } = await oauth2Client.getToken(code);
    
    oauth2Client.setCredentials(tokens);

    // Get user info from Google
    const oauth2 = google.oauth2({ version: 'v2', auth: oauth2Client });
    const { data: userInfo } = await oauth2.userinfo.get();

    // Find or create user in database
    let user;
    if (providedUserId) {
      // If userId is provided, find existing user
      user = await User.findByPk(providedUserId);
      if (!user) {
        return res.status(404).json({
          success: false,
          error: 'User not found',
        });
      }
      // Update user info if needed
      user.email = userInfo.email;
      user.name = userInfo.name;
      user.picture = userInfo.picture;
      if (userInfo.id && !user.googleId) {
        user.googleId = userInfo.id;
      }
      await user.save();
    } else {
      // Find user by email or Google ID, or create new one
      user = await User.findOne({
        where: {
          [Op.or]: [
            { email: userInfo.email },
            { googleId: userInfo.id },
          ],
        },
      });

      if (!user) {
        // Create new user
        user = await User.create({
          googleId: userInfo.id,
          email: userInfo.email,
          name: userInfo.name,
          picture: userInfo.picture,
        });
      } else {
        // Update existing user
        user.googleId = userInfo.id;
        user.name = userInfo.name;
        user.picture = userInfo.picture;
        await user.save();
      }
    }

    // Store tokens in database using TokenManager
    // Ensure user.id is converted to string for consistency
    const userIdString = user.id?.toString() || user.id;
    console.log(`💾 Storing tokens for user: ${userIdString} (type: ${typeof userIdString}, raw: ${user.id})`);
    await TokenManager.storeTokens(userIdString, 'google', tokens);
    console.log(`✅ Tokens stored successfully for user: ${userIdString}`);

    res.json({
      success: true,
      user: {
        id: user.id,
        email: user.email,
        name: user.name,
        picture: user.picture,
      },
    });
  } catch (error) {
    console.error('OAuth callback error:', error);
    res.status(500).json({
      success: false,
      error: error.message || 'Failed to authenticate with Google',
    });
  }
});

// Check authentication status
app.get('/api/auth/check', async (req, res) => {
  try {
    const { userId } = req.query;
    
    if (!userId) {
      return res.status(400).json({
        success: false,
        authenticated: false,
        error: 'User ID is required',
      });
    }

    const provider = req.query.provider || 'google';
    const hasTokens = await TokenManager.hasValidTokens(userId, provider);
    
    if (hasTokens) {
      return res.json({
        success: true,
        authenticated: true,
        message: 'User is authenticated',
      });
    } else {
      return res.json({
        success: false,
        authenticated: false,
        error: 'No valid tokens found. Please sign in again.',
      });
    }
  } catch (error) {
    console.error('Auth check error:', error);
    return res.status(500).json({
      success: false,
      authenticated: false,
      error: 'Failed to check authentication status',
    });
  }
});

// Get Microsoft OAuth authorization URL
app.get('/api/auth/microsoft', (req, res) => {
  try {
    if (!MICROSOFT_CLIENT_ID) {
      return res.status(500).json({
        success: false,
        error: 'Microsoft OAuth is not configured. Please set MICROSOFT_CLIENT_ID in environment variables.',
      });
    }

    const scopes = [
      'https://graph.microsoft.com/Calendars.ReadWrite',
      'https://graph.microsoft.com/User.Read',
      'offline_access',
    ];

    const params = new URLSearchParams({
      client_id: MICROSOFT_CLIENT_ID,
      response_type: 'code',
      redirect_uri: MICROSOFT_REDIRECT_URI,
      response_mode: 'query',
      scope: scopes.join(' '),
      state: 'microsoft-oauth-state', // In production, use a random state value
    });

    const authUrl = `https://login.microsoftonline.com/common/oauth2/v2.0/authorize?${params.toString()}`;

    res.json({ authUrl });
  } catch (error) {
    console.error('Microsoft OAuth URL generation error:', error);
    res.status(500).json({
      success: false,
      error: error.message || 'Failed to generate Microsoft OAuth URL',
    });
  }
});

// Handle Microsoft OAuth callback - exchange code for tokens
app.post('/api/auth/microsoft/callback', async (req, res) => {
  try {
    const { code, userId: providedUserId } = req.body;

    if (!code) {
      return res.status(400).json({ 
        success: false, 
        error: 'Authorization code is required' 
      });
    }

    if (!MICROSOFT_CLIENT_ID || !MICROSOFT_CLIENT_SECRET) {
      return res.status(500).json({
        success: false,
        error: 'Microsoft OAuth is not configured. Please set MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET in environment variables.',
      });
    }

    // Exchange authorization code for tokens
    const tokenUrl = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';
    const params = new URLSearchParams({
      client_id: MICROSOFT_CLIENT_ID,
      client_secret: MICROSOFT_CLIENT_SECRET,
      code: code,
      grant_type: 'authorization_code',
      redirect_uri: MICROSOFT_REDIRECT_URI,
      scope: 'https://graph.microsoft.com/Calendars.ReadWrite https://graph.microsoft.com/User.Read offline_access',
    });

    // Add timeout and retry logic for token exchange
    // Add timeout for token exchange to prevent hanging
    const tokenController = new AbortController();
    const tokenTimeoutId = setTimeout(() => tokenController.abort(), 30000); // 30 second timeout
    
    let tokenResponse;
    try {
      tokenResponse = await fetch(tokenUrl, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded',
        },
        body: params.toString(),
        signal: tokenController.signal,
      });
    } finally {
      clearTimeout(tokenTimeoutId);
    }

    if (!tokenResponse.ok) {
      const errorText = await tokenResponse.text();
      console.error('Microsoft token exchange error:', errorText);
      return res.status(500).json({
        success: false,
        error: 'Failed to exchange authorization code for tokens',
      });
    }

    const tokens = await tokenResponse.json();

    // Convert Microsoft token format to standard format
    const standardTokens = {
      access_token: tokens.access_token,
      refresh_token: tokens.refresh_token,
      expires_in: tokens.expires_in,
      token_type: tokens.token_type || 'Bearer',
      scope: tokens.scope,
      expiry_date: tokens.expires_in ? Date.now() + (tokens.expires_in * 1000) : null,
    };

    // Get user info from Microsoft Graph
    // Add timeout to prevent hanging
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), 30000); // 30 second timeout
    
    let userInfoResponse;
    try {
      userInfoResponse = await fetch('https://graph.microsoft.com/v1.0/me', {
        headers: {
          'Authorization': `Bearer ${tokens.access_token}`,
          'Content-Type': 'application/json',
        },
        signal: controller.signal,
      });
    } finally {
      clearTimeout(timeoutId);
    }

    if (!userInfoResponse.ok) {
      const errorText = await userInfoResponse.text();
      console.error('Microsoft user info error:', errorText);
      return res.status(500).json({
        success: false,
        error: 'Failed to get user information from Microsoft',
      });
    }

    const userInfo = await userInfoResponse.json();

    // Find or create user in database
    let user;
    if (providedUserId) {
      // If userId is provided, find existing user
      user = await User.findByPk(providedUserId);
      if (!user) {
        return res.status(404).json({
          success: false,
          error: 'User not found',
        });
      }
      // Update user info if needed
      user.email = userInfo.mail || userInfo.userPrincipalName;
      user.name = userInfo.displayName;
      user.picture = userInfo.photo || null;
      await user.save();
    } else {
      // Find user by email or create new one
      user = await User.findOne({
        where: {
          email: userInfo.mail || userInfo.userPrincipalName,
        },
      });

      if (!user) {
        // Create new user
        user = await User.create({
          email: userInfo.mail || userInfo.userPrincipalName,
          name: userInfo.displayName,
          picture: userInfo.photo || null,
        });
      } else {
        // Update existing user
        user.name = userInfo.displayName;
        user.picture = userInfo.photo || null;
        await user.save();
      }
    }

    // Store tokens in database using TokenManager
    console.log(`💾 Storing tokens for user: ${user.id} (type: ${typeof user.id}, raw: ${user.id})`);
    await TokenManager.storeTokens(user.id, 'outlook', standardTokens);
    console.log(`✅ Tokens stored successfully for user: ${user.id}`);

    res.json({
      success: true,
      user: {
        id: user.id,
        email: user.email,
        name: user.name,
        picture: user.picture,
      },
      message: 'Successfully authenticated with Microsoft',
    });
  } catch (error) {
    console.error('Microsoft OAuth callback error:', error);
    
    // Handle specific timeout errors
    if (error.name === 'AbortError' || error.code === 'UND_ERR_CONNECT_TIMEOUT' || error.message?.includes('timeout')) {
      return res.status(504).json({
        success: false,
        error: 'Connection timeout. Please check your internet connection and try again. If the problem persists, Microsoft services may be temporarily unavailable.',
      });
    }
    
    res.status(500).json({
      success: false,
      error: error.message || 'Failed to authenticate with Microsoft',
    });
  }
});

// Sign out endpoint
app.post('/api/auth/signout', async (req, res) => {
  try {
    const { userId } = req.body;
    
    if (!userId) {
      return res.status(400).json({
        success: false,
        error: 'User ID is required',
      });
    }

    // Delete tokens from database
    await TokenManager.deleteTokens(userId, 'google');

    res.json({ success: true, message: 'Signed out successfully' });
  } catch (error) {
    console.error('Sign out error:', error);
    res.status(500).json({
      success: false,
      error: 'Failed to sign out',
    });
  }
});

// Calendar Routes - Provider-agnostic
// All routes use CalendarController which uses CalendarFactory

// Create calendar event
app.post('/api/calendar/events', 
  validateUserId,
  validateEventData,
  asyncHandler(async (req, res) => {
    const { userId, provider = 'google', ...eventData } = req.body;
    console.log(`📝 POST /api/calendar/events - userId: ${userId}, provider: ${provider}`);
    const result = await CalendarController.createEvent(userId, provider, eventData);
    
    if (result.success) {
      return res.status(201).json(result);
    } else {
      console.log(`❌ Event creation failed: ${result.error}, code: ${result.code}`);
      return res.status(result.statusCode || 500).json(result);
    }
  })
);

// Update calendar event
app.put('/api/calendar/events/:eventId',
  validateUserId,
  asyncHandler(async (req, res) => {
    const { eventId } = req.params;
    const { userId, provider = 'google', ...eventData } = req.body;
    const result = await CalendarController.updateEvent(userId, provider, eventId, eventData);
    
    if (result.success) {
      return res.json(result);
    } else {
      return res.status(result.statusCode || 500).json(result);
    }
  })
);

// Delete calendar event
app.delete('/api/calendar/events/:eventId',
  validateUserId,
  asyncHandler(async (req, res) => {
    const { eventId } = req.params;
    const { userId, provider = 'google' } = req.body;
    const result = await CalendarController.deleteEvent(userId, provider, eventId);
    
    if (result.success) {
      return res.json(result);
    } else {
      return res.status(result.statusCode || 500).json(result);
    }
  })
);

// Get calendar event by ID
app.get('/api/calendar/events/:eventId',
  validateUserId,
  asyncHandler(async (req, res) => {
    const { eventId } = req.params;
    const { userId, provider = 'google' } = req.query;
    const result = await CalendarController.getEvent(userId, provider, eventId);
    
    if (result.success) {
      return res.json(result);
    } else {
      return res.status(result.statusCode || 500).json(result);
    }
  })
);

// List calendar events
app.get('/api/calendar/events',
  validateUserId,
  asyncHandler(async (req, res) => {
    const { userId, provider = 'google', startDate, endDate, maxResults } = req.query;
    const options = {
      startDate,
      endDate,
      maxResults: maxResults ? parseInt(maxResults, 10) : undefined,
    };
    const result = await CalendarController.listEvents(userId, provider, options);
    
    if (result.success) {
      return res.json(result);
    } else {
      return res.status(result.statusCode || 500).json(result);
    }
  })
);

// 404 handler for undefined routes
app.use(notFoundHandler);

// Error handling middleware (must be last)
app.use(errorHandler);

// Initialize database and start server
const startServer = async () => {
  try {
    // Run migrations first
    console.log('🔄 Running database migrations...');
    await runMigrations();
    
    // Initialize database connection
    await initializeDatabase();
    
    // Start server
    app.listen(PORT, () => {
      console.log(`🚀 Server is running on http://localhost:${PORT}`);
      console.log(`📊 Database connected and ready`);
    });
  } catch (error) {
    console.error('❌ Failed to start server:', error);
    process.exit(1);
  }
};

startServer();


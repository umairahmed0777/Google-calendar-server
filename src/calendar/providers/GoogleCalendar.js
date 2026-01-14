import { google } from 'googleapis';
import BaseCalendar from '../base/BaseCalendar.js';
import BaseEvent from '../base/BaseEvent.js';
import {
  CalendarError,
  CalendarAuthenticationError,
  CalendarNotFoundError,
  CalendarRateLimitError,
  CalendarProviderError,
} from '../errors.js';


export default class GoogleCalendar extends BaseCalendar {
  constructor(userId, tokenManager) {
    super(userId, tokenManager);
    this.provider = 'google';
    this.calendarId = 'primary'; 
  }

  /**
   * Get authenticated Google Calendar client
   * @returns {Promise<google.calendar_v3.Calendar>}
   * @private
   */
  async _getCalendarClient() {
    try {
      const oauth2Client = await this.tokenManager.getOAuth2Client(this.userId, this.provider);
      return google.calendar({ version: 'v3', auth: oauth2Client });
    } catch (error) {
      if (error.message.includes('No OAuth token') || error.message.includes('refresh token')) {
        throw new CalendarAuthenticationError('Authentication failed. Please sign in again.');
      }
      throw new CalendarProviderError(`Failed to get calendar client: ${error.message}`, this.provider);
    }
  }

  /**
   * Handle Google API errors
   * @param {Error} error - Error from Google API
   * @private
   */
  _handleGoogleError(error) {
    // Handle 401 Unauthorized - authentication issue
    if (error.code === 401) {
      throw new CalendarAuthenticationError('Authentication failed. Please sign in again.');
    }
    
    // Handle 403 Forbidden - API not enabled or permission denied
    if (error.code === 403) {
      const errorMessage = error.message || '';
      
      // Check if it's an API not enabled error
      if (errorMessage.includes('API has not been used') || errorMessage.includes('it is disabled')) {
        throw new CalendarProviderError(
          'Google Calendar API is not enabled. Please enable it in Google Cloud Console: https://console.cloud.google.com/apis/library/calendar-json.googleapis.com',
          this.provider
        );
      }
      
      // Other 403 errors (permission denied)
      throw new CalendarProviderError(
        `Permission denied: ${errorMessage}. Please check your Google Cloud project settings.`,
        this.provider
      );
    }
    
    if (error.code === 404) {
      throw new CalendarNotFoundError('Calendar event not found.');
    }
    
    if (error.code === 429) {
      throw new CalendarRateLimitError('Rate limit exceeded. Please try again later.');
    }
    
    if (error.code >= 500) {
      throw new CalendarProviderError(`Google Calendar service error: ${error.message}`, this.provider);
    }
    
    throw new CalendarProviderError(`Google Calendar error: ${error.message}`, this.provider);
  }

  /**
   * Create a new calendar event
   * @param {Object} eventData - Event data
   * @returns {Promise<Object>} - Created event object
   */
  async addEvent(eventData) {
    try {
      this._validateEventData(eventData);
      const normalized = this._normalizeEventData(eventData);
      
      console.log(`📅 Getting calendar client for user ${this.userId}`);
      const calendar = await this._getCalendarClient();
      console.log(`✅ Calendar client obtained`);
      
      const googleEvent = {
        summary: normalized.title,
        description: normalized.description || '',
        start: {
          dateTime: normalized.start.toISOString(),
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC',
        },
        end: {
          dateTime: normalized.end.toISOString(),
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC',
        },
      };

      if (normalized.location) {
        googleEvent.location = normalized.location;
      }

      if (normalized.attendees && normalized.attendees.length > 0) {
        googleEvent.attendees = normalized.attendees.map(email => ({ email }));
      }

      console.log(`📤 Calling Google Calendar API to insert event`);
      const response = await calendar.events.insert({
        calendarId: this.calendarId,
        requestBody: googleEvent,
      });
      console.log(`✅ Event created successfully`);

      return this._formatEvent(response.data);
    } catch (error) {
      console.error(`❌ Error in addEvent:`, error);
      if (error instanceof CalendarError) {
        throw error;
      }
      // Log the actual Google API error
      if (error.response) {
        console.error(`   Google API Error:`, {
          status: error.response.status,
          statusText: error.response.statusText,
          data: error.response.data,
        });
      }
      this._handleGoogleError(error);
    }
  }

  /**
   * Update an existing calendar event
   * @param {string} eventId - Event ID
   * @param {Object} eventData - Updated event data
   * @returns {Promise<Object>} - Updated event object
   */
  async updateEvent(eventId, eventData) {
    try {
      if (!eventId) {
        throw new CalendarValidationError('Event ID is required');
      }

      const calendar = await this._getCalendarClient();
      
      // Get existing event first
      let existingEvent;
      try {
        const response = await calendar.events.get({
          calendarId: this.calendarId,
          eventId: eventId,
        });
        existingEvent = response.data;
      } catch (error) {
        if (error.code === 404) {
          throw new CalendarNotFoundError('Event not found');
        }
        throw error;
      }

      // Merge updates with existing event
      const normalized = this._normalizeEventData(eventData);
      
      const updatedEvent = {
        ...existingEvent,
        summary: normalized.title || existingEvent.summary,
        description: normalized.description !== undefined ? normalized.description : existingEvent.description,
      };

      if (normalized.start) {
        updatedEvent.start = {
          dateTime: normalized.start.toISOString(),
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC',
        };
      }

      if (normalized.end) {
        updatedEvent.end = {
          dateTime: normalized.end.toISOString(),
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC',
        };
      }

      if (normalized.location !== undefined) {
        updatedEvent.location = normalized.location;
      }

      if (normalized.attendees !== undefined) {
        updatedEvent.attendees = normalized.attendees.map(email => ({ email }));
      }

      const response = await calendar.events.update({
        calendarId: this.calendarId,
        eventId: eventId,
        requestBody: updatedEvent,
      });

      return this._formatEvent(response.data);
    } catch (error) {
      if (error instanceof CalendarError) {
        throw error;
      }
      this._handleGoogleError(error);
    }
  }

  /**
   * Delete a calendar event
   * @param {string} eventId - Event ID
   * @returns {Promise<boolean>} - True if deletion was successful
   */
  async deleteEvent(eventId) {
    try {
      if (!eventId) {
        throw new CalendarValidationError('Event ID is required');
      }

      const calendar = await this._getCalendarClient();
      
      await calendar.events.delete({
        calendarId: this.calendarId,
        eventId: eventId,
      });

      return true;
    } catch (error) {
      if (error instanceof CalendarError) {
        throw error;
      }
      if (error.code === 404) {
        throw new CalendarNotFoundError('Event not found');
      }
      this._handleGoogleError(error);
    }
  }

  /**
   * Get a calendar event by ID
   * @param {string} eventId - Event ID
   * @returns {Promise<Object>} - Event object
   */
  async getEvent(eventId) {
    try {
      if (!eventId) {
        throw new CalendarValidationError('Event ID is required');
      }

      const calendar = await this._getCalendarClient();
      
      const response = await calendar.events.get({
        calendarId: this.calendarId,
        eventId: eventId,
      });

      return this._formatEvent(response.data);
    } catch (error) {
      if (error instanceof CalendarError) {
        throw error;
      }
      this._handleGoogleError(error);
    }
  }

  /**
   * List calendar events
   * @param {Object} options - Query options
   * @returns {Promise<Array<Object>>} - Array of event objects
   */
  async listEvents(options = {}) {
    try {
      const calendar = await this._getCalendarClient();
      
      const queryOptions = {
        calendarId: this.calendarId,
        timeMin: options.startDate ? new Date(options.startDate).toISOString() : new Date().toISOString(),
        maxResults: options.maxResults || 10,
        singleEvents: true,
        orderBy: 'startTime',
      };

      if (options.endDate) {
        queryOptions.timeMax = new Date(options.endDate).toISOString();
      }

      const response = await calendar.events.list(queryOptions);

      return (response.data.items || []).map(event => this._formatEvent(event));
    } catch (error) {
      if (error instanceof CalendarError) {
        throw error;
      }
      this._handleGoogleError(error);
    }
  }

  /**
   * Convert Google Calendar event format to BaseEvent
   * @param {Object} googleEvent - Google Calendar event object
   * @returns {BaseEvent} - Normalized BaseEvent instance
   * @private
   */
  _convertFromGoogleFormat(googleEvent) {
    const eventData = {
      id: googleEvent.id,
      title: googleEvent.summary || '',
      description: googleEvent.description || '',
      location: googleEvent.location || '',
      attendees: (googleEvent.attendees || []).map(a => a.email),
      created: googleEvent.created || null,
      updated: googleEvent.updated || null,
      htmlLink: googleEvent.htmlLink || null,
    };

    // Handle date/time fields
    if (googleEvent.start?.dateTime) {
      eventData.start = new Date(googleEvent.start.dateTime);
      eventData.allDay = false;
      eventData.timeZone = googleEvent.start.timeZone || null;
    } else if (googleEvent.start?.date) {
      // All-day event
      eventData.start = new Date(googleEvent.start.date);
      eventData.allDay = true;
      eventData.timeZone = googleEvent.start.timeZone || null;
    }

    if (googleEvent.end?.dateTime) {
      eventData.end = new Date(googleEvent.end.dateTime);
    } else if (googleEvent.end?.date) {
      eventData.end = new Date(googleEvent.end.date);
    }

    // Handle recurrence
    if (googleEvent.recurrence) {
      eventData.recurrence = googleEvent.recurrence;
    }

    // Handle reminders
    if (googleEvent.reminders) {
      eventData.reminders = googleEvent.reminders;
    }

    // Handle color
    if (googleEvent.colorId) {
      eventData.color = googleEvent.colorId;
    }

    return BaseEvent.fromRaw(eventData);
  }

  /**
   * Format Google Calendar event to standard format
   * @param {Object} googleEvent - Google Calendar event object
   * @returns {Object} - Formatted event object (normalized via BaseEvent)
   * @private
   */
  _formatEvent(googleEvent) {
    // Convert to BaseEvent first, then to JSON for consistent format
    const baseEvent = this._convertFromGoogleFormat(googleEvent);
    return {
      ...baseEvent.toJSON(),
      provider: this.provider,
    };
  }
}


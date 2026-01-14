import { Client } from '@microsoft/microsoft-graph-client';
import BaseCalendar from '../base/BaseCalendar.js';
import BaseEvent from '../base/BaseEvent.js';
import {
  CalendarError,
  CalendarAuthenticationError,
  CalendarNotFoundError,
  CalendarRateLimitError,
  CalendarProviderError,
} from '../errors.js';


export default class OutlookCalendar extends BaseCalendar {
  constructor(userId, tokenManager) {
    super(userId, tokenManager);
    this.provider = 'outlook';
    this.calendarId = null; 
  }

  /**
   * Get authenticated Microsoft Graph client
   * @returns {Promise<Client>} - Microsoft Graph client
   * @private
   */
  async _getGraphClient() {
    try {
      const accessToken = await this.tokenManager.getValidAccessToken(this.userId, this.provider);
      
      // Create auth provider function that returns the token
      // Microsoft Graph Client expects a function that returns a Promise<string>
      const authProvider = (done) => {
        // Return the access token via callback
        done(null, accessToken);
      };

      // Create Graph client with authentication provider
      const client = Client.init({
        authProvider: authProvider,
      });

      return client;
    } catch (error) {
      if (error.message.includes('No OAuth token') || error.message.includes('refresh token')) {
        throw new CalendarAuthenticationError('Authentication failed. Please sign in again.');
      }
      throw new CalendarProviderError(`Failed to get Graph client: ${error.message}`, this.provider);
    }
  }

  /**
   * Handle Microsoft Graph API errors
   * @param {Error} error - Error from Microsoft Graph API
   * @private
   */
  _handleGraphError(error) {
    const statusCode = error.statusCode || error.code || 500;
    
    if (statusCode === 401 || statusCode === 403) {
      throw new CalendarAuthenticationError('Authentication failed. Please sign in again.');
    }
    
    if (statusCode === 404) {
      throw new CalendarNotFoundError('Calendar event not found.');
    }
    
    if (statusCode === 429) {
      throw new CalendarRateLimitError('Rate limit exceeded. Please try again later.');
    }
    
    if (statusCode >= 500) {
      throw new CalendarProviderError(`Microsoft Graph service error: ${error.message}`, this.provider);
    }
    
    throw new CalendarProviderError(`Microsoft Graph error: ${error.message}`, this.provider);
  }

  /**
   * Convert BaseEvent to Microsoft Graph API format
   * @param {BaseEvent} baseEvent - Normalized event
   * @returns {Object} - Microsoft Graph API event format
   * @private
   */
  _convertToGraphFormat(baseEvent) {
    const graphEvent = {
      subject: baseEvent.title,
      body: {
        contentType: 'text', // Use plain text instead of HTML
        content: this._stripHtml(baseEvent.description || ''), // Strip any HTML before sending
      },
    };

    const timeZone = baseEvent.getTimeZone();

    // Handle date/time
    if (baseEvent.isAllDay()) {
      // All-day events in Microsoft Graph use dateTime but with date only
      graphEvent.start = {
        dateTime: baseEvent.start.toISOString().split('T')[0],
        timeZone: timeZone,
      };
      graphEvent.end = {
        dateTime: baseEvent.end.toISOString().split('T')[0],
        timeZone: timeZone,
      };
      graphEvent.isAllDay = true;
    } else {
      graphEvent.start = {
        dateTime: baseEvent.start.toISOString(),
        timeZone: timeZone,
      };
      graphEvent.end = {
        dateTime: baseEvent.end.toISOString(),
        timeZone: timeZone,
      };
      graphEvent.isAllDay = false;
    }

    if (baseEvent.location) {
      graphEvent.location = {
        displayName: baseEvent.location,
      };
    }

    if (baseEvent.attendees && baseEvent.attendees.length > 0) {
      graphEvent.attendees = baseEvent.attendees.map(email => ({
        emailAddress: {
          address: email,
        },
        type: 'required',
      }));
    }

    if (baseEvent.recurrence) {
      graphEvent.recurrence = baseEvent.recurrence;
    }

    if (baseEvent.reminders) {
      // Microsoft Graph uses reminderMinutesBeforeStart
      if (baseEvent.reminders.useDefault !== undefined) {
        graphEvent.isReminderOn = !baseEvent.reminders.useDefault;
      }
      if (baseEvent.reminders.overrides && baseEvent.reminders.overrides.length > 0) {
        graphEvent.reminderMinutesBeforeStart = baseEvent.reminders.overrides[0].minutes || 15;
      }
    }

    return graphEvent;
  }

  /**
   * Strip HTML tags from text
   * @param {string} html - HTML string
   * @returns {string} - Plain text without HTML tags
   * @private
   */
  _stripHtml(html) {
    if (!html || typeof html !== 'string') {
      return '';
    }
    // Remove HTML tags and decode HTML entities
    return html
      .replace(/<[^>]*>/g, '') // Remove HTML tags
      .replace(/&nbsp;/g, ' ') // Replace &nbsp; with space
      .replace(/&amp;/g, '&') // Decode &amp;
      .replace(/&lt;/g, '<') // Decode &lt;
      .replace(/&gt;/g, '>') // Decode &gt;
      .replace(/&quot;/g, '"') // Decode &quot;
      .replace(/&#39;/g, "'") // Decode &#39;
      .replace(/&apos;/g, "'") // Decode &apos;
      .trim();
  }

  /**
   * Convert Microsoft Graph event format to BaseEvent
   * @param {Object} graphEvent - Microsoft Graph event object
   * @returns {BaseEvent} - Normalized BaseEvent instance
   * @private
   */
  _convertFromGraphFormat(graphEvent) {
    // Always strip HTML from description to ensure no HTML is stored
    // Microsoft Graph may return HTML even if we send plain text
    const rawDescription = graphEvent.body?.content || '';
    const description = this._stripHtml(rawDescription);
    
    const eventData = {
      id: graphEvent.id,
      title: graphEvent.subject || '',
      description: description,
      location: graphEvent.location?.displayName || '',
      attendees: (graphEvent.attendees || []).map(a => a.emailAddress?.address || a.emailAddress),
      recurrence: graphEvent.recurrence || null,
      created: graphEvent.createdDateTime || null,
      updated: graphEvent.lastModifiedDateTime || null,
      htmlLink: graphEvent.webLink || null,
    };

    // Handle date/time fields
    if (graphEvent.start?.dateTime) {
      eventData.start = new Date(graphEvent.start.dateTime);
      eventData.allDay = graphEvent.isAllDay || false;
      eventData.timeZone = graphEvent.start.timeZone;
    }

    if (graphEvent.end?.dateTime) {
      eventData.end = new Date(graphEvent.end.dateTime);
    }

    // Handle reminders
    if (graphEvent.reminderMinutesBeforeStart !== undefined) {
      eventData.reminders = {
        useDefault: !graphEvent.isReminderOn,
        overrides: [{
          method: 'popup',
          minutes: graphEvent.reminderMinutesBeforeStart,
        }],
      };
    }

    return BaseEvent.fromRaw(eventData);
  }

  /**
   * Create a new calendar event
   * @param {Object} eventData - Event data
   * @returns {Promise<Object>} - Created event object
   */
  async addEvent(eventData) {
    try {
      this._validateEventData(eventData);
      const normalizedEvent = this._normalizeEventData(eventData);
      
      // Convert normalized event to BaseEvent instance
      const baseEvent = BaseEvent.fromRaw(normalizedEvent);
      
      console.log(`📅 Getting Graph client for user ${this.userId}`);
      const client = await this._getGraphClient();
      console.log(`✅ Graph client obtained`);
      
      // Convert BaseEvent to Microsoft Graph format
      const graphEvent = this._convertToGraphFormat(baseEvent);

      console.log(`📤 Calling Microsoft Graph API to create event`);
      
      // Create event in user's default calendar
      const response = await client
        .api('/me/events')
        .post(graphEvent);
      
      console.log(`✅ Event created successfully`);

      return this._formatEvent(response);
    } catch (error) {
      console.error(`❌ Error in addEvent:`, error);
      if (error instanceof CalendarError) {
        throw error;
      }
      // Log the actual Graph API error
      if (error.statusCode) {
        console.error(`   Microsoft Graph API Error:`, {
          statusCode: error.statusCode,
          code: error.code,
          message: error.message,
        });
      }
      this._handleGraphError(error);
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

      const client = await this._getGraphClient();
      
      // Get existing event first
      let existingEvent;
      try {
        existingEvent = await client
          .api(`/me/events/${eventId}`)
          .get();
      } catch (error) {
        if (error.statusCode === 404) {
          throw new CalendarNotFoundError('Event not found');
        }
        throw error;
      }

      // Convert existing event to BaseEvent for merging
      const existingBaseEvent = this._convertFromGraphFormat(existingEvent);
      
      // Merge updates with existing event using BaseEvent
      const normalizedEvent = this._normalizeEventData(eventData);
      const mergedEvent = existingBaseEvent.update(normalizedEvent.toJSON());
      
      // Convert merged BaseEvent back to Graph format
      const updatedEvent = this._convertToGraphFormat(mergedEvent);

      console.log(`📤 Calling Microsoft Graph API to update event`);
      const response = await client
        .api(`/me/events/${eventId}`)
        .patch(updatedEvent);

      return this._formatEvent(response);
    } catch (error) {
      if (error instanceof CalendarError) {
        throw error;
      }
      this._handleGraphError(error);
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

      const client = await this._getGraphClient();
      
      await client
        .api(`/me/events/${eventId}`)
        .delete();

      return true;
    } catch (error) {
      if (error instanceof CalendarError) {
        throw error;
      }
      if (error.statusCode === 404) {
        throw new CalendarNotFoundError('Event not found');
      }
      this._handleGraphError(error);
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

      const client = await this._getGraphClient();
      
      const response = await client
        .api(`/me/events/${eventId}`)
        .get();

      return this._formatEvent(response);
    } catch (error) {
      if (error instanceof CalendarError) {
        throw error;
      }
      this._handleGraphError(error);
    }
  }

  /**
   * List calendar events
   * @param {Object} options - Query options
   * @returns {Promise<Array<Object>>} - Array of event objects
   */
  async listEvents(options = {}) {
    try {
      const client = await this._getGraphClient();
      
      let request = client
        .api('/me/events')
        .select('id,subject,body,start,end,location,attendees,isAllDay,recurrence,reminderMinutesBeforeStart,isReminderOn,createdDateTime,lastModifiedDateTime,webLink')
        .orderby('start/dateTime')
        .top(options.maxResults || 50);

      // Build filter for date range - filter by start date only
      // This ensures we only get events that START within the week
      if (options.startDate && options.endDate) {
        const startDate = new Date(options.startDate);
        const endDate = new Date(options.endDate);
        
        // Set to start and end of day for accurate comparison
        startDate.setHours(0, 0, 0, 0);
        endDate.setHours(23, 59, 59, 999);
        
        const startDateTime = startDate.toISOString();
        const endDateTime = endDate.toISOString();
        
        // Filter: events where start date is within the range
        // For timed events: start/dateTime >= startDate AND start/dateTime <= endDate
        // Note: Microsoft Graph filter syntax is limited, so we'll do client-side filtering
        // But we can still use a basic filter to reduce the result set
        request = request.filter(`start/dateTime ge '${startDateTime}' and start/dateTime le '${endDateTime}'`);
      } else if (options.startDate) {
        const startDateTime = new Date(options.startDate).toISOString();
        request = request.filter(`start/dateTime ge '${startDateTime}'`);
      } else if (options.endDate) {
        const endDateTime = new Date(options.endDate).toISOString();
        request = request.filter(`start/dateTime le '${endDateTime}'`);
      }

      const response = await request.get();
      const events = response.value || [];

      // Client-side filtering to ensure events are strictly within the week
      // This handles all-day events and edge cases where Microsoft Graph might return overlapping events
      let filteredEvents = events;
      if (options.startDate && options.endDate) {
        const weekStart = new Date(options.startDate);
        const weekEnd = new Date(options.endDate);
        weekStart.setHours(0, 0, 0, 0);
        weekEnd.setHours(23, 59, 59, 999);

        filteredEvents = events.filter(event => {
          // Get event start date (handle both timed and all-day events)
          let eventStart = null;
          
          if (event.start?.dateTime) {
            // Timed event
            eventStart = new Date(event.start.dateTime);
          } else if (event.start?.date) {
            // All-day event
            eventStart = new Date(event.start.date);
            eventStart.setHours(0, 0, 0, 0);
          } else if (event.isAllDay && event.start) {
            // Fallback for all-day events
            eventStart = new Date(event.start);
            eventStart.setHours(0, 0, 0, 0);
          }

          if (!eventStart || isNaN(eventStart.getTime())) {
            return false;
          }

          // Only include events that START within the week range
          // This ensures we don't show events from previous weeks that might overlap
          return eventStart >= weekStart && eventStart <= weekEnd;
        });
      }

      return filteredEvents.map(event => this._formatEvent(event));
    } catch (error) {
      if (error instanceof CalendarError) {
        throw error;
      }
      this._handleGraphError(error);
    }
  }

  /**
   * Format Microsoft Graph event to standard format
   * @param {Object} graphEvent - Microsoft Graph event object
   * @returns {Object} - Formatted event object
   * @private
   */
  _formatEvent(graphEvent) {
    // Convert to BaseEvent first, then to JSON for consistent format
    const baseEvent = this._convertFromGraphFormat(graphEvent);
    return {
      ...baseEvent.toJSON(),
      provider: this.provider,
    };
  }
}


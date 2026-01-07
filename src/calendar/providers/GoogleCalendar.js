import { google } from 'googleapis';
import BaseCalendar from '../base/BaseCalendar.js';
import BaseEvent from '../base/BaseEvent.js';
import Recurrence from '../base/Recurrence.js';
import {
  CalendarError,
  CalendarAuthenticationError,
  CalendarNotFoundError,
  CalendarRateLimitError,
  CalendarProviderError,
  CalendarValidationError,
} from '../errors.js';


export default class GoogleCalendar extends BaseCalendar {
  constructor(userId, tokenManager) {
    super(userId, tokenManager);
    this.provider = 'google';
    this.calendarId = 'primary'; 
  }

  /**
   * Get Google Calendar provider capabilities
   * @returns {Object} - Capability flags
   * @static
   */
  static getCapabilities() {
    return {
      recurrence: {
        read: true,
        write: true,
      },
    };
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
      
      // Check recurrence write support if recurrence is provided
      if (eventData.recurrence && !this.supportsRecurrenceWrite()) {
        throw new CalendarProviderError(
          'Recurrence write is not supported by this provider',
          this.provider
        );
      }
      
      const normalized = this._normalizeEventData(eventData);
      console.log(`📝 Normalized event data:`, {
        hasRecurrence: !!normalized.recurrence,
        recurrence: normalized.recurrence,
      });
      
      // Convert normalized data to BaseEvent instance
      const baseEvent = BaseEvent.fromRaw(normalized);
      console.log(`📦 BaseEvent created:`, {
        hasRecurrence: !!baseEvent.recurrence,
        recurrenceType: baseEvent.recurrence?.constructor?.name,
        recurrenceData: baseEvent.recurrence ? {
          frequency: baseEvent.recurrence.frequency,
          interval: baseEvent.recurrence.interval,
          count: baseEvent.recurrence.count,
          endDate: baseEvent.recurrence.endDate,
        } : null,
      });
      
      // Validate recurrence duration to prevent overlaps
      if (baseEvent.recurrence) {
        this._validateRecurrenceDuration(baseEvent);
      }
      
      console.log(`📅 Getting calendar client for user ${this.userId}`);
      const calendar = await this._getCalendarClient();
      console.log(`✅ Calendar client obtained`);
      
      // Convert BaseEvent to Google Calendar format (includes recurrence conversion)
      const googleEvent = this._convertToGoogleFormat(baseEvent);

      console.log(`📤 Calling Google Calendar API to insert event`);
      console.log(`📋 Google Event to be sent:`, {
        summary: googleEvent.summary,
        recurrence: googleEvent.recurrence,
        start: googleEvent.start,
        end: googleEvent.end,
      });
      const response = await calendar.events.insert({
        calendarId: this.calendarId,
        requestBody: googleEvent,
      });
      console.log(`✅ Event created successfully`);
      console.log(`📋 Created event response:`, {
        id: response.data.id,
        recurrence: response.data.recurrence,
        recurringEventId: response.data.recurringEventId,
      });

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

      // Convert existing event to BaseEvent for merging
      const existingBaseEvent = this._convertFromGoogleFormat(existingEvent);
      
      // Merge updates with existing event using BaseEvent
      const normalizedEvent = this._normalizeEventData(eventData);
      const mergedEvent = existingBaseEvent.update(normalizedEvent);
      
      // Validate recurrence duration if recurrence is present
      if (mergedEvent.recurrence) {
        this._validateRecurrenceDuration(mergedEvent);
      }
      
      // Convert merged BaseEvent back to Google format (includes recurrence conversion)
      const updatedEvent = this._convertToGoogleFormat(mergedEvent);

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
   * For recurring events, always deletes the entire series
   * @param {string} eventId - Event ID
   * @returns {Promise<boolean>} - True if deletion was successful
   */
  async deleteEvent(eventId) {
    try {
      if (!eventId) {
        throw new CalendarValidationError('Event ID is required');
      }

      const calendar = await this._getCalendarClient();
      
      // For recurring events, always delete the entire series
      // First, get the event to check if it's part of a recurring series
      let eventToDelete = eventId;
      
      try {
        const eventResponse = await calendar.events.get({
          calendarId: this.calendarId,
          eventId: eventId,
        });
        
        const event = eventResponse.data;
        
        // Check if this is a recurring event
        if (event.recurringEventId) {
          // This is an instance of a recurring event
          // Use the recurringEventId to delete the entire series
          eventToDelete = event.recurringEventId;
          console.log(`🗑️ [Google] Deleting entire recurring series`);
          console.log(`   Instance ID: ${eventId}`);
          console.log(`   Series Master ID: ${eventToDelete}`);
        } else if (event.recurrence) {
          // This is the master recurring event
          eventToDelete = eventId;
          console.log(`🗑️ [Google] Deleting recurring series master: ${eventToDelete}`);
        } else {
          // Regular non-recurring event
          eventToDelete = eventId;
          console.log(`🗑️ [Google] Deleting regular event: ${eventToDelete}`);
        }
      } catch (error) {
        // If we can't get the event, just try to delete with the provided ID
        console.warn('Could not fetch event details, proceeding with delete:', error.message);
        eventToDelete = eventId;
      }
      
      await calendar.events.delete({
        calendarId: this.calendarId,
        eventId: eventToDelete,
      });

      console.log(`✅ [Google] Event deleted successfully: ${eventToDelete}`);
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
   * Validate that event duration doesn't exceed recurrence interval
   * Prevents overlapping occurrences in recurring events
   * @param {BaseEvent} baseEvent - Event with recurrence
   * @throws {CalendarValidationError} - If event duration would cause overlaps
   * @private
   */
  _validateRecurrenceDuration(baseEvent) {
    if (!baseEvent.recurrence || !baseEvent.start || !baseEvent.end) {
      return; // No recurrence or missing dates, skip validation
    }

    const durationMs = baseEvent.end.getTime() - baseEvent.start.getTime();
    const recurrence = baseEvent.recurrence;
    const interval = recurrence.interval || 1;

    // Calculate maximum allowed duration based on frequency
    let maxDurationMs;
    switch (recurrence.frequency) {
      case 'daily':
        // For daily: duration must be < 24 hours * interval
        maxDurationMs = 24 * 60 * 60 * 1000 * interval;
        break;
      case 'weekly':
        // For weekly: duration must be < 7 days * interval
        maxDurationMs = 7 * 24 * 60 * 60 * 1000 * interval;
        break;
      case 'monthly':
        // For monthly: duration must be < 30 days * interval (approximate)
        maxDurationMs = 30 * 24 * 60 * 60 * 1000 * interval;
        break;
      case 'yearly':
        // For yearly: duration must be < 365 days * interval (approximate)
        maxDurationMs = 365 * 24 * 60 * 60 * 1000 * interval;
        break;
      default:
        return; // Unknown frequency, skip validation
    }

    if (durationMs >= maxDurationMs) {
      const durationHours = Math.floor(durationMs / (60 * 60 * 1000));
      const maxDurationHours = Math.floor(maxDurationMs / (60 * 60 * 1000));
      
      throw new CalendarValidationError(
        `Event duration (${durationHours} hours) is too long for ${recurrence.frequency} recurrence with interval ${interval}. ` +
        `Maximum duration is ${maxDurationHours} hours to prevent overlapping occurrences. ` +
        `Please reduce the event duration or increase the recurrence interval.`
      );
    }
  }

  /**
   * Parse Google Calendar RRULE array into unified Recurrence model
   * @param {Array<string>} rruleArray - Array of RRULE strings (e.g., ["RRULE:FREQ=DAILY;COUNT=5"])
   * @param {Date} eventStartDate - Event start date (used as recurrence startDate if not in RRULE)
   * @returns {Recurrence|null} - Unified Recurrence instance or null
   * @private
   */
  _parseRRULE(rruleArray, eventStartDate) {
    if (!rruleArray || !Array.isArray(rruleArray) || rruleArray.length === 0) {
      return null;
    }

    // Google Calendar uses RRULE format (RFC 5545)
    // Find the first RRULE (Google typically sends one, but supports multiple)
    const rruleString = rruleArray.find(rule => rule.startsWith('RRULE:'));
    if (!rruleString) {
      return null;
    }

    // Parse RRULE string (format: "RRULE:FREQ=DAILY;INTERVAL=2;COUNT=10;BYDAY=MO,WE,FR")
    const rrule = rruleString.substring(6); // Remove "RRULE:" prefix
    const params = {};
    
    rrule.split(';').forEach(param => {
      const [key, value] = param.split('=');
      if (key && value) {
        params[key.toUpperCase()] = value;
      }
    });

    // Map FREQ to our frequency
    const freqMap = {
      'DAILY': 'daily',
      'WEEKLY': 'weekly',
      'MONTHLY': 'monthly',
      'YEARLY': 'yearly',
    };
    
    const frequency = freqMap[params.FREQ];
    if (!frequency) {
      return null; // Unknown frequency
    }

    // Build recurrence data
    const recurrenceData = {
      frequency,
      interval: params.INTERVAL ? parseInt(params.INTERVAL, 10) : 1,
      startDate: eventStartDate || null,
    };

    // Handle days of week for weekly recurrence
    if (frequency === 'weekly' && params.BYDAY) {
      const dayMap = {
        'SU': 0, 'MO': 1, 'TU': 2, 'WE': 3, 'TH': 4, 'FR': 5, 'SA': 6,
      };
      recurrenceData.daysOfWeek = params.BYDAY.split(',')
        .map(day => dayMap[day.trim()])
        .filter(day => day !== undefined)
        .sort((a, b) => a - b);
    }

    // Handle end condition: COUNT or UNTIL
    if (params.COUNT) {
      recurrenceData.count = parseInt(params.COUNT, 10);
    } else if (params.UNTIL) {
      // UNTIL is in format YYYYMMDD or YYYYMMDDTHHMMSSZ
      const untilStr = params.UNTIL;
      if (untilStr.length === 8) {
        // Date only: YYYYMMDD
        const year = parseInt(untilStr.substring(0, 4), 10);
        const month = parseInt(untilStr.substring(4, 6), 10) - 1; // Month is 0-indexed
        const day = parseInt(untilStr.substring(6, 8), 10);
        recurrenceData.endDate = new Date(year, month, day);
      } else {
        // Date-time: YYYYMMDDTHHMMSSZ
        recurrenceData.endDate = new Date(untilStr.replace(/(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})Z/, '$1-$2-$3T$4:$5:$6Z'));
      }
    }

    try {
      return Recurrence.fromRaw(recurrenceData);
    } catch (error) {
      console.warn('Failed to parse RRULE:', error.message);
      return null;
    }
  }

  /**
   * Convert unified Recurrence model to Google Calendar RRULE format
   * @param {Recurrence} recurrence - Unified Recurrence instance
   * @returns {Array<string>} - Array of RRULE strings
   * @private
   */
  _generateRRULE(recurrence) {
    if (!recurrence || !(recurrence instanceof Recurrence)) {
      return null;
    }

    const freqMap = {
      'daily': 'DAILY',
      'weekly': 'WEEKLY',
      'monthly': 'MONTHLY',
      'yearly': 'YEARLY',
    };

    const freq = freqMap[recurrence.frequency];
    if (!freq) {
      return null;
    }

    // Build RRULE parts
    const parts = [`FREQ=${freq}`];

    if (recurrence.interval > 1) {
      parts.push(`INTERVAL=${recurrence.interval}`);
    }

    // Add days of week for weekly recurrence
    if (recurrence.frequency === 'weekly' && recurrence.daysOfWeek && recurrence.daysOfWeek.length > 0) {
      const dayMap = {
        0: 'SU', 1: 'MO', 2: 'TU', 3: 'WE', 4: 'TH', 5: 'FR', 6: 'SA',
      };
      const byday = recurrence.daysOfWeek.map(day => dayMap[day]).filter(Boolean).join(',');
      if (byday) {
        parts.push(`BYDAY=${byday}`);
      }
    }

    // Add end condition: COUNT or UNTIL
    // Note: Google Calendar prefers COUNT over UNTIL when both are available
    console.log(`🔍 Checking recurrence end condition:`, {
      count: recurrence.count,
      endDate: recurrence.endDate,
      countType: typeof recurrence.count,
      countValue: recurrence.count,
    });
    if (recurrence.count) {
      console.log(`✅ Adding COUNT=${recurrence.count} to RRULE`);
      parts.push(`COUNT=${recurrence.count}`);
    } else if (recurrence.endDate) {
      // Format as YYYYMMDDTHHMMSSZ
      const date = recurrence.endDate;
      const year = date.getFullYear();
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const day = String(date.getDate()).padStart(2, '0');
      const hours = String(date.getHours()).padStart(2, '0');
      const minutes = String(date.getMinutes()).padStart(2, '0');
      const seconds = String(date.getSeconds()).padStart(2, '0');
      parts.push(`UNTIL=${year}${month}${day}T${hours}${minutes}${seconds}Z`);
    }

    return [`RRULE:${parts.join(';')}`];
  }

  /**
   * Convert unified BaseEvent to Google Calendar format
   * @param {BaseEvent} baseEvent - Unified BaseEvent instance
   * @returns {Object} - Google Calendar event format
   * @private
   */
  _convertToGoogleFormat(baseEvent) {
    const googleEvent = {
      summary: baseEvent.title,
      description: baseEvent.description || '',
      start: {
        dateTime: baseEvent.start.toISOString(),
        timeZone: baseEvent.getTimeZone(),
      },
      end: {
        dateTime: baseEvent.end.toISOString(),
        timeZone: baseEvent.getTimeZone(),
      },
    };

    // Handle all-day events
    if (baseEvent.isAllDay()) {
      googleEvent.start = {
        date: baseEvent.start.toISOString().split('T')[0],
        timeZone: baseEvent.getTimeZone(),
      };
      googleEvent.end = {
        date: baseEvent.end.toISOString().split('T')[0],
        timeZone: baseEvent.getTimeZone(),
      };
    }

    if (baseEvent.location) {
      googleEvent.location = baseEvent.location;
    }

    if (baseEvent.attendees && baseEvent.attendees.length > 0) {
      googleEvent.attendees = baseEvent.attendees.map(email => ({ email }));
    }

    // Convert recurrence to RRULE format
    if (baseEvent.recurrence) {
      console.log(`🔄 Converting recurrence to RRULE:`, {
        frequency: baseEvent.recurrence.frequency,
        interval: baseEvent.recurrence.interval,
        count: baseEvent.recurrence.count,
        endDate: baseEvent.recurrence.endDate,
        daysOfWeek: baseEvent.recurrence.daysOfWeek,
      });
      const rrule = this._generateRRULE(baseEvent.recurrence);
      console.log(`📋 Generated RRULE:`, rrule);
      if (rrule) {
        googleEvent.recurrence = rrule;
      }
    }

    // Handle reminders (preserve as-is for now)
    if (baseEvent.reminders) {
      googleEvent.reminders = baseEvent.reminders;
    }

    // Handle color
    if (baseEvent.color) {
      googleEvent.colorId = baseEvent.color;
    }

    return googleEvent;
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
    let eventStartDate = null;
    if (googleEvent.start?.dateTime) {
      eventData.start = new Date(googleEvent.start.dateTime);
      eventStartDate = eventData.start;
      eventData.allDay = false;
      eventData.timeZone = googleEvent.start.timeZone || null;
    } else if (googleEvent.start?.date) {
      // All-day event
      eventData.start = new Date(googleEvent.start.date);
      eventStartDate = eventData.start;
      eventData.allDay = true;
      eventData.timeZone = googleEvent.start.timeZone || null;
    }

    if (googleEvent.end?.dateTime) {
      eventData.end = new Date(googleEvent.end.dateTime);
    } else if (googleEvent.end?.date) {
      eventData.end = new Date(googleEvent.end.date);
    }

    // Convert recurrence from RRULE to unified format
    if (googleEvent.recurrence) {
      eventData.recurrence = this._parseRRULE(googleEvent.recurrence, eventStartDate);
    }
    
    // Store recurringEventId if this is an instance of a recurring event
    // This is needed for deleting the entire series
    if (googleEvent.recurringEventId) {
      eventData.recurringEventId = googleEvent.recurringEventId;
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
    const formatted = {
      ...baseEvent.toJSON(),
      provider: this.provider,
    };
    
    // Include recurringEventId if present (for deleting series)
    // This is important for recurring event instances
    if (googleEvent.recurringEventId) {
      formatted.recurringEventId = googleEvent.recurringEventId;
    }
    
    return formatted;
  }
}


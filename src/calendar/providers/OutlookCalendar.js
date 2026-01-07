import { Client } from '@microsoft/microsoft-graph-client';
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


export default class OutlookCalendar extends BaseCalendar {
  constructor(userId, tokenManager) {
    super(userId, tokenManager);
    this.provider = 'outlook';
    this.calendarId = null; 
  }

  /**
   * Get Microsoft Graph/Outlook provider capabilities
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
    
    // Handle specific Microsoft Graph recurrence overlap error
    if (statusCode === 400 && error.code === 'ErrorOccurrenceTimeSpanTooBig') {
      throw new CalendarValidationError(
        'Event duration is too long for the recurrence pattern. ' +
        'The event duration must be shorter than the recurrence interval to prevent overlapping occurrences. ' +
        'Please reduce the event duration or increase the recurrence interval.'
      );
    }
    
    if (statusCode >= 500) {
      throw new CalendarProviderError(`Microsoft Graph service error: ${error.message}`, this.provider);
    }
    
    throw new CalendarProviderError(`Microsoft Graph error: ${error.message}`, this.provider);
  }

  /**
   * Parse Microsoft Graph recurrence object into unified Recurrence model
   * @param {Object} graphRecurrence - Microsoft Graph recurrence object
   * @param {Date} eventStartDate - Event start date (used as recurrence startDate if not in recurrence)
   * @returns {Recurrence|null} - Unified Recurrence instance or null
   * @private
   */
  _parseGraphRecurrence(graphRecurrence, eventStartDate) {
    if (!graphRecurrence || typeof graphRecurrence !== 'object') {
      return null;
    }

    const pattern = graphRecurrence.pattern;
    const range = graphRecurrence.range;

    if (!pattern || !pattern.type) {
      return null;
    }

    // Map Microsoft Graph pattern type to our frequency
    const typeMap = {
      'daily': 'daily',
      'weekly': 'weekly',
      'absoluteMonthly': 'monthly',
      'relativeMonthly': 'monthly',
      'absoluteYearly': 'yearly',
      'relativeYearly': 'yearly',
    };

    const frequency = typeMap[pattern.type];
    if (!frequency) {
      return null; // Unknown pattern type
    }

    // Build recurrence data
    const recurrenceData = {
      frequency,
      interval: pattern.interval || 1,
      startDate: eventStartDate || null,
    };

    // Handle days of week for weekly recurrence
    if (frequency === 'weekly' && pattern.daysOfWeek && Array.isArray(pattern.daysOfWeek)) {
      const dayMap = {
        'sunday': 0, 'monday': 1, 'tuesday': 2, 'wednesday': 3,
        'thursday': 4, 'friday': 5, 'saturday': 6,
      };
      recurrenceData.daysOfWeek = pattern.daysOfWeek
        .map(day => dayMap[day.toLowerCase()])
        .filter(day => day !== undefined)
        .sort((a, b) => a - b);
    }

    // Handle range (end condition)
    if (range) {
      if (range.type === 'endDate' && range.endDate) {
        recurrenceData.endDate = new Date(range.endDate);
      } else if (range.type === 'numbered' && range.numberOfOccurrences) {
        recurrenceData.count = range.numberOfOccurrences;
      }
      // If range.type === 'noEnd', no end condition is set
    }

    try {
      return Recurrence.fromRaw(recurrenceData);
    } catch (error) {
      console.warn('Failed to parse Microsoft Graph recurrence:', error.message);
      return null;
    }
  }

  /**
   * Validate that event duration doesn't exceed recurrence interval
   * Microsoft Graph requires event duration < recurrence interval to prevent overlaps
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
   * Convert unified Recurrence model to Microsoft Graph format
   * @param {Recurrence} recurrence - Unified Recurrence instance
   * @returns {Object} - Microsoft Graph recurrence object
   * @private
   */
  _generateGraphRecurrence(recurrence) {
    if (!recurrence || !(recurrence instanceof Recurrence)) {
      return null;
    }

    // Map frequency to Microsoft Graph pattern type
    // For monthly/yearly, we use absoluteMonthly/absoluteYearly as default
    const patternTypeMap = {
      'daily': 'daily',
      'weekly': 'weekly',
      'monthly': 'absoluteMonthly',
      'yearly': 'absoluteYearly',
    };

    const patternType = patternTypeMap[recurrence.frequency];
    if (!patternType) {
      return null;
    }

    const pattern = {
      type: patternType,
      interval: recurrence.interval || 1,
    };

    // Add days of week for weekly recurrence
    if (recurrence.frequency === 'weekly' && recurrence.daysOfWeek && recurrence.daysOfWeek.length > 0) {
      const dayMap = {
        0: 'sunday', 1: 'monday', 2: 'tuesday', 3: 'wednesday',
        4: 'thursday', 5: 'friday', 6: 'saturday',
      };
      pattern.daysOfWeek = recurrence.daysOfWeek
        .map(day => dayMap[day])
        .filter(Boolean);
    }

    // Build range (end condition)
    const range = {};
    if (recurrence.count) {
      range.type = 'numbered';
      range.numberOfOccurrences = recurrence.count;
    } else if (recurrence.endDate) {
      range.type = 'endDate';
      range.endDate = recurrence.endDate.toISOString().split('T')[0]; // Date only format
    } else {
      range.type = 'noEnd';
    }

    // Add start date to range if provided
    if (recurrence.startDate) {
      range.startDate = recurrence.startDate.toISOString().split('T')[0];
    }

    return {
      pattern,
      range,
    };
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

    // Convert recurrence to Microsoft Graph format
    if (baseEvent.recurrence) {
      const graphRecurrence = this._generateGraphRecurrence(baseEvent.recurrence);
      if (graphRecurrence) {
        graphEvent.recurrence = graphRecurrence;
      }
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
      created: graphEvent.createdDateTime || null,
      updated: graphEvent.lastModifiedDateTime || null,
      htmlLink: graphEvent.webLink || null,
    };

    // Handle date/time fields
    let eventStartDate = null;
    if (graphEvent.start?.dateTime) {
      eventData.start = new Date(graphEvent.start.dateTime);
      eventStartDate = eventData.start;
      eventData.allDay = graphEvent.isAllDay || false;
      eventData.timeZone = graphEvent.start.timeZone;
    }

    if (graphEvent.end?.dateTime) {
      eventData.end = new Date(graphEvent.end.dateTime);
    }

    // Convert recurrence from Microsoft Graph format to unified format
    if (graphEvent.recurrence) {
      eventData.recurrence = this._parseGraphRecurrence(graphEvent.recurrence, eventStartDate);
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
      
      // Check recurrence write support if recurrence is provided
      if (eventData.recurrence && !this.supportsRecurrenceWrite()) {
        throw new CalendarProviderError(
          'Recurrence write is not supported by this provider',
          this.provider
        );
      }
      
      const normalizedEvent = this._normalizeEventData(eventData);
      
      // Convert normalized event to BaseEvent instance
      const baseEvent = BaseEvent.fromRaw(normalizedEvent);
      
      // Validate recurrence duration to prevent overlaps (Microsoft Graph requirement)
      if (baseEvent.recurrence) {
        this._validateRecurrenceDuration(baseEvent);
      }
      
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

      // Check recurrence write support if recurrence is provided
      if (eventData.recurrence && !this.supportsRecurrenceWrite()) {
        throw new CalendarProviderError(
          'Recurrence write is not supported by this provider',
          this.provider
        );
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
      
      // Validate recurrence duration if recurrence is present (Microsoft Graph requirement)
      if (mergedEvent.recurrence) {
        this._validateRecurrenceDuration(mergedEvent);
      }
      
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
   * For recurring events, always deletes the entire series
   * @param {string} eventId - Event ID
   * @returns {Promise<boolean>} - True if deletion was successful
   */
  async deleteEvent(eventId) {
    try {
      if (!eventId) {
        throw new CalendarValidationError('Event ID is required');
      }

      const client = await this._getGraphClient();
      
      // For recurring events, always delete the entire series
      // First, get the event to check if it's part of a recurring series
      let eventToDelete = eventId;
      
      try {
        const event = await client
          .api(`/me/events/${eventId}`)
          .get();
        
        // Check if this is a recurring event
        if (event.seriesMasterId) {
          // This is an instance of a recurring event
          // Use the seriesMasterId to delete the entire series
          eventToDelete = event.seriesMasterId;
          console.log(`🗑️ [Outlook] Deleting entire recurring series`);
          console.log(`   Instance ID: ${eventId}`);
          console.log(`   Series Master ID: ${eventToDelete}`);
        } else if (event.recurrence) {
          // This is the master recurring event
          eventToDelete = eventId;
          console.log(`🗑️ [Outlook] Deleting recurring series master: ${eventToDelete}`);
        } else {
          // Regular non-recurring event
          eventToDelete = eventId;
          console.log(`🗑️ [Outlook] Deleting regular event: ${eventToDelete}`);
        }
      } catch (error) {
        // If we can't get the event, just try to delete with the provided ID
        if (error instanceof CalendarError) {
          throw error;
        }
        console.warn('Could not fetch event details, proceeding with delete:', error.message);
        eventToDelete = eventId;
      }
      
      // Perform the deletion
      await client
        .api(`/me/events/${eventToDelete}`)
        .delete();

      console.log(`✅ [Outlook] Event deleted successfully: ${eventToDelete}`);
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
        .select('id,subject,body,start,end,location,attendees,isAllDay,recurrence,reminderMinutesBeforeStart,isReminderOn,createdDateTime,lastModifiedDateTime,webLink,seriesMasterId')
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

      // Filter out series master events - we only want individual instances
      // Series masters have recurrence but no seriesMasterId
      // Instances have seriesMasterId (pointing to the master)
      // We want instances, not masters, because users should interact with specific occurrences
      const instanceEvents = events.filter(event => {
        // Include events that are instances (have seriesMasterId)
        if (event.seriesMasterId) {
          return true;
        }
        // Include events that are NOT recurring (regular events)
        if (!event.recurrence) {
          return true;
        }
        // Exclude series master events (have recurrence but no seriesMasterId)
        // These are the template events, not specific occurrences
        return false;
      });

      // Client-side filtering to ensure events are strictly within the week
      // This handles all-day events and edge cases where Microsoft Graph might return overlapping events
      let filteredEvents = instanceEvents;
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
    const formatted = {
      ...baseEvent.toJSON(),
      provider: this.provider,
    };
    
    // Include seriesMasterId if present (for deleting series)
    // This is Microsoft Graph's equivalent of recurringEventId
    if (graphEvent.seriesMasterId) {
      formatted.seriesMasterId = graphEvent.seriesMasterId;
      // Also store as recurringEventId for consistency with Google Calendar
      formatted.recurringEventId = graphEvent.seriesMasterId;
    }
    
    return formatted;
  }
}


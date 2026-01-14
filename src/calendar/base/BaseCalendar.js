import { CalendarError, CalendarValidationError } from '../errors.js';

export default class BaseCalendar {
  constructor(userId, tokenManager) {
    if (this.constructor === BaseCalendar) {
      throw new Error('BaseCalendar is abstract and cannot be instantiated directly');
    }
    
    this.userId = userId;
    this.tokenManager = tokenManager;
  }

  /**
   * Get provider capabilities
   * @returns {Object} - Capability flags
   * @static
   */
  static getCapabilities() {
    return {
      recurrence: {
        read: false,  // Override in subclasses
        write: false, // Override in subclasses
      },
    };
  }

  /**
   * Check if provider supports recurrence read
   * @returns {boolean}
   */
  supportsRecurrenceRead() {
    return this.constructor.getCapabilities().recurrence.read;
  }

  /**
   * Check if provider supports recurrence write
   * @returns {boolean}
   */
  supportsRecurrenceWrite() {
    return this.constructor.getCapabilities().recurrence.write;
  }

  /**
   * Create a new calendar event
   * @param {Object} eventData - Event data
   * @param {string} eventData.title - Event title (required)
   * @param {string} eventData.description - Event description
   * @param {Date|string} eventData.start - Event start date/time (required)
   * @param {Date|string} eventData.end - Event end date/time (required)
   * @param {string} eventData.location - Event location
   * @param {Array<string>} eventData.attendees - Array of attendee email addresses
   * @returns {Promise<Object>} - Created event object
   * @throws {CalendarError} - If event creation fails
   */
  async addEvent(eventData) {
    this._validateEventData(eventData);
    throw new Error('addEvent must be implemented by subclass');
  }

  /**
   * Update an existing calendar event
   * @param {string} eventId - Event ID
   * @param {Object} eventData - Updated event data
   * @returns {Promise<Object>} - Updated event object
   * @throws {CalendarError} - If event update fails
   */
  async updateEvent(eventId, eventData) {
    if (!eventId) {
      throw new CalendarValidationError('Event ID is required');
    }
    this._validateEventData(eventData, false); // false = allow partial updates
    throw new Error('updateEvent must be implemented by subclass');
  }

  /**
   * Delete a calendar event
   * For recurring events, always deletes the entire series
   * @param {string} eventId - Event ID
   * @returns {Promise<boolean>} - True if deletion was successful
   * @throws {CalendarError} - If event deletion fails
   */
  async deleteEvent(eventId) {
    if (!eventId) {
      throw new CalendarValidationError('Event ID is required');
    }
    throw new Error('deleteEvent must be implemented by subclass');
  }

  /**
   * Get a calendar event by ID
   * @param {string} eventId - Event ID
   * @returns {Promise<Object>} - Event object
   * @throws {CalendarError} - If event retrieval fails
   */
  async getEvent(eventId) {
    if (!eventId) {
      throw new CalendarValidationError('Event ID is required');
    }
    throw new Error('getEvent must be implemented by subclass');
  }

  /**
   * List calendar events
   * @param {Object} options - Query options
   * @param {Date|string} options.startDate - Start date for query
   * @param {Date|string} options.endDate - End date for query
   * @param {number} options.maxResults - Maximum number of results
   * @returns {Promise<Array<Object>>} - Array of event objects
   * @throws {CalendarError} - If event listing fails
   */
  async listEvents(options = {}) {
    throw new Error('listEvents must be implemented by subclass');
  }

  /**
   * Validate event data
   * @param {Object} eventData - Event data to validate
   * @param {boolean} requireAll - Whether all fields are required
   * @private
   */
  _validateEventData(eventData, requireAll = true) {
    if (!eventData || typeof eventData !== 'object') {
      throw new CalendarValidationError('Event data must be an object');
    }

    if (requireAll) {
      if (!eventData.title || typeof eventData.title !== 'string' || eventData.title.trim() === '') {
        throw new CalendarValidationError('Event title is required');
      }

      if (!eventData.start) {
        throw new CalendarValidationError('Event start date/time is required');
      }

      if (!eventData.end) {
        throw new CalendarValidationError('Event end date/time is required');
      }
    }

    // Validate dates if provided
    if (eventData.start) {
      const startDate = new Date(eventData.start);
      if (isNaN(startDate.getTime())) {
        throw new CalendarValidationError('Invalid start date format');
      }
    }

    if (eventData.end) {
      const endDate = new Date(eventData.end);
      if (isNaN(endDate.getTime())) {
        throw new CalendarValidationError('Invalid end date format');
      }
    }

    // Validate start is before end
    if (eventData.start && eventData.end) {
      const startDate = new Date(eventData.start);
      const endDate = new Date(eventData.end);
      if (startDate >= endDate) {
        throw new CalendarValidationError('Event end time must be after start time');
      }
    }

    // Validate attendees if provided
    if (eventData.attendees && !Array.isArray(eventData.attendees)) {
      throw new CalendarValidationError('Attendees must be an array');
    }
  }

  /**
   * Normalize event data to a standard format
   * @param {Object} eventData - Raw event data
   * @returns {Object} - Normalized event data
   * @protected
   */
  _normalizeEventData(eventData) {
    return {
      title: eventData.title?.trim() || '',
      description: eventData.description?.trim() || '',
      start: eventData.start ? new Date(eventData.start) : null,
      end: eventData.end ? new Date(eventData.end) : null,
      location: eventData.location?.trim() || '',
      attendees: Array.isArray(eventData.attendees) ? eventData.attendees : [],
      // Recurrence is preserved as-is (should already be in unified format from provider conversion)
      // If provided, it will be converted to Recurrence instance in BaseEvent constructor
      recurrence: eventData.recurrence || null,
    };
  }
}


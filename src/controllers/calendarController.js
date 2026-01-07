import CalendarModule from '../calendar/index.js';
import { CalendarError } from '../calendar/errors.js';

/**
 * Calendar Controller
 * Provider-agnostic controller for calendar operations
 * Uses CalendarModule factory - no Google-specific code here
 */
export default class CalendarController {
  /**
   * Create a new calendar event
   * @param {string} userId - User ID
   * @param {string} provider - Calendar provider (default: 'google')
   * @param {Object} eventData - Event data
   * @returns {Promise<Object>} - Created event
   */
  static async createEvent(userId, provider, eventData) {
    try {
      console.log(`📅 Creating event for user: ${userId}, provider: ${provider}`);
      console.log(`📋 Event data received:`, {
        title: eventData.title,
        hasRecurrence: !!eventData.recurrence,
        recurrence: eventData.recurrence,
      });
      const calendar = CalendarModule.create(userId, provider);
      const event = await calendar.addEvent(eventData);
      return {
        success: true,
        event,
      };
    } catch (error) {
      console.error(`❌ Error creating event for user ${userId}:`, error);
      return this._handleError(error);
    }
  }

  /**
   * Update an existing calendar event
   * @param {string} userId - User ID
   * @param {string} provider - Calendar provider
   * @param {string} eventId - Event ID
   * @param {Object} eventData - Updated event data
   * @returns {Promise<Object>} - Updated event
   */
  static async updateEvent(userId, provider, eventId, eventData) {
    try {
      const calendar = CalendarModule.create(userId, provider);
      const event = await calendar.updateEvent(eventId, eventData);
      return {
        success: true,
        event,
      };
    } catch (error) {
      return this._handleError(error);
    }
  }

  /**
   * Delete a calendar event
   * @param {string} userId - User ID
   * @param {string} provider - Calendar provider
   * @param {string} eventId - Event ID
   * @returns {Promise<Object>} - Success status
   */
  static async deleteEvent(userId, provider, eventId) {
    try {
      const calendar = CalendarModule.create(userId, provider);
      await calendar.deleteEvent(eventId);
      return {
        success: true,
        message: 'Event deleted successfully',
      };
    } catch (error) {
      return this._handleError(error);
    }
  }

  /**
   * Get a calendar event by ID
   * @param {string} userId - User ID
   * @param {string} provider - Calendar provider
   * @param {string} eventId - Event ID
   * @returns {Promise<Object>} - Event object
   */
  static async getEvent(userId, provider, eventId) {
    try {
      const calendar = CalendarModule.create(userId, provider);
      const event = await calendar.getEvent(eventId);
      return {
        success: true,
        event,
      };
    } catch (error) {
      return this._handleError(error);
    }
  }

  /**
   * List calendar events
   * @param {string} userId - User ID
   * @param {string} provider - Calendar provider
   * @param {Object} options - Query options
   * @returns {Promise<Object>} - List of events
   */
  static async listEvents(userId, provider, options = {}) {
    try {
      const calendar = CalendarModule.create(userId, provider);
      const events = await calendar.listEvents(options);
      return {
        success: true,
        events,
        count: events.length,
      };
    } catch (error) {
      return this._handleError(error);
    }
  }

  /**
   * Handle errors and return standardized error response
   * @param {Error} error - Error object
   * @returns {Object} - Error response
   * @private
   */
  static _handleError(error) {
    if (error instanceof CalendarError) {
      return {
        success: false,
        error: error.message,
        code: error.code,
        statusCode: error.statusCode,
      };
    }

    // Unknown error
    console.error('Unexpected calendar error:', error);
    return {
      success: false,
      error: error.message || 'An unexpected error occurred',
      code: 'UNKNOWN_ERROR',
      statusCode: 500,
    };
  }
}


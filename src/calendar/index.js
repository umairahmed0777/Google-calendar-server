/**
 * Calendar Module - Plug-and-Play Calendar Integration
 * 
 * This module provides a provider-agnostic interface for calendar operations.
 * Simply provide credentials, userId, and it works out of the box.
 * 
 * Usage:
 *   import CalendarModule from './calendar/index.js';
 *   const calendar = CalendarModule.create(userId, 'google');
 *   await calendar.addEvent({ title: 'Meeting', start: new Date(), end: new Date() });
 */

import CalendarFactory from './CalendarFactory.js';
import TokenManager from '../services/TokenManager.js';
import * as CalendarErrors from './errors.js';

/**
 * Main Calendar Module
 * Provides a simple, plug-and-play interface for calendar operations
 */
class CalendarModule {
  /**
   * Create a calendar instance for a user
   * @param {string} userId - User ID (from your application's user system)
   * @param {string} provider - Calendar provider ('google' by default)
   * @returns {BaseCalendar} - Calendar instance ready to use
   * @throws {CalendarProviderError} - If provider is not supported or setup is invalid
   */
  static create(userId, provider = 'google') {
    return CalendarFactory.create(provider, userId, TokenManager);
  }

  /**
   * Get list of supported providers
   * @returns {Array<string>} - Supported provider names
   */
  static getSupportedProviders() {
    return CalendarFactory.getSupportedProviders();
  }

  /**
   * Check if a provider is supported
   * @param {string} provider - Provider name
   * @returns {boolean} - True if supported
   */
  static isProviderSupported(provider) {
    return CalendarFactory.isProviderSupported(provider);
  }
}

// Export everything
export default CalendarModule;
export { CalendarFactory };
export { default as BaseCalendar } from './base/BaseCalendar.js';
export { default as GoogleCalendar } from './providers/GoogleCalendar.js';
export * as CalendarErrors from './errors.js';


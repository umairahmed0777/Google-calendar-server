import GoogleCalendar from './providers/GoogleCalendar.js';
import OutlookCalendar from './providers/OutlookCalendar.js';
import { CalendarProviderError } from './errors.js';


export default class CalendarFactory {
  /**
   * Create a calendar instance for the specified provider
   * @param {string} provider - Calendar provider ('google', 'outlook', 'apple', etc.)
   * @param {string} userId - User ID
   * @param {Object} tokenManager - TokenManager instance
   * @returns {BaseCalendar} - Calendar instance
   * @throws {CalendarProviderError} - If provider is not supported
   */
  static create(provider, userId, tokenManager) {
    if (!provider || typeof provider !== 'string') {
      throw new CalendarProviderError('Provider must be a non-empty string');
    }

    if (!userId) {
      throw new CalendarProviderError('User ID is required');
    }

    if (!tokenManager) {
      throw new CalendarProviderError('TokenManager is required');
    }

    const normalizedProvider = provider.toLowerCase();

    switch (normalizedProvider) {
      case 'google':
        return new GoogleCalendar(userId, tokenManager);
      
      case 'outlook':
      case 'teams':
      case 'microsoft':
        return new OutlookCalendar(userId, tokenManager);
      
      // Future providers can be added here:
      // case 'apple':
      //   return new AppleCalendar(userId, tokenManager);
      
      default:
        throw new CalendarProviderError(
          `Unsupported calendar provider: ${provider}. Supported providers: google, outlook, teams, microsoft`,
          provider
        );
    }
  }

  /**
   * Get list of supported providers
   * @returns {Array<string>} - Array of supported provider names
   */
  static getSupportedProviders() {
    return ['google', 'outlook', 'teams', 'microsoft'];
  }

  /**
   * Check if a provider is supported
   * @param {string} provider - Provider name
   * @returns {boolean} - True if provider is supported
   */
  static isProviderSupported(provider) {
    return this.getSupportedProviders().includes(provider?.toLowerCase());
  }
}


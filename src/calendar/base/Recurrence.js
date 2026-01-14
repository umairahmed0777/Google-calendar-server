import { CalendarValidationError } from '../errors.js';


export default class Recurrence {
  /**
   * Create a Recurrence instance from raw data
   * @param {Object} recurrenceData - Recurrence data
   * @returns {Recurrence} - Recurrence instance
   */
  static fromRaw(recurrenceData) {
    if (!recurrenceData || typeof recurrenceData !== 'object') {
      return null;
    }
    return new Recurrence(recurrenceData);
  }

  /**
   * Constructor - creates normalized recurrence
   * @param {Object} recurrenceData - Recurrence data to normalize
   */
  constructor(recurrenceData = {}) {
    // Frequency: daily, weekly, monthly, yearly
    this.frequency = recurrenceData.frequency || null;
    
    // Interval: repeat every N periods (default: 1)
    this.interval = recurrenceData.interval || 1;
    
    // Days of week: array of day numbers (0=Sunday, 1=Monday, ..., 6=Saturday)
    // Only used for weekly recurrence
    this.daysOfWeek = Array.isArray(recurrenceData.daysOfWeek) 
      ? recurrenceData.daysOfWeek.filter(day => typeof day === 'number' && day >= 0 && day <= 6)
      : null;
    
    // Start date: when recurrence starts (defaults to event start date)
    this.startDate = recurrenceData.startDate 
      ? (recurrenceData.startDate instanceof Date ? recurrenceData.startDate : new Date(recurrenceData.startDate))
      : null;
    
    // End date: when recurrence ends (optional, mutually exclusive with count)
    this.endDate = recurrenceData.endDate 
      ? (recurrenceData.endDate instanceof Date ? recurrenceData.endDate : new Date(recurrenceData.endDate))
      : null;
    
    // Count: number of occurrences (optional, mutually exclusive with endDate)
    this.count = typeof recurrenceData.count === 'number' && recurrenceData.count > 0
      ? recurrenceData.count
      : null;
    
    // Validate that endDate and count are not both set
    if (this.endDate && this.count) {
      throw new CalendarValidationError('Recurrence cannot have both endDate and count');
    }
  }

  /**
   * Validate the recurrence data
   * @throws {CalendarValidationError} - If validation fails
   */
  validate() {
    if (!this.frequency) {
      throw new CalendarValidationError('Recurrence frequency is required');
    }

    const validFrequencies = ['daily', 'weekly', 'monthly', 'yearly'];
    if (!validFrequencies.includes(this.frequency)) {
      throw new CalendarValidationError(
        `Invalid recurrence frequency: ${this.frequency}. Must be one of: ${validFrequencies.join(', ')}`
      );
    }

    if (this.interval < 1) {
      throw new CalendarValidationError('Recurrence interval must be at least 1');
    }

    // Validate daysOfWeek for weekly recurrence
    if (this.frequency === 'weekly') {
      if (this.daysOfWeek && this.daysOfWeek.length === 0) {
        throw new CalendarValidationError('Weekly recurrence must specify at least one day of week');
      }
    } else if (this.daysOfWeek) {
      // daysOfWeek should only be set for weekly recurrence
      throw new CalendarValidationError('daysOfWeek can only be specified for weekly recurrence');
    }

    // Validate endDate if provided
    if (this.endDate) {
      if (isNaN(this.endDate.getTime())) {
        throw new CalendarValidationError('Invalid recurrence endDate format');
      }
      if (this.startDate && this.endDate < this.startDate) {
        throw new CalendarValidationError('Recurrence endDate must be after startDate');
      }
    }

    // Validate count if provided
    if (this.count !== null && this.count < 1) {
      throw new CalendarValidationError('Recurrence count must be at least 1');
    }
  }

  /**
   * Get normalized recurrence data as plain object
   * @returns {Object} - Normalized recurrence data
   */
  toJSON() {
    return {
      frequency: this.frequency,
      interval: this.interval,
      daysOfWeek: this.daysOfWeek,
      startDate: this.startDate ? this.startDate.toISOString() : null,
      endDate: this.endDate ? this.endDate.toISOString() : null,
      count: this.count,
    };
  }

  /**
   * Check if recurrence has an end condition
   * @returns {boolean} - True if recurrence has endDate or count
   */
  hasEndCondition() {
    return this.endDate !== null || this.count !== null;
  }

  /**
   * Check if recurrence is infinite (no end condition)
   * @returns {boolean} - True if recurrence has no endDate or count
   */
  isInfinite() {
    return !this.hasEndCondition();
  }
}


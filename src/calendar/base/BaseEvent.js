import { CalendarValidationError } from "../errors.js";
import Recurrence from "./Recurrence.js";

export default class BaseEvent {
  /**
   * Create a normalized event from raw event data
   * @param {Object} rawEventData - Raw event data (from API/user input)
   * @returns {BaseEvent} - Normalized event instance
   */
  static fromRaw(rawEventData) {
    return new BaseEvent(rawEventData);
  }

  /**
   * Constructor - creates normalized event
   * @param {Object} eventData - Event data to normalize
   */
  constructor(eventData = {}) {
    this.title = eventData.title?.trim() || "";
    this.description = eventData.description?.trim() || "";
    this.location = eventData.location?.trim() || "";
    this.start = eventData.start ? new Date(eventData.start) : null;
    this.end = eventData.end ? new Date(eventData.end) : null;
    this.attendees = Array.isArray(eventData.attendees)
      ? eventData.attendees.map((email) =>
          typeof email === "string" ? email.trim() : email
        )
      : [];
    this.allDay = eventData.allDay || false;
    
    // Convert recurrence to Recurrence instance if provided
    // Accepts both Recurrence instance and plain object
    if (eventData.recurrence) {
      if (eventData.recurrence instanceof Recurrence) {
        this.recurrence = eventData.recurrence;
      } else {
        this.recurrence = Recurrence.fromRaw(eventData.recurrence);
      }
    } else {
      this.recurrence = null;
    }
    
    this.reminders = eventData.reminders || null;
    this.color = eventData.color || null;
    this.timeZone = eventData.timeZone || null;

    // Optional metadata
    this.id = eventData.id || null;
    this.created = eventData.created || null;
    this.updated = eventData.updated || null;
    this.htmlLink = eventData.htmlLink || null;
  }

  /**
   * Validate the event data
   * @throws {CalendarValidationError} - If validation fails
   */
  validate() {
    if (!this.title || this.title.trim() === "") {
      throw new CalendarValidationError("Event title is required");
    }

    if (!this.start) {
      throw new CalendarValidationError("Event start date/time is required");
    }

    if (isNaN(this.start.getTime())) {
      throw new CalendarValidationError("Invalid start date format");
    }

    if (!this.end) {
      throw new CalendarValidationError("Event end date/time is required");
    }

    if (isNaN(this.end.getTime())) {
      throw new CalendarValidationError("Invalid end date format");
    }

    if (this.start >= this.end) {
      throw new CalendarValidationError(
        "Event end time must be after start time"
      );
    }

    // Validate attendees
    if (this.attendees && !Array.isArray(this.attendees)) {
      throw new CalendarValidationError("Attendees must be an array");
    }

    // Validate email format for attendees
    if (this.attendees.length > 0) {
      const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
      for (const attendee of this.attendees) {
        if (typeof attendee === "string" && !emailRegex.test(attendee)) {
          throw new CalendarValidationError(
            `Invalid email format: ${attendee}`
          );
        }
      }
    }
  }

  /**
   * Get normalized event data as plain object
   * @returns {Object} - Normalized event data
   */
  toJSON() {
    return {
      id: this.id,
      title: this.title,
      description: this.description,
      location: this.location,
      start: this.start ? this.start.toISOString() : null,
      end: this.end ? this.end.toISOString() : null,
      attendees: this.attendees,
      allDay: this.allDay,
      recurrence: this.recurrence ? (this.recurrence instanceof Recurrence ? this.recurrence.toJSON() : this.recurrence) : null,
      reminders: this.reminders,
      color: this.color,
      timeZone: this.timeZone,
      created: this.created,
      updated: this.updated,
      htmlLink: this.htmlLink,
    };
  }

  /**
   * Get a copy of the event with optional updates
   * @param {Object} updates - Fields to update
   * @returns {BaseEvent} - New event instance with updates
   */
  update(updates) {
    return new BaseEvent({
      ...this.toJSON(),
      ...updates,
      // Preserve dates as Date objects if provided
      start: updates.start
        ? updates.start instanceof Date
          ? updates.start
          : new Date(updates.start)
        : this.start,
      end: updates.end
        ? updates.end instanceof Date
          ? updates.end
          : new Date(updates.end)
        : this.end,
    });
  }

  /**
   * Get the timezone for the event
   * @returns {string} - Timezone string
   */
  getTimeZone() {
    if (this.timeZone) {
      return this.timeZone;
    }
    // Default to system timezone
    return Intl.DateTimeFormat().resolvedOptions().timeZone || "UTC";
  }

  /**
   * Check if event is all-day
   * @returns {boolean} - True if all-day event
   */
  isAllDay() {
    return this.allDay === true;
  }

  /**
   * Get duration in milliseconds
   * @returns {number} - Duration in milliseconds
   */
  getDuration() {
    if (!this.start || !this.end) {
      return 0;
    }
    return this.end.getTime() - this.start.getTime();
  }

  /**
   * Get duration in minutes
   * @returns {number} - Duration in minutes
   */
  getDurationInMinutes() {
    return Math.floor(this.getDuration() / (1000 * 60));
  }

  /**
   * Get duration in hours
   * @returns {number} - Duration in hours
   */
  getDurationInHours() {
    return this.getDuration() / (1000 * 60 * 60);
  }
}

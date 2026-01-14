/**
 * Custom error classes for calendar operations
 */

export class CalendarError extends Error {
  constructor(message, code = 'CALENDAR_ERROR', statusCode = 500) {
    super(message);
    this.name = 'CalendarError';
    this.code = code;
    this.statusCode = statusCode;
  }
}

export class CalendarAuthenticationError extends CalendarError {
  constructor(message = 'Authentication failed. Please sign in again.') {
    super(message, 'AUTHENTICATION_ERROR', 401);
    this.name = 'CalendarAuthenticationError';
  }
}

export class CalendarNotFoundError extends CalendarError {
  constructor(message = 'Calendar event not found.') {
    super(message, 'NOT_FOUND', 404);
    this.name = 'CalendarNotFoundError';
  }
}

export class CalendarValidationError extends CalendarError {
  constructor(message = 'Invalid event data provided.') {
    super(message, 'VALIDATION_ERROR', 400);
    this.name = 'CalendarValidationError';
  }
}

export class CalendarRateLimitError extends CalendarError {
  constructor(message = 'Rate limit exceeded. Please try again later.') {
    super(message, 'RATE_LIMIT', 429);
    this.name = 'CalendarRateLimitError';
  }
}

export class CalendarProviderError extends CalendarError {
  constructor(message = 'Calendar provider error occurred.', provider = 'unknown') {
    super(message, 'PROVIDER_ERROR', 502);
    this.name = 'CalendarProviderError';
    this.provider = provider;
  }
}


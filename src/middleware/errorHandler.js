import { CalendarError } from '../calendar/errors.js';

/**
 * Error handling middleware
 * Provides consistent error responses across the API
 */
export const errorHandler = (error, req, res, next) => {
  // Calendar-specific errors
  if (error instanceof CalendarError) {
    return res.status(error.statusCode).json({
      success: false,
      error: error.message,
      code: error.code,
      ...(error.provider && { provider: error.provider }),
    });
  }

  // Validation errors (from express-validator or similar)
  if (error.name === 'ValidationError' || error.name === 'SequelizeValidationError') {
    return res.status(400).json({
      success: false,
      error: error.message || 'Validation error',
      code: 'VALIDATION_ERROR',
      details: error.errors || error.details,
    });
  }

  // Database errors
  if (error.name === 'SequelizeDatabaseError' || error.name === 'SequelizeConnectionError') {
    console.error('Database error:', error);
    return res.status(503).json({
      success: false,
      error: 'Database service unavailable. Please try again later.',
      code: 'DATABASE_ERROR',
    });
  }

  // Network/timeout errors
  if (error.code === 'ECONNREFUSED' || error.code === 'ETIMEDOUT' || error.code === 'ENOTFOUND') {
    return res.status(503).json({
      success: false,
      error: 'Service temporarily unavailable. Please try again later.',
      code: 'SERVICE_UNAVAILABLE',
    });
  }

  // Unknown errors
  console.error('Unhandled error:', error);
  return res.status(500).json({
    success: false,
    error: process.env.NODE_ENV === 'production' 
      ? 'An unexpected error occurred. Please try again later.'
      : error.message || 'Internal server error',
    code: 'INTERNAL_ERROR',
  });
};

/**
 * 404 handler for undefined routes
 */
export const notFoundHandler = (req, res) => {
  res.status(404).json({
    success: false,
    error: `Route ${req.method} ${req.path} not found`,
    code: 'NOT_FOUND',
  });
};

/**
 * Async error wrapper
 * Wraps async route handlers to catch errors automatically
 */
export const asyncHandler = (fn) => {
  return (req, res, next) => {
    Promise.resolve(fn(req, res, next)).catch(next);
  };
};


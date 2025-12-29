/**
 * Validation middleware for calendar events
 */

export const validateEventData = (req, res, next) => {
  const { title, start, end } = req.body;

  const errors = [];

  if (!title || typeof title !== 'string' || title.trim() === '') {
    errors.push('Event title is required');
  }

  if (!start) {
    errors.push('Event start date/time is required');
  } else {
    const startDate = new Date(start);
    if (isNaN(startDate.getTime())) {
      errors.push('Invalid start date/time format');
    }
  }

  if (!end) {
    errors.push('Event end date/time is required');
  } else {
    const endDate = new Date(end);
    if (isNaN(endDate.getTime())) {
      errors.push('Invalid end date/time format');
    }
  }

  if (start && end) {
    const startDate = new Date(start);
    const endDate = new Date(end);
    if (startDate >= endDate) {
      errors.push('Event end time must be after start time');
    }
  }

  if (errors.length > 0) {
    return res.status(400).json({
      success: false,
      error: 'Validation failed',
      code: 'VALIDATION_ERROR',
      details: errors,
    });
  }

  next();
};

export const validateUserId = (req, res, next) => {
  const userId = req.body.userId || req.query.userId;

  if (!userId) {
    return res.status(400).json({
      success: false,
      error: 'User ID is required',
      code: 'VALIDATION_ERROR',
    });
  }

  next();
};


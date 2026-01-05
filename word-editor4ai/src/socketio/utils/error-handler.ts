/**
 * Error Handler Utilities
 *
 * Utilities for handling and mapping errors in Socket.IO communication.
 *
 * @module socketio/utils/error-handler
 */

import type { ErrorCode, ErrorResponse } from '@/shared';
import { ErrorCodes } from '@/shared';

/**
 * Office.js error types
 */
interface OfficeError extends Error {
  code?: number;
}

/**
 * Check if error is an Office.js error
 */
export function isOfficeError(error: unknown): error is OfficeError {
  return (
    error instanceof Error &&
    (error as OfficeError).code !== undefined
  );
}

/**
 * Map Office.js error codes to Socket.IO error codes
 */
export function mapErrorToErrorCode(error: unknown): ErrorCode {
  if (isOfficeError(error)) {
    const officeCode = error.code;

    // Office.js error codes (simplified mapping)
    if (officeCode === 3011 || officeCode === 3012) {
      return ErrorCodes.SELECTION_EMPTY;
    }

    if (officeCode === 3001 || officeCode === 3002) {
      return ErrorCodes.DOCUMENT_NOT_FOUND;
    }
  }

  if (error instanceof Error) {
    // Check error message for clues
    const message = error.message.toLowerCase();

    if (message.includes('selection') && message.includes('empty')) {
      return ErrorCodes.SELECTION_EMPTY;
    }

    if (message.includes('document') && message.includes('not found')) {
      return ErrorCodes.DOCUMENT_NOT_FOUND;
    }

    if (message.includes('timeout') || message.includes('timed out')) {
      return ErrorCodes.TIMEOUT;
    }

    if (message.includes('unauthorized') || message.includes('authentication')) {
      return ErrorCodes.UNAUTHORIZED;
    }
  }

  // Default to Office API error
  return ErrorCodes.OFFICE_API_ERROR;
}

/**
 * Create error response from error object
 *
 * @param requestId - Request ID
 * @param error - Error object
 * @returns Error response
 */
export function createErrorResponse(
  requestId: string,
  error: unknown
): { requestId: string; success: false; error: ErrorResponse; timestamp: number } {
  const errorCode = mapErrorToErrorCode(error);

  let errorMessage = 'An unknown error occurred';
  let errorDetails: unknown = undefined;

  if (error instanceof Error) {
    errorMessage = error.message;
    errorDetails = {
      name: error.name,
      stack: process.env.NODE_ENV === 'development' ? error.stack : undefined,
    };
  }

  return {
    requestId,
    success: false,
    error: {
      code: errorCode,
      message: errorMessage,
      details: errorDetails,
    },
    timestamp: Date.now(),
  };
}

/**
 * Create error handler function
 *
 * @param logger - Optional logger instance
 * @returns Error handler function
 */
export function createErrorHandler(logger?: {
  error: (message: string, ...args: unknown[]) => void;
}) {
  return (requestId: string, error: unknown): ErrorResponse => {
    const response = createErrorResponse(requestId, error);

    if (logger) {
      logger.error(
        `[Socket.IO] Request ${requestId} failed: ${response.error.message}`,
        {
          code: response.error.code,
          details: response.error.details,
        }
      );
    }

    return response.error;
  };
}

/**
 * Wrap error with additional context
 *
 * @param error - Original error
 * @param context - Additional context
 * @returns Wrapped error
 */
export function wrapError(error: unknown, context: string): Error {
  if (error instanceof Error) {
    const wrappedError = new Error(`${context}: ${error.message}`);
    wrappedError.name = error.name;
    wrappedError.stack = error.stack;
    return wrappedError;
  }

  return new Error(`${context}: ${String(error)}`);
}

/**
 * Check if error is a timeout error
 */
export function isTimeoutError(error: unknown): boolean {
  if (error instanceof Error) {
    const message = error.message.toLowerCase();
    return (
      message.includes('timeout') ||
      message.includes('timed out') ||
      message.includes('etimout')
    );
  }
  return false;
}

/**
 * Check if error is a network error
 */
export function isNetworkError(error: unknown): boolean {
  if (error instanceof Error) {
    const message = error.message.toLowerCase();
    return (
      message.includes('network') ||
      message.includes('econnrefused') ||
      message.includes('enotfound') ||
      message.includes('econnreset')
    );
  }
  return false;
}

/**
 * Check if error should trigger reconnection
 */
export function shouldReconnect(error: unknown): boolean {
  return isNetworkError(error) || isTimeoutError(error);
}

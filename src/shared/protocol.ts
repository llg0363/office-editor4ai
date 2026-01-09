/**
 * Protocol Utilities
 *
 * Utility functions for creating and handling Socket.IO protocol messages.
 *
 * @module shared/protocol
 */

import { BaseResponse, ErrorResponse } from "./socketio-types";
import { ErrorCode, getErrorMessage } from "./error-codes";

/**
 * Create a successful response
 *
 * @param requestId - Request ID being responded to
 * @param data - Response data
 * @returns Formatted success response
 */
export function createSuccessResponse<T>(
  requestId: string,
  data?: T
): BaseResponse<T> {
  return {
    requestId,
    success: true,
    data,
    timestamp: Date.now(),
  };
}

/**
 * Create an error response
 *
 * @param requestId - Request ID being responded to
 * @param code - Error code
 * @param message - Error message (optional, will use default if not provided)
 * @param details - Additional error details
 * @returns Formatted error response
 */
export function createErrorResponse(
  requestId: string,
  code: ErrorCode,
  message?: string,
  details?: unknown
): BaseResponse<never> {
  const error: ErrorResponse = {
    code,
    message: message || getErrorMessage(code),
    details,
  };

  return {
    requestId,
    success: false,
    error,
    timestamp: Date.now(),
  };
}

/**
 * Create timeout error response
 *
 * @param requestId - Request ID that timed out
 * @returns Timeout error response
 */
export function createTimeoutResponse(requestId: string): BaseResponse<never> {
  return createErrorResponse(requestId, "1002" as ErrorCode);
}

/**
 * Validate base request fields
 *
 * @param request - Request to validate
 * @returns True if valid, error message if invalid
 */
export function validateRequest(
  request: { requestId?: string; documentUri?: string }
): true | string {
  if (!request.requestId) {
    return "Missing requestId";
  }

  if (!request.documentUri) {
    return "Missing documentUri";
  }

  // 支持的格式 / Supported formats:
  // - file:/// (已保存文档 / Saved documents)
  // - word:session- (未保存文档 / Unsaved documents)
  // - http:// / https:// (远程文档 / Remote documents)
  if (!request.documentUri.startsWith("file:///") &&
      !request.documentUri.startsWith("word:session-") &&
      !request.documentUri.startsWith("http://") &&
      !request.documentUri.startsWith("https://")) {
    return "Invalid documentUri format";
  }

  return true;
}

/**
 * Extract error code from response
 *
 * @param response - Response to extract error from
 * @returns Error code or null if no error
 */
export function getErrorCode(response: BaseResponse): ErrorCode | null {
  return (response.error?.code as ErrorCode) || null;
}

/**
 * Check if response is successful
 *
 * @param response - Response to check
 * @returns True if successful, false otherwise
 */
export function isSuccessResponse(response: BaseResponse): boolean {
  return response.success === true;
}

/**
 * Get human-readable error message from response
 *
 * @param response - Response to extract error from
 * @returns Error message or null if no error
 */
export function getResponseErrorMessage(response: BaseResponse): string | null {
  return response.error?.message || null;
}

/**
 * Calculate request duration
 *
 * @param requestTimestamp - Request timestamp
 * @param responseTimestamp - Response timestamp
 * @returns Duration in milliseconds
 */
export function calculateDuration(
  requestTimestamp: number,
  responseTimestamp: number
): number {
  return responseTimestamp - requestTimestamp;
}

/**
 * Create handshake data for connection
 *
 * @param clientId - Unique client identifier
 * @param documentUri - Document URI being worked on
 * @returns Handshake data object
 */
export function createHandshakeData(clientId: string, documentUri: string) {
  return {
    clientId,
    documentUri,
  };
}

/**
 * Generate unique request ID
 *
 * @param prefix - Optional prefix for the ID
 * @returns Unique request ID
 */
export function generateRequestId(prefix: string = "req"): string {
  return `${prefix}-${Date.now()}-${Math.random().toString(36).substr(2, 9)}`;
}

/**
 * Parse error response to Error object
 *
 * @param response - Error response
 * @returns Error object with code and message
 */
export function responseToError(response: BaseResponse): Error {
  const message = getResponseErrorMessage(response) || "Unknown error";
  const error = new Error(message);
  (error as any).code = getErrorCode(response);
  (error as any).details = response.error?.details;
  return error;
}

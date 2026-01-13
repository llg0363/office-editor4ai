/**
 * Error Code Constants
 *
 * Standard error codes for Socket.IO communication.
 *
 * @module shared/error-codes
 */

/**
 * Error code categories
 */
export enum ErrorCategory {
  GENERAL = "1xxx",
  AUTH = "2xxx",
  OFFICE_API = "3xxx",
  VALIDATION = "4xxx",
}

/**
 * General error codes (1xxx)
 */
export const GeneralErrors = {
  UNKNOWN_ERROR: "1000",
  INVALID_REQUEST: "1001",
  TIMEOUT: "1002",
  NOT_IMPLEMENTED: "1003",
} as const;

/**
 * Authentication error codes (2xxx)
 */
export const AuthErrors = {
  UNAUTHORIZED: "2000",
  TOKEN_EXPIRED: "2001",
  INVALID_TOKEN: "2002",
  HANDSHAKE_FAILED: "2003",
} as const;

/**
 * Office API error codes (3xxx)
 */
export const OfficeErrors = {
  OFFICE_API_ERROR: "3000",
  DOCUMENT_NOT_FOUND: "3001",
  SELECTION_EMPTY: "3002",
  OPERATION_FAILED: "3003",
  FILE_NOT_ACCESSIBLE: "3004",
  STYLE_ALREADY_EXISTS: "3005",
  STYLE_NOT_FOUND: "3006",
  INVALID_STYLE_TYPE: "3007",
} as const;

/**
 * Validation error codes (4xxx)
 */
export const ValidationErrors = {
  VALIDATION_ERROR: "4000",
  MISSING_PARAM: "4001",
  INVALID_PARAM: "4002",
  INVALID_PARAM_TYPE: "4003",
} as const;

/**
 * All error codes combined
 */
export const ErrorCodes = {
  ...GeneralErrors,
  ...AuthErrors,
  ...OfficeErrors,
  ...ValidationErrors,
} as const;

/**
 * Error code type
 */
export type ErrorCode = (typeof ErrorCodes)[keyof typeof ErrorCodes];

/**
 * Get error message for error code
 */
export function getErrorMessage(code: ErrorCode): string {
  const messages: Record<ErrorCode, string> = {
    "1000": "An unknown error occurred",
    "1001": "Invalid request format",
    "1002": "Request timeout",
    "1003": "Feature not implemented",
    "2000": "Unauthorized access",
    "2001": "Token expired",
    "2002": "Invalid token",
    "2003": "Handshake failed",
    "3000": "Office API error",
    "3001": "Document not found",
    "3002": "Selection is empty",
    "3003": "Operation failed",
    "3004": "File not accessible",
    "3005": "Style already exists in document",
    "3006": "Style not found",
    "3007": "Invalid style type",
    "4000": "Validation error",
    "4001": "Missing required parameter",
    "4002": "Invalid parameter value",
    "4003": "Invalid parameter type",
  };

  return messages[code] || "Unknown error";
}

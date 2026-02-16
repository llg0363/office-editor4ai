/**
 * Error Handler Types
 *
 * Type definitions for enhanced error handling
 *
 * @module shared/socketio/error/types
 */

/**
 * Error type classification
 */
export enum ErrorType {
  TIMEOUT = "timeout",
  VALIDATION = "validation",
  OFFICE_API = "office_api",
  NETWORK = "network",
  UNKNOWN = "unknown",
}

/**
 * Error context for handling
 */
export interface ErrorHandlingContext {
  /** Request ID */
  requestId: string;
  /** Event name */
  event: string;
  /** Error that occurred */
  error: unknown;
  /** Stack trace (if available) */
  stack?: string;
  /** Additional information */
  additionalInfo?: Record<string, unknown>;
}

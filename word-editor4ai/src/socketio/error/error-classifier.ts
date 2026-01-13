/**
 * Error Classifier
 *
 * Classifies errors into different types
 *
 * @module socketio/error/error-classifier
 */

import { ErrorType } from "./types";

// Re-export ErrorType for external use
export { ErrorType } from "./types";

/**
 * Classifies errors into different types
 */
export class ErrorClassifier {
  /**
   * Classify an error into a type
   *
   * @param error - Error to classify
   * @returns Error type
   */
  classify(error: unknown): ErrorType {
    // Timeout errors
    if (this.isTimeoutError(error)) {
      return ErrorType.TIMEOUT;
    }

    // Validation errors
    if (this.isValidationError(error)) {
      return ErrorType.VALIDATION;
    }

    // Office API errors
    if (this.isOfficeApiError(error)) {
      return ErrorType.OFFICE_API;
    }

    // Network errors
    if (this.isNetworkError(error)) {
      return ErrorType.NETWORK;
    }

    // Default to unknown
    return ErrorType.UNKNOWN;
  }

  /**
   * Check if error is a timeout error
   *
   * @param error - Error to check
   * @returns Whether error is a timeout error
   */
  private isTimeoutError(error: unknown): boolean {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      return (
        message.includes("timeout") || message.includes("timed out") || message.includes("time out")
      );
    }
    return false;
  }

  /**
   * Check if error is a validation error
   *
   * @param error - Error to check
   * @returns Whether error is a validation error
   */
  private isValidationError(error: unknown): boolean {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      return (
        message.includes("validation") ||
        message.includes("invalid") ||
        message.includes("missing") ||
        message.includes("required") ||
        error.name === "ValidationError"
      );
    }
    return false;
  }

  /**
   * Check if error is an Office API error
   *
   * @param error - Error to check
   * @returns Whether error is an Office API error
   */
  private isOfficeApiError(error: unknown): boolean {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      return (
        message.includes("office") ||
        message.includes("document") ||
        message.includes("word") ||
        message.includes("excel") ||
        message.includes("powerpoint") ||
        message.includes("api") ||
        message.includes("context") ||
        message.includes("sync")
      );
    }
    return false;
  }

  /**
   * Check if error is a network error
   *
   * @param error - Error to check
   * @returns Whether error is a network error
   */
  private isNetworkError(error: unknown): boolean {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      return (
        message.includes("network") ||
        message.includes("connection") ||
        message.includes("socket") ||
        message.includes("disconnect") ||
        message.includes("econnrefused") ||
        message.includes("enotfound")
      );
    }
    return false;
  }

  /**
   * Get error code for error type
   *
   * @param errorType - Error type
   * @returns Error code
   */
  getErrorCode(errorType: ErrorType): string {
    switch (errorType) {
      case ErrorType.TIMEOUT:
        return "1002"; // TIMEOUT
      case ErrorType.VALIDATION:
        return "4000"; // VALIDATION_ERROR
      case ErrorType.OFFICE_API:
        return "3000"; // OFFICE_API_ERROR
      case ErrorType.NETWORK:
        return "1000"; // UNKNOWN_ERROR
      case ErrorType.UNKNOWN:
        return "1000"; // UNKNOWN_ERROR
    }
  }
}

/**
 * Error Classifier
 *
 * Classifies errors into different types
 *
 * @module shared/socketio/error/error-classifier
 */

import { ErrorType } from "./types";

export { ErrorType } from "./types";

/**
 * Classifies errors into different types
 */
export class ErrorClassifier {
  classify(error: unknown): ErrorType {
    if (this.isTimeoutError(error)) return ErrorType.TIMEOUT;
    if (this.isValidationError(error)) return ErrorType.VALIDATION;
    if (this.isOfficeApiError(error)) return ErrorType.OFFICE_API;
    if (this.isNetworkError(error)) return ErrorType.NETWORK;
    return ErrorType.UNKNOWN;
  }

  private isTimeoutError(error: unknown): boolean {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      return message.includes("timeout") || message.includes("timed out") || message.includes("time out");
    }
    return false;
  }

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

  getErrorCode(errorType: ErrorType): string {
    switch (errorType) {
      case ErrorType.TIMEOUT: return "1002";
      case ErrorType.VALIDATION: return "4000";
      case ErrorType.OFFICE_API: return "3000";
      case ErrorType.NETWORK: return "1000";
      case ErrorType.UNKNOWN: return "1000";
    }
  }
}

/**
 * Enhanced Error Handler
 *
 * Ensures all errors are properly handled and callbacks are called
 *
 * @module socketio/error/enhanced-error-handler
 */

import { ErrorClassifier, ErrorType } from "./error-classifier";
import type { ErrorHandlingContext } from "./types";
import type { BaseResponse } from "@office4ai/shared";
import type { Logger } from "../types";
import type { DiagnosticLogger } from "../diagnostic";

/**
 * Enhanced error handler that ensures callbacks are always called
 */
export class EnhancedErrorHandler {
  private classifier: ErrorClassifier;
  private logger?: Logger;
  private diagnosticLogger?: DiagnosticLogger;

  constructor(logger?: Logger, diagnosticLogger?: DiagnosticLogger) {
    this.classifier = new ErrorClassifier();
    this.logger = logger;
    this.diagnosticLogger = diagnosticLogger;

    if (logger) {
      logger.debug("[EnhancedErrorHandler] Initialized");
    }
  }

  /**
   * Handle error and ensure callback is called
   *
   * @param context - Error handling context
   * @param callback - Callback to send error response
   */
  handleError(context: ErrorHandlingContext, callback: (response: BaseResponse) => void): void {
    const errorType = this.classifier.classify(context.error);
    const errorCode = this.classifier.getErrorCode(errorType);
    const response = this.createErrorResponse(context, errorCode, errorType);

    this.log("error", `Error in ${context.event} (${context.requestId}):`, {
      errorType,
      errorCode,
      message: response.error?.message,
    });

    // 🔴 Critical: Ensure callback is always called
    try {
      callback(response);
    } catch (callbackError) {
      // Callback itself failed - log but don't throw
      this.log("error", `Callback execution failed for ${context.requestId}:`, callbackError);
    }

    // Log to diagnostic logger
    if (this.diagnosticLogger) {
      this.diagnosticLogger.logCompleted(
        context.requestId,
        false,
        context.error instanceof Error ? context.error : new Error(String(context.error))
      );
    }
  }

  /**
   * Create error response
   *
   * @param context - Error handling context
   * @param errorCode - Error code
   * @param errorType - Error type
   * @returns Error response
   */
  private createErrorResponse(
    context: ErrorHandlingContext,
    errorCode: string,
    errorType: ErrorType
  ): BaseResponse {
    const errorMessage = this.extractErrorMessage(context.error);

    return {
      requestId: context.requestId,
      success: false,
      error: {
        code: errorCode,
        message: errorMessage,
        details: {
          type: errorType,
          event: context.event,
          ...context.additionalInfo,
          ...(context.stack && { stack: context.stack }),
        },
      },
      timestamp: Date.now(),
    };
  }

  /**
   * Extract error message from error
   *
   * @param error - Error
   * @returns Error message
   */
  private extractErrorMessage(error: unknown): string {
    if (error instanceof Error) {
      return error.message;
    }
    return String(error);
  }

  /**
   * Log message (if logger is available)
   *
   * @param level - Log level
   * @param message - Message
   * @param args - Additional arguments
   */
  private log(
    level: "debug" | "info" | "warn" | "error",
    message: string,
    ...args: unknown[]
  ): void {
    if (this.logger) {
      this.logger[level](`[EnhancedErrorHandler] ${message}`, ...args);
    }
  }
}

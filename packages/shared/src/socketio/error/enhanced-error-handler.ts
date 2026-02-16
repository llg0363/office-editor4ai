/**
 * Enhanced Error Handler
 *
 * Ensures all errors are properly handled and callbacks are called
 *
 * @module shared/socketio/error/enhanced-error-handler
 */

import { ErrorClassifier, ErrorType } from "./error-classifier";
import type { ErrorHandlingContext } from "./types";
import type { BaseResponse } from "../../socketio-types";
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

  handleError(context: ErrorHandlingContext, callback: (response: BaseResponse) => void): void {
    const errorType = this.classifier.classify(context.error);
    const errorCode = this.classifier.getErrorCode(errorType);
    const response = this.createErrorResponse(context, errorCode, errorType);

    this.log("error", `Error in ${context.event} (${context.requestId}):`, {
      errorType,
      errorCode,
      message: response.error?.message,
    });

    try {
      callback(response);
    } catch (callbackError) {
      this.log("error", `Callback execution failed for ${context.requestId}:`, callbackError);
    }

    if (this.diagnosticLogger) {
      this.diagnosticLogger.logCompleted(
        context.requestId,
        false,
        context.error instanceof Error ? context.error : new Error(String(context.error))
      );
    }
  }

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

  private extractErrorMessage(error: unknown): string {
    if (error instanceof Error) return error.message;
    return String(error);
  }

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

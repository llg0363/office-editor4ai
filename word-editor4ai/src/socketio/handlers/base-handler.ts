/**
 * Base Handler
 *
 * Abstract base class for event handlers.
 * Provides common functionality for request handling, response creation, and error handling.
 *
 * @module socketio/handlers/base-handler
 */

import type { WordProtocol } from "../types/protocol";
import { createSuccessResponse, createErrorResponse } from "@office4ai/shared";
import type { ErrorCode } from "@office4ai/shared";

// Type aliases for backward compatibility
type BaseRequest = WordProtocol.BaseRequest;
type BaseResponse = WordProtocol.BaseResponse;
import type { Logger } from "../types";
import { ValidationError } from "../utils/validators";
import type { DiagnosticLogger } from "../diagnostic";
import type { EnhancedErrorHandler } from "../error";

/**
 * Abstract base class for event handlers
 */
export abstract class BaseHandler<TRequest extends BaseRequest = BaseRequest> {
  protected logger?: Logger;
  protected logPrefix: string;
  protected diagnosticLogger?: DiagnosticLogger;
  protected errorHandler?: EnhancedErrorHandler;

  constructor(
    logPrefix: string,
    logger?: Logger,
    diagnosticLogger?: DiagnosticLogger,
    errorHandler?: EnhancedErrorHandler
  ) {
    this.logPrefix = logPrefix;
    this.logger = logger;
    this.diagnosticLogger = diagnosticLogger;
    this.errorHandler = errorHandler;
  }

  /**
   * Handle incoming request
   *
   * @param request - Request to handle
   * @param callback - Callback to send response
   */
  async handle(request: TRequest, callback: (response: BaseResponse) => void): Promise<void> {
    const startTime = Date.now();

    try {
      this.log("debug", `Handling request: ${request.requestId}`);

      // Validate request
      this.validateRequest(request);

      // Execute handler logic
      const data = await this.execute(request);

      // Create success response
      const response = createSuccessResponse(request.requestId, data);
      response.duration = Date.now() - startTime;

      this.log("debug", `Request succeeded: ${request.requestId} (${response.duration}ms)`);

      // 🔴 Critical: Ensure callback is always called
      callback(response);
    } catch (error) {
      this.log("error", `Request failed: ${request.requestId}`, error);

      // Create error response
      const errorCode = this.getErrorCode(error);
      const response = createErrorResponse(
        request.requestId,
        errorCode,
        error instanceof Error ? error.message : String(error)
      );
      response.duration = Date.now() - startTime;

      // 🔴 Critical: Ensure callback is always called, even on error
      callback(response);
    }
  }

  /**
   * Execute handler logic (to be implemented by subclasses)
   *
   * @param request - Validated request
   * @returns Response data
   */
  protected abstract execute(request: TRequest): Promise<unknown>;

  /**
   * Validate request (can be overridden by subclasses)
   *
   * @param request - Request to validate
   * @throws ValidationError if invalid
   */
  protected validateRequest(request: TRequest): void {
    // Default validation (can be overridden)
    if (!request.requestId) {
      throw new ValidationError("Missing requestId");
    }
    if (!request.documentUri) {
      throw new ValidationError("Missing documentUri");
    }
  }

  /**
   * Map error to error code (can be overridden by subclasses)
   *
   * @param _error - Error to map
   * @returns Error code
   */
  protected getErrorCode(_error: unknown): ErrorCode {
    // Default error code (can be overridden)
    return "3000" as ErrorCode; // OFFICE_API_ERROR
  }

  /**
   * Log message (if logger is available)
   *
   * @param level - Log level
   * @param message - Message to log
   * @param args - Additional arguments
   */
  protected log(
    level: "debug" | "info" | "warn" | "error",
    message: string,
    ...args: unknown[]
  ): void {
    if (this.logger) {
      this.logger[level](`[${this.logPrefix}] ${message}`, ...args);
    }
  }

  /**
   * Get document URI from request
   *
   * @param request - Request
   * @returns Document URI
   */
  protected getDocumentUri(request: TRequest): string {
    return request.documentUri;
  }

  /**
   * Get request ID from request
   *
   * @param request - Request
   * @returns Request ID
   */
  protected getRequestId(request: TRequest): string {
    return request.requestId;
  }
}

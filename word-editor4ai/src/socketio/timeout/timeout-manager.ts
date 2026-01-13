/**
 * Timeout Manager
 *
 * Manages request timeouts and ensures callbacks are called
 *
 * @module socketio/timeout/timeout-manager
 */

import type { TimeoutContext } from "./types";
import type { BaseResponse } from "@office4ai/shared";
import type { Logger } from "../types";

/**
 * Manages request timeouts
 */
export class TimeoutManager {
  private timeouts: Map<string, TimeoutContext> = new Map();
  private logger?: Logger;

  constructor(logger?: Logger) {
    this.logger = logger;
    this.log("debug", "TimeoutManager initialized");
  }

  /**
   * Set a timeout for a request
   *
   * @param requestId - Request ID
   * @param event - Event name
   * @param timeout - Timeout in milliseconds
   * @param callback - Callback to send timeout error
   * @returns Start timestamp
   */
  setTimeout(
    requestId: string,
    event: string,
    timeout: number,
    callback: (response: BaseResponse) => void
  ): number {
    const startTime = Date.now();

    // Clear existing timeout if any
    this.clearTimeout(requestId);

    // Create timer
    const timer = setTimeout(() => {
      this.handleTimeout(requestId);
    }, timeout);

    // Store timeout context
    const context: TimeoutContext = {
      requestId,
      event,
      startTime,
      timeout,
      timer,
      callback,
    };

    this.timeouts.set(requestId, context);

    this.log("debug", `Timeout set: ${requestId} (${timeout}ms)`);

    return startTime;
  }

  /**
   * Clear timeout for a request
   *
   * @param requestId - Request ID
   */
  clearTimeout(requestId: string): void {
    const context = this.timeouts.get(requestId);
    if (context) {
      clearTimeout(context.timer);
      this.timeouts.delete(requestId);
      this.log("debug", `Timeout cleared: ${requestId}`);
    }
  }

  /**
   * Handle timeout
   *
   * @param requestId - Request ID
   */
  private handleTimeout(requestId: string): void {
    const context = this.timeouts.get(requestId);
    if (!context) {
      this.log("warn", `Timeout context not found for: ${requestId}`);
      return;
    }

    // Remove from map
    this.timeouts.delete(requestId);

    const duration = Date.now() - context.startTime;

    this.log(
      "warn",
      `Request timeout: ${context.requestId} (event: ${context.event}, ` +
        `timeout: ${context.timeout}ms, duration: ${duration}ms)`
    );

    // Send timeout error response
    const response: BaseResponse = {
      requestId: context.requestId,
      success: false,
      error: {
        code: "1002", // TIMEOUT
        message: `Request timeout after ${context.timeout}ms`,
        details: {
          event: context.event,
          timeout: context.timeout,
          duration: duration,
        },
      },
      timestamp: Date.now(),
    };

    try {
      context.callback(response);
    } catch (error) {
      this.log("error", `Callback execution failed for timed out request ${requestId}:`, error);
    }
  }

  /**
   * Clear all timeouts
   */
  clearAll(): void {
    this.log("debug", `Clearing all timeouts (${this.timeouts.size} requests)`);

    this.timeouts.forEach((context) => {
      clearTimeout(context.timer);
    });

    this.timeouts.clear();
  }

  /**
   * Get active timeout count
   *
   * @returns Number of active timeouts
   */
  getActiveCount(): number {
    return this.timeouts.size;
  }

  /**
   * Check if a request has an active timeout
   *
   * @param requestId - Request ID
   * @returns Whether the request has an active timeout
   */
  hasActiveTimeout(requestId: string): boolean {
    return this.timeouts.has(requestId);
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
      this.logger[level](`[TimeoutManager] ${message}`, ...args);
    }
  }
}

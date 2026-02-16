/**
 * Timeout Manager
 *
 * Manages request timeouts and ensures callbacks are called
 *
 * @module shared/socketio/timeout/timeout-manager
 */

import type { TimeoutContext } from "./types";
import type { BaseResponse } from "../../socketio-types";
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

  setTimeout(
    requestId: string,
    event: string,
    timeout: number,
    callback: (response: BaseResponse) => void
  ): number {
    const startTime = Date.now();

    this.clearTimeout(requestId);

    const timer = globalThis.setTimeout(() => {
      this.handleTimeout(requestId);
    }, timeout);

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

  clearTimeout(requestId: string): void {
    const context = this.timeouts.get(requestId);
    if (context) {
      globalThis.clearTimeout(context.timer);
      this.timeouts.delete(requestId);
      this.log("debug", `Timeout cleared: ${requestId}`);
    }
  }

  private handleTimeout(requestId: string): void {
    const context = this.timeouts.get(requestId);
    if (!context) {
      this.log("warn", `Timeout context not found for: ${requestId}`);
      return;
    }

    this.timeouts.delete(requestId);

    const duration = Date.now() - context.startTime;

    this.log(
      "warn",
      `Request timeout: ${context.requestId} (event: ${context.event}, timeout: ${context.timeout}ms, duration: ${duration}ms)`
    );

    const response: BaseResponse = {
      requestId: context.requestId,
      success: false,
      error: {
        code: "1002",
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

  clearAll(): void {
    this.log("debug", `Clearing all timeouts (${this.timeouts.size} requests)`);

    this.timeouts.forEach((context) => {
      globalThis.clearTimeout(context.timer);
    });

    this.timeouts.clear();
  }

  getActiveCount(): number {
    return this.timeouts.size;
  }

  hasActiveTimeout(requestId: string): boolean {
    return this.timeouts.has(requestId);
  }

  private log(level: "debug" | "info" | "warn" | "error", message: string, ...args: unknown[]): void {
    if (this.logger) {
      this.logger[level](`[TimeoutManager] ${message}`, ...args);
    }
  }
}

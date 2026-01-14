/**
 * Request Queue
 *
 * Serializes Office.js API calls to prevent concurrent conflicts
 *
 * @module socketio/queue/request-queue
 */

import type { QueuedRequest, QueueStatus, RequestQueueConfig } from "./types";
import { RequestPriority, QueueFullError } from "./types";
import type { BaseResponse } from "@office4ai/shared";
import type { Logger } from "../types";

/**
 * Request queue for serializing Office.js API calls
 */
export class RequestQueue {
  private queue: QueuedRequest[] = [];
  private processing: Set<string> = new Set();
  private config: RequestQueueConfig;
  private logger?: Logger;
  private peakQueueLength: number = 0;

  // Callbacks for lifecycle hooks
  private onProcessingStarted?: (request: QueuedRequest) => void;
  private onProcessingCompleted?: (requestId: string, success: boolean, error?: Error) => void;

  constructor(
    config: RequestQueueConfig,
    logger?: Logger,
    lifecycleHooks?: {
      onProcessingStarted?: (request: QueuedRequest) => void;
      onProcessingCompleted?: (requestId: string, success: boolean, error?: Error) => void;
    }
  ) {
    this.config = config;
    this.logger = logger;
    this.onProcessingStarted = lifecycleHooks?.onProcessingStarted;
    this.onProcessingCompleted = lifecycleHooks?.onProcessingCompleted;

    this.log("debug", `RequestQueue initialized with config:`, config);
  }

  /**
   * Enqueue a request for processing
   *
   * @param request - Request to enqueue
   * @throws QueueFullError if queue is full and strategy is 'reject'
   */
  async enqueue(request: QueuedRequest): Promise<void> {
    // Handle queue full scenario
    // maxSize includes both queued and processing items
    const totalPending = this.queue.length + this.processing.size;
    if (totalPending >= this.config.maxSize) {
      switch (this.config.queueFullStrategy) {
        case "reject": {
          const error = new QueueFullError(
            `Queue is full (${totalPending}/${this.config.maxSize})`
          );
          this.log("warn", `Rejecting request ${request.id}:`, error.message);
          throw error;
        }

        case "drop_oldest": {
          const dropped = this.queue.shift();
          this.log("warn", `Dropping oldest request ${dropped?.id} to make room for ${request.id}`);
          break;
        }

        case "wait":
          // Wait until there's space (poll every 100ms)
          this.log("debug", `Queue full, waiting for space for request ${request.id}...`);
          while (this.queue.length + this.processing.size >= this.config.maxSize) {
            await new Promise((resolve) => setTimeout(resolve, 100));
          }
          break;
      }
    }

    // Add to queue
    this.queue.push(request);

    // Update peak queue length
    if (this.queue.length > this.peakQueueLength) {
      this.peakQueueLength = this.queue.length;
    }

    this.log(
      "debug",
      `Request enqueued: ${request.id} (priority: ${RequestPriority[request.priority]}, ` +
        `position: ${this.queue.length - 1}, queueLength: ${this.queue.length})`
    );

    // Start processing if idle
    this.processNext().catch((error) => {
      this.log("error", `Error processing queue:`, error);
    });
  }

  /**
   * Process the next request in the queue
   */
  private async processNext(): Promise<void> {
    // Check if we can process more requests
    if (this.processing.size >= this.config.concurrency || this.queue.length === 0) {
      return;
    }

    // Sort queue by priority (higher priority first) and then by time
    this.queue.sort((a, b) => {
      if (a.priority !== b.priority) {
        return a.priority - b.priority;
      }
      return a.enqueuedAt - b.enqueuedAt;
    });

    // Get the next request
    const request = this.queue.shift()!;
    const waitTime = Date.now() - request.enqueuedAt;

    this.processing.add(request.id);

    this.log(
      "debug",
      `Processing started: ${request.id} (waited ${waitTime}ms in queue, ` +
        `priority: ${RequestPriority[request.priority]})`
    );

    // Notify lifecycle hook
    if (this.onProcessingStarted) {
      this.onProcessingStarted(request);
    }

    // Set timeout timer
    if (request.timeout > 0) {
      request.timeoutTimer = setTimeout(() => {
        this.handleTimeout(request);
      }, request.timeout);
    }

    try {
      // Execute the request (callback is handled by the caller)
      // The queue doesn't execute the request directly, it just manages the queue
      // The actual execution is delegated to the handler registry
      // So we need to trigger the execution externally
      // But we can do this by calling a callback that was provided
      // Actually, the callback is already in the request, so we just need to
      // mark it as processing and let the external handler take care of it
    } finally {
      // Note: We don't remove from processing here, that happens when
      // completeRequest() is called
    }
  }

  /**
   * Handle request timeout
   *
   * @param request - Request that timed out
   */
  private handleTimeout(request: QueuedRequest): void {
    // Remove from processing set
    this.processing.delete(request.id);

    this.log("warn", `Request timeout: ${request.id} (${request.timeout}ms)`);

    // Send timeout error response
    const response: BaseResponse = {
      requestId: request.id,
      success: false,
      error: {
        code: "1002", // TIMEOUT
        message: `Request timeout after ${request.timeout}ms`,
        details: {
          timeout: request.timeout,
          enqueuedAt: request.enqueuedAt,
        },
      },
      timestamp: Date.now(),
    };

    try {
      request.callback(response);
    } catch (error) {
      this.log("error", `Callback execution failed for timed out request ${request.id}:`, error);
    }

    // Notify lifecycle hook
    if (this.onProcessingCompleted) {
      this.onProcessingCompleted(request.id, false, new Error("Request timeout"));
    }

    // Continue processing next request
    this.processNext().catch((error) => {
      this.log("error", `Error processing queue:`, error);
    });
  }

  /**
   * Mark a request as completed and continue processing
   *
   * @param requestId - Request ID
   * @param success - Whether the request succeeded
   * @param error - Error if failed
   */
  completeRequest(requestId: string, success: boolean, error?: Error): void {
    // Remove from processing set
    this.processing.delete(requestId);

    this.log("debug", `Request completed: ${requestId} (success: ${success})`);

    // Notify lifecycle hook
    if (this.onProcessingCompleted) {
      this.onProcessingCompleted(requestId, success, error);
    }

    // Continue processing next request
    this.processNext().catch((err) => {
      this.log("error", `Error processing queue:`, err);
    });
  }

  /**
   * Cancel a request
   *
   * @param requestId - Request ID
   * @returns Whether the request was found and cancelled
   */
  cancel(requestId: string): boolean {
    // Check if it's in the queue
    const queueIndex = this.queue.findIndex((r) => r.id === requestId);
    if (queueIndex !== -1) {
      const request = this.queue.splice(queueIndex, 1)[0];
      clearTimeout(request.timeoutTimer);
      this.log("debug", `Request cancelled: ${requestId}`);
      return true;
    }

    // Check if it's being processed
    if (this.processing.has(requestId)) {
      this.log("warn", `Cannot cancel processing request: ${requestId}`);
      return false;
    }

    return false;
  }

  /**
   * Clear all pending requests
   */
  clear(): void {
    // Clear timeout timers
    this.queue.forEach((request) => {
      clearTimeout(request.timeoutTimer);
    });

    // Clear queue
    this.queue = [];

    this.log("debug", "Queue cleared");
  }

  /**
   * Get current queue status
   *
   * @returns Queue status
   */
  getStatus(): QueueStatus {
    return {
      length: this.queue.length,
      processingCount: this.processing.size,
      maxSize: this.config.maxSize,
      isAccepting: this.queue.length < this.config.maxSize,
    };
  }

  /**
   * Get peak queue length
   *
   * @returns Peak queue length
   */
  getPeakQueueLength(): number {
    return this.peakQueueLength;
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
      this.logger[level](`[RequestQueue] ${message}`, ...args);
    }
  }
}

/**
 * Request Queue
 *
 * Manages ordered execution of Socket.IO requests
 *
 * @module shared/socketio/queue/request-queue
 */

import type { BaseRequest, BaseResponse } from "../../socketio-types";
import { QueueFullError, RequestPriority } from "./types";
import type { QueuedRequest, QueueStatus, RequestQueueConfig } from "./types";
import type { Logger } from "../types";

/**
 * Queue for managing Socket.IO requests
 */
export class RequestQueue {
  private queue: QueuedRequest[] = [];
  private processing: Set<string> = new Set();
  private config: RequestQueueConfig;
  private logger?: Logger;
  private peakQueueLength: number = 0;

  /** Lifecycle hooks */
  public onEnqueued?: (requestId: string, queueLength: number, position: number) => void;
  public onProcessingStarted?: (requestId: string) => void;
  public onProcessingCompleted?: (requestId: string, success: boolean, error?: Error) => void;

  constructor(config: RequestQueueConfig, logger?: Logger) {
    this.config = config;
    this.logger = logger;
    this.log("debug", `RequestQueue initialized (maxSize: ${config.maxSize}, concurrency: ${config.concurrency})`);
  }

  /**
   * Enqueue a request
   */
  async enqueue(
    event: string,
    data: BaseRequest,
    callback: (response: BaseResponse) => void,
    priority: RequestPriority = RequestPriority.MEDIUM,
    timeout?: number
  ): Promise<void> {
    if (this.queue.length >= this.config.maxSize) {
      switch (this.config.queueFullStrategy) {
        case "reject":
          throw new QueueFullError(`Queue is full (${this.config.maxSize} requests)`);
        case "drop_oldest": {
          const dropped = this.queue.shift();
          if (dropped) {
            clearTimeout(dropped.timeoutTimer);
            this.log("warn", `Dropped oldest request: ${dropped.id}`);
          }
          break;
        }
        case "wait":
          break;
      }
    }

    const request: QueuedRequest = {
      id: data.requestId,
      event,
      data,
      callback,
      priority,
      enqueuedAt: Date.now(),
      timeout: timeout || this.config.defaultTimeout,
    };

    // Insert by priority
    let insertIndex = this.queue.length;
    for (let i = 0; i < this.queue.length; i++) {
      if (this.queue[i].priority > priority) {
        insertIndex = i;
        break;
      }
    }

    this.queue.splice(insertIndex, 0, request);

    // Track peak
    if (this.queue.length > this.peakQueueLength) {
      this.peakQueueLength = this.queue.length;
    }

    this.log("debug", `Request enqueued: ${request.id} (position: ${insertIndex}, queueLength: ${this.queue.length})`);

    // Notify lifecycle hook
    if (this.onEnqueued) {
      this.onEnqueued(request.id, this.queue.length, insertIndex);
    }

    // Start processing if possible
    await this.processNext();
  }

  /**
   * Process next request in queue
   */
  private async processNext(): Promise<void> {
    if (this.processing.size >= this.config.concurrency) return;
    if (this.queue.length === 0) return;

    const request = this.queue.shift();
    if (!request) return;

    this.processing.add(request.id);

    // Set timeout
    request.timeoutTimer = setTimeout(() => {
      this.handleTimeout(request);
    }, request.timeout);

    this.log("debug", `Processing request: ${request.id}`);

    // Notify lifecycle hook
    if (this.onProcessingStarted) {
      this.onProcessingStarted(request.id);
    }

    // Execute callback (the actual handler will be called externally)
    try {
      const wrappedCallback = (response: BaseResponse) => {
        clearTimeout(request.timeoutTimer);
        this.completeRequest(request.id, response.success);
        request.callback(response);
      };

      request.callback = wrappedCallback;
    } catch (error) {
      this.log("error", `Error setting up request ${request.id}:`, error);
      this.completeRequest(request.id, false, error instanceof Error ? error : new Error(String(error)));
    }
  }

  private handleTimeout(request: QueuedRequest): void {
    this.processing.delete(request.id);

    this.log("warn", `Request timeout: ${request.id} (${request.timeout}ms)`);

    const response: BaseResponse = {
      requestId: request.id,
      success: false,
      error: {
        code: "1002",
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

    if (this.onProcessingCompleted) {
      this.onProcessingCompleted(request.id, false, new Error("Request timeout"));
    }

    this.processNext().catch((error) => {
      this.log("error", `Error processing queue:`, error);
    });
  }

  completeRequest(requestId: string, success: boolean, error?: Error): void {
    this.processing.delete(requestId);
    this.log("debug", `Request completed: ${requestId} (success: ${success})`);

    if (this.onProcessingCompleted) {
      this.onProcessingCompleted(requestId, success, error);
    }

    this.processNext().catch((err) => {
      this.log("error", `Error processing queue:`, err);
    });
  }

  cancel(requestId: string): boolean {
    const queueIndex = this.queue.findIndex((r) => r.id === requestId);
    if (queueIndex !== -1) {
      const request = this.queue.splice(queueIndex, 1)[0];
      clearTimeout(request.timeoutTimer);
      this.log("debug", `Request cancelled: ${requestId}`);
      return true;
    }

    if (this.processing.has(requestId)) {
      this.log("warn", `Cannot cancel processing request: ${requestId}`);
      return false;
    }

    return false;
  }

  clear(): void {
    this.queue.forEach((request) => {
      clearTimeout(request.timeoutTimer);
    });
    this.queue = [];
    this.log("debug", "Queue cleared");
  }

  getStatus(): QueueStatus {
    return {
      length: this.queue.length,
      processingCount: this.processing.size,
      maxSize: this.config.maxSize,
      isAccepting: this.queue.length < this.config.maxSize,
    };
  }

  getPeakQueueLength(): number {
    return this.peakQueueLength;
  }

  private log(level: "debug" | "info" | "warn" | "error", message: string, ...args: unknown[]): void {
    if (this.logger) {
      this.logger[level](`[RequestQueue] ${message}`, ...args);
    }
  }
}

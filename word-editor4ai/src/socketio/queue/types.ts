/**
 * Request Queue Types
 *
 * Type definitions for the request queue system
 *
 * @module socketio/queue/types
 */

import type { BaseRequest, BaseResponse } from "@office4ai/shared";

/**
 * Request priority levels
 * Lower number = higher priority
 */
export enum RequestPriority {
  HIGH = 0, // User interactions (insert, replace)
  MEDIUM = 1, // Content retrieval (visibleContent, selectedContent)
  LOW = 2, // Background tasks (stats, export)
}

/**
 * Queued request interface
 */
export interface QueuedRequest {
  /** Unique request identifier */
  id: string;
  /** Event name */
  event: string;
  /** Request data */
  data: BaseRequest;
  /** Callback to send response */
  callback: (response: BaseResponse) => void;
  /** Request priority */
  priority: RequestPriority;
  /** Timestamp when request was enqueued */
  enqueuedAt: number;
  /** Timeout in milliseconds */
  timeout: number;
  /** Timeout timer (for cancellation) */
  timeoutTimer?: ReturnType<typeof setTimeout>;
}

/**
 * Queue status information
 */
export interface QueueStatus {
  /** Current number of requests in queue */
  length: number;
  /** Number of requests currently being processed */
  processingCount: number;
  /** Maximum queue size */
  maxSize: number;
  /** Whether the queue is accepting new requests */
  isAccepting: boolean;
}

/**
 * Request queue configuration
 */
export interface RequestQueueConfig {
  /** Maximum number of requests in queue */
  maxSize: number;
  /** Number of concurrent requests (1 = serial) */
  concurrency: number;
  /** Default timeout for requests in milliseconds */
  defaultTimeout: number;
  /** Strategy when queue is full */
  queueFullStrategy: "reject" | "drop_oldest" | "wait";
}

/**
 * Queue full error
 */
export class QueueFullError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "QueueFullError";
  }
}

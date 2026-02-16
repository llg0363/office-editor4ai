/**
 * Request Queue Types
 *
 * @module shared/socketio/queue/types
 */

import type { BaseRequest, BaseResponse } from "../../socketio-types";

/**
 * Request priority levels
 * Lower number = higher priority
 */
export enum RequestPriority {
  HIGH = 0,
  MEDIUM = 1,
  LOW = 2,
}

/**
 * Queued request interface
 */
export interface QueuedRequest {
  id: string;
  event: string;
  data: BaseRequest;
  callback: (response: BaseResponse) => void;
  priority: RequestPriority;
  enqueuedAt: number;
  timeout: number;
  timeoutTimer?: ReturnType<typeof setTimeout>;
}

/**
 * Queue status information
 */
export interface QueueStatus {
  length: number;
  processingCount: number;
  maxSize: number;
  isAccepting: boolean;
}

/**
 * Request queue configuration
 */
export interface RequestQueueConfig {
  maxSize: number;
  concurrency: number;
  defaultTimeout: number;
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

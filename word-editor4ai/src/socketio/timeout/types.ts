/**
 * Timeout Manager Types
 *
 * Type definitions for timeout management
 *
 * @module socketio/timeout/types
 */

import type { BaseResponse } from "@office4ai/shared";

/**
 * Timeout context
 */
export interface TimeoutContext {
  /** Request ID */
  requestId: string;
  /** Event name */
  event: string;
  /** Start timestamp */
  startTime: number;
  /** Timeout in milliseconds */
  timeout: number;
  /** Timer reference */
  timer: ReturnType<typeof setTimeout>;
  /** Callback to send response */
  callback: (response: BaseResponse) => void;
}

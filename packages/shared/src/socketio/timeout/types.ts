/**
 * Timeout Manager Types
 *
 * @module shared/socketio/timeout/types
 */

import type { BaseResponse } from "../../socketio-types";

/**
 * Timeout context
 */
export interface TimeoutContext {
  requestId: string;
  event: string;
  startTime: number;
  timeout: number;
  timer: ReturnType<typeof setTimeout>;
  callback: (response: BaseResponse) => void;
}

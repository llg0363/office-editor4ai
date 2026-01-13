/**
 * Request Queue Module
 *
 * Exports request queue types and classes
 *
 * @module socketio/queue
 */

export { RequestQueue } from "./request-queue";
export {
  QueueFullError,
  type QueuedRequest,
  type QueueStatus,
  type RequestQueueConfig,
  RequestPriority,
} from "./types";

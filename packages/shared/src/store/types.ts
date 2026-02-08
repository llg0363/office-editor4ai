/**
 * Call Record Store Types
 *
 * Type definitions for the call record storage system.
 *
 * @module store/types
 */

/**
 * Call record status
 */
export type CallRecordStatus = "pending" | "processing" | "completed" | "failed" | "timeout";

/**
 * Truncated payload marker
 */
export interface TruncatedPayload {
  __truncated: true;
  __originalSize: number;
  __preview: string;
}

/**
 * Call record representing a single Socket.IO tool invocation
 */
export interface CallRecord {
  /** Unique request identifier */
  requestId: string;
  /** Socket.IO event name (e.g., "word:get:selectedContent") */
  event: string;
  /** Current status of the call */
  status: CallRecordStatus;
  /** Timestamp when the event was received */
  receivedAt: number;
  /** Timestamp when the request was enqueued */
  queuedAt?: number;
  /** Timestamp when processing started */
  processingStartedAt?: number;
  /** Timestamp when the request completed */
  completedAt?: number;
  /** Total duration in milliseconds */
  duration?: number;
  /** Queue length at time of enqueue */
  queueLength?: number;
  /** Position in queue */
  queuePosition?: number;
  /** Request payload (may be truncated) */
  requestPayload?: unknown;
  /** Response payload (may be truncated) */
  responsePayload?: unknown;
  /** Error information (if failed) */
  error?: {
    code?: string;
    message: string;
    stack?: string;
    details?: unknown;
  };
}

/**
 * Configuration for CallRecordStore
 */
export interface CallRecordStoreConfig {
  /** Maximum number of records to keep in memory (default: 100) */
  maxRecords: number;
  /** Maximum payload size in characters before truncation (default: 5120 = 5KB) */
  maxPayloadSize: number;
  /** localStorage key for persisted records (default: 'call-records') */
  storageKey: string;
}

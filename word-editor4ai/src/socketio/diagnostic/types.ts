/**
 * Diagnostic Logger Types
 *
 * Type definitions for diagnostic logging
 *
 * @module socketio/diagnostic/types
 */

/**
 * Request lifecycle status
 */
export type LifecycleStatus = "pending" | "processing" | "completed" | "failed" | "timeout";

/**
 * Event lifecycle tracking
 */
export interface EventLifecycle {
  /** Request ID */
  requestId: string;
  /** Event name */
  event: string;
  /** Timestamp when event was received */
  receivedAt: number;
  /** Timestamp when request was enqueued */
  queuedAt?: number;
  /** Timestamp when processing started */
  processingStartedAt?: number;
  /** Timestamp when request was completed */
  completedAt?: number;
  /** Queue length at time of enqueue */
  queueLength?: number;
  /** Position in queue */
  queuePosition?: number;
  /** Total duration in milliseconds */
  duration?: number;
  /** Current status */
  status: LifecycleStatus;
  /** Error information (if failed) */
  error?: ErrorContext;
}

/**
 * Error context
 */
export interface ErrorContext {
  /** Error code */
  code?: string;
  /** Error message */
  message: string;
  /** Stack trace */
  stack?: string;
  /** Additional error details */
  details?: unknown;
}

/**
 * Performance metrics
 */
export interface PerformanceMetrics {
  /** Total number of requests */
  totalRequests: number;
  /** Number of successful requests */
  successfulRequests: number;
  /** Number of failed requests */
  failedRequests: number;
  /** Number of timeout requests */
  timeoutRequests: number;
  /** Average time in queue (milliseconds) */
  avgQueueTime: number;
  /** Average processing time (milliseconds) */
  avgProcessingTime: number;
  /** Current queue length */
  currentQueueLength: number;
  /** Peak queue length */
  peakQueueLength: number;
  /** Success rate (0-1) */
  successRate: number;
}

/**
 * Diagnostic logger configuration
 */
export interface DiagnosticConfig {
  /** Whether diagnostic logging is enabled */
  enabled: boolean;
  /** Maximum number of lifecycle histories to keep */
  maxLifecycleHistory: number;
  /** Log level */
  logLevel: "debug" | "info" | "warn" | "error";
}

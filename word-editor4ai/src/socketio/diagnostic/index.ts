/**
 * Diagnostic Logger Module
 *
 * Exports diagnostic logger types and classes
 *
 * @module socketio/diagnostic
 */

export { DiagnosticLogger } from "./diagnostic-logger";
export { PerformanceMetricsCalculator } from "./performance-metrics";
export type {
  EventLifecycle,
  ErrorContext,
  LifecycleStatus,
  PerformanceMetrics,
  DiagnosticConfig,
  TruncatedPayload,
} from "./types";

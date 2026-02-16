/**
 * Socket.IO Shared Infrastructure
 *
 * Common infrastructure for Socket.IO clients across Word, PPT, and Excel add-ins.
 *
 * @module shared/socketio
 */

// Types
export type {
  Logger,
  ConnectionStatus,
  ConnectionState,
  RequestHandler,
  HandlerRegistration,
  SocketClientEvent,
  ConnectionOptions,
  StatusChangeListener,
  ListenerManager,
} from "./types";
export { LogLevel } from "./types";

// Config
export type { SocketIOConfig, QueueConfig, DiagnosticConfig } from "./config";
export { mergeConfig } from "./config";

// Handlers
export { BaseHandler } from "./handlers";
export { HandlerRegistry } from "./handlers";

// Diagnostic
export { DiagnosticLogger, PerformanceMetricsCalculator } from "./diagnostic";
export type {
  EventLifecycle,
  ErrorContext as DiagnosticErrorContext,
  LifecycleStatus,
  PerformanceMetrics,
  TruncatedPayload,
  DiagnosticConfig as DiagnosticLoggerConfig,
} from "./diagnostic";

// Error
export { EnhancedErrorHandler, ErrorClassifier, ErrorType } from "./error";
export type { ErrorHandlingContext } from "./error";

// Queue
export { RequestQueue, QueueFullError, RequestPriority } from "./queue";
export type { QueuedRequest, QueueStatus, RequestQueueConfig } from "./queue";

// Timeout
export { TimeoutManager } from "./timeout";
export type { TimeoutContext } from "./timeout";

// Utils
export {
  generateRequestId,
  generateClientId,
  createErrorHandler,
  mapErrorToErrorCode,
  validateRequest as validateSocketRequest,
  validateHandshakeData,
  ValidationError,
} from "./utils";

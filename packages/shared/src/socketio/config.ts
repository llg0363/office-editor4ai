/**
 * Socket.IO Configuration
 *
 * Configuration interfaces for Socket.IO clients.
 * Application-specific defaults (namespace, URL) are defined in each app.
 *
 * @module shared/socketio/config
 */

/**
 * Request queue configuration
 */
export interface QueueConfig {
  /** Maximum number of requests in queue (default: 50) */
  maxSize: number;

  /** Number of concurrent requests (default: 1 = serial execution) */
  concurrency: number;

  /** Default timeout for requests in milliseconds (default: 30000) */
  defaultTimeout: number;

  /** Strategy when queue is full (default: 'reject') */
  queueFullStrategy: "reject" | "drop_oldest" | "wait";
}

/**
 * Diagnostic logging configuration
 */
export interface DiagnosticConfig {
  /** Whether diagnostic logging is enabled (default: true) */
  enabled: boolean;

  /** Maximum number of lifecycle histories to keep (default: 100) */
  maxLifecycleHistory: number;

  /** Log level for diagnostic messages (default: 'debug') */
  logLevel: "debug" | "info" | "warn" | "error";
}

/**
 * Socket.IO client configuration options
 */
export interface SocketIOConfig {
  /** Server URL (default: http://127.0.0.1:3000) */
  serverUrl: string;

  /** Namespace path (e.g. /word, /ppt, /excel) */
  namespace: string;

  /** Enable detailed logging (default: false in production) */
  enableLogging: boolean;

  /** Connection timeout in milliseconds (default: 10000) */
  connectionTimeout: number;

  /** Reconnection attempts (default: 5) */
  reconnectionAttempts: number;

  /** Reconnection delay in milliseconds (default: 1000) */
  reconnectionDelay: number;

  /** Reconnection delay max in milliseconds (default: 5000) */
  reconnectionDelayMax: number;

  /** Enable automatic reconnection (default: true) */
  autoReconnect: boolean;

  /** Request timeout in milliseconds (default: 30000) */
  requestTimeout: number;

  /** Client ID (auto-generated if not provided) */
  clientId?: string;

  /** Request queue configuration (optional) */
  queueConfig?: QueueConfig;

  /** Diagnostic logging configuration (optional) */
  diagnosticConfig?: DiagnosticConfig;
}

/**
 * Merge user config with a base config
 */
export function mergeConfig(
  baseConfig: SocketIOConfig,
  userConfig?: Partial<SocketIOConfig>
): SocketIOConfig {
  return {
    ...baseConfig,
    ...userConfig,
  };
}

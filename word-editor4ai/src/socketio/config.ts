/**
 * Socket.IO Configuration
 *
 * Configuration management for Word Socket.IO client.
 *
 * @module socketio/config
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

  /** Namespace path (default: /word) */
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
 * Default configuration for development environment
 */
export const defaultConfig: SocketIOConfig = {
  serverUrl:
    (typeof process !== "undefined" && process.env.SOCKET_IO_URL) || "https://127.0.0.1:4443",
  namespace: "/word",
  enableLogging: typeof process !== "undefined" && process.env.NODE_ENV === "development",
  connectionTimeout: 10000,
  reconnectionAttempts: 5,
  reconnectionDelay: 1000,
  reconnectionDelayMax: 5000,
  autoReconnect: true,
  requestTimeout: 30000,
  queueConfig: {
    maxSize: 50,
    concurrency: 1, // Serial execution to prevent Office.js conflicts
    defaultTimeout: 30000,
    queueFullStrategy: "reject",
  },
  diagnosticConfig: {
    enabled: true,
    maxLifecycleHistory: 100,
    logLevel: "debug",
  },
};

/**
 * Default configuration for production environment
 */
export const productionConfig: SocketIOConfig = {
  ...defaultConfig,
  enableLogging: false,
  reconnectionAttempts: 3,
  queueConfig: {
    maxSize: 100,
    concurrency: 1,
    defaultTimeout: 30000,
    queueFullStrategy: "reject",
  },
  diagnosticConfig: {
    enabled: true, // Keep diagnostic enabled in production for monitoring
    maxLifecycleHistory: 50,
    logLevel: "info",
  },
};

/**
 * Merge user config with defaults
 */
export function mergeConfig(userConfig?: Partial<SocketIOConfig>): SocketIOConfig {
  const baseConfig =
    typeof process !== "undefined" && process.env.NODE_ENV === "production"
      ? productionConfig
      : defaultConfig;

  return {
    ...baseConfig,
    ...userConfig,
  };
}

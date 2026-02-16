/**
 * Word Socket.IO Configuration
 *
 * Word-specific configuration defaults for Socket.IO client.
 *
 * @module socketio/config
 */

import type { SocketIOConfig } from "@office4ai/shared/socketio";
import { mergeConfig } from "@office4ai/shared/socketio";

/**
 * Default configuration for Word development environment
 */
export const wordDefaultConfig: SocketIOConfig = {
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
 * Default configuration for Word production environment
 */
export const wordProductionConfig: SocketIOConfig = {
  ...wordDefaultConfig,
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
 * Merge user config with Word defaults
 */
export function mergeWordConfig(userConfig?: Partial<SocketIOConfig>): SocketIOConfig {
  const baseConfig =
    typeof process !== "undefined" && process.env.NODE_ENV === "production"
      ? wordProductionConfig
      : wordDefaultConfig;

  return mergeConfig(baseConfig, userConfig);
}

// Backward compatibility aliases
export { wordDefaultConfig as defaultConfig };
export { wordProductionConfig as productionConfig };

/**
 * PPT Socket.IO Configuration
 *
 * PPT-specific configuration defaults for Socket.IO client.
 *
 * @module socketio/config
 */

import type { SocketIOConfig } from "@office4ai/shared/socketio";
import { mergeConfig } from "@office4ai/shared/socketio";

/**
 * Default configuration for PPT development environment
 */
export const pptDefaultConfig: SocketIOConfig = {
  serverUrl:
    (typeof process !== "undefined" && process.env.SOCKET_IO_URL) || "https://127.0.0.1:4443",
  namespace: "/ppt",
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
 * Default configuration for PPT production environment
 */
export const pptProductionConfig: SocketIOConfig = {
  ...pptDefaultConfig,
  enableLogging: false,
  reconnectionAttempts: 3,
  queueConfig: {
    maxSize: 100,
    concurrency: 1,
    defaultTimeout: 30000,
    queueFullStrategy: "reject",
  },
  diagnosticConfig: {
    enabled: true,
    maxLifecycleHistory: 50,
    logLevel: "info",
  },
};

/**
 * Merge user config with PPT defaults
 */
export function mergePptConfig(userConfig?: Partial<SocketIOConfig>): SocketIOConfig {
  const baseConfig =
    typeof process !== "undefined" && process.env.NODE_ENV === "production"
      ? pptProductionConfig
      : pptDefaultConfig;

  return mergeConfig(baseConfig, userConfig);
}

/**
 * Socket.IO Configuration
 *
 * Configuration management for Word Socket.IO client.
 *
 * @module socketio/config
 */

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
}

/**
 * Default configuration for development environment
 */
export const defaultConfig: SocketIOConfig = {
  serverUrl: (typeof process !== 'undefined' && process.env.SOCKET_IO_URL) || 'https://127.0.0.1:4443',
  namespace: '/word',
  enableLogging: typeof process !== 'undefined' && process.env.NODE_ENV === 'development',
  connectionTimeout: 10000,
  reconnectionAttempts: 5,
  reconnectionDelay: 1000,
  reconnectionDelayMax: 5000,
  autoReconnect: true,
  requestTimeout: 30000,
};

/**
 * Default configuration for production environment
 */
export const productionConfig: SocketIOConfig = {
  ...defaultConfig,
  enableLogging: false,
  reconnectionAttempts: 3,
};

/**
 * Merge user config with defaults
 */
export function mergeConfig(
  userConfig?: Partial<SocketIOConfig>
): SocketIOConfig {
  const baseConfig =
    (typeof process !== 'undefined' && process.env.NODE_ENV === 'production')
      ? productionConfig
      : defaultConfig;

  return {
    ...baseConfig,
    ...userConfig,
  };
}

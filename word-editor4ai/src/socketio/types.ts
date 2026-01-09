/**
 * Socket.IO Type Aliases
 *
 * Re-exports shared types from @/shared and adds local type definitions.
 *
 * @module socketio/types
 */

// Import types for use in this file
import type { BaseRequest, BaseResponse } from "@office4ai/shared";
import { ClientEvents } from "@office4ai/shared";

// Re-export all shared types
export * from "@office4ai/shared";

// Re-export WordProtocol from local types
export { WordProtocol } from "./types/protocol";

// Re-export SocketIOConfig from config
export type { SocketIOConfig } from "./config";

// ============================================================================
// Local Type Definitions
// ============================================================================

/**
 * Connection status
 */
export type ConnectionStatus =
  | "disconnected"
  | "connecting"
  | "connected"
  | "reconnecting"
  | "failed";

/**
 * Connection state information
 */
export interface ConnectionState {
  status: ConnectionStatus;
  socketId?: string;
  sessionId?: string;
  connectedAt?: number;
  lastError?: Error;
  reconnectAttempts?: number;
}

/**
 * Client event data (fire-and-forget, Client → Server)
 */
export type ClientEvent =
  | ClientEvents.ConnectionStatusEvent
  | ClientEvents.SelectionChangedEvent
  | ClientEvents.DocumentModifiedEvent;

/**
 * Request handler function type
 */
export type RequestHandler<T extends BaseRequest = BaseRequest> = (
  request: T,
  callback: (response: BaseResponse) => void
) => void | Promise<void>;

/**
 * Event handler registration
 */
export interface HandlerRegistration {
  event: string;
  handler: RequestHandler;
}

/**
 * Socket.IO client event names
 */
export type SocketClientEvent =
  | "connect"
  | "disconnect"
  | "error"
  | "reconnect"
  | "reconnect_attempt"
  | "reconnect_failed"
  | "connection:established";

/**
 * Log levels
 */
export enum LogLevel {
  DEBUG = 0,
  INFO = 1,
  WARN = 2,
  ERROR = 3,
}

/**
 * Logger interface
 */
export interface Logger {
  debug(message: string, ...args: unknown[]): void;
  info(message: string, ...args: unknown[]): void;
  warn(message: string, ...args: unknown[]): void;
  error(message: string, ...args: unknown[]): void;
}

/**
 * Connection options
 */
export interface ConnectionOptions {
  clientId: string;
  documentUri: string;
}

/**
 * Status change listener callback
 */
export type StatusChangeListener = (state: ConnectionState) => void;

/**
 * Listener management
 */
export interface ListenerManager {
  addListener(callback: StatusChangeListener): () => void;
  removeListener(callback: StatusChangeListener): void;
  notifyListeners(state: ConnectionState): void;
}

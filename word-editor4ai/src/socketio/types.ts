/**
 * Socket.IO Type Aliases
 *
 * Re-exports shared types from @office4ai/shared and adds local type definitions.
 *
 * @module socketio/types
 */

import { ClientEvents } from "@office4ai/shared";

// Re-export all shared types
export * from "@office4ai/shared";

// Re-export Socket.IO infrastructure types from shared package
export type {
  ConnectionStatus,
  ConnectionState,
  Logger,
  RequestHandler,
  HandlerRegistration,
  SocketClientEvent,
  ConnectionOptions,
  StatusChangeListener,
  ListenerManager,
} from "@office4ai/shared/socketio";
export { LogLevel } from "@office4ai/shared/socketio";

// Re-export WordProtocol from local types
export { WordProtocol } from "./types/protocol";

// Re-export SocketIOConfig from shared package (via local config)
export type { SocketIOConfig } from "@office4ai/shared/socketio";

// ============================================================================
// Word-specific Type Definitions
// ============================================================================

/**
 * Client event data (fire-and-forget, Client -> Server)
 */
export type ClientEvent =
  | ClientEvents.ConnectionStatusEvent
  | ClientEvents.SelectionChangedEvent
  | ClientEvents.DocumentModifiedEvent;

/**
 * Word Socket.IO Client
 *
 * Socket.IO client integration for Word Add-In.
 * Provides bidirectional communication with office4ai workspace.
 *
 * @module socketio
 */

export { WordSocketClient } from "./client";
export { wordDefaultConfig as defaultConfig, mergeWordConfig } from "./config";
export type { SocketIOConfig } from "@office4ai/shared/socketio";

// Export types
export * from "./types";

// Export Word-specific utilities
export { getStableDocumentUri } from "./utils";

// Export Word handlers
export { WordHandlers } from "./handlers";

// Re-export shared utilities for backward compatibility
export { generateClientId, validateHandshakeData } from "@office4ai/shared/socketio";
export { createErrorHandler, mapErrorToErrorCode } from "@office4ai/shared/socketio";

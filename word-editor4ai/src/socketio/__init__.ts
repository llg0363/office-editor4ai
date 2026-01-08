/**
 * Word Socket.IO Client
 *
 * Socket.IO client integration for Word Add-In.
 * Provides bidirectional communication with office4ai workspace.
 *
 * @module socketio
 */

export { WordSocketClient } from "./client";
export { SocketIOConfig, defaultConfig } from "./config";

// Export types and utilities (handle duplicates by selective re-export)
export * from "./types";

// Export utilities that are not already exported from types
export { generateClientId } from "./utils/request-id";
export { createErrorHandler, mapErrorToErrorCode } from "./utils/error-handler";
export { validateHandshakeData } from "./utils/validators";

export * from "./handlers";

/**
 * Utility Functions
 *
 * Utility functions for Socket.IO client operations.
 *
 * @module socketio/utils
 */

export { generateRequestId, generateClientId } from "./request-id";
export { createErrorHandler, mapErrorToErrorCode } from "./error-handler";
export { validateRequest, validateHandshakeData } from "./validators";
export { getStableDocumentUri } from "./document-uri";

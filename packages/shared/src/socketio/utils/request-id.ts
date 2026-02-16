/**
 * Request ID Generator
 *
 * Generates unique request IDs for Socket.IO communication.
 *
 * @module shared/socketio/utils/request-id
 */

/**
 * Generate a unique request ID
 *
 * Format: {prefix}-{timestamp}-{random}
 */
export function generateRequestId(prefix: string = "req"): string {
  const timestamp = Date.now();
  const random = Math.random().toString(36).substring(2, 11);
  return `${prefix}-${timestamp}-${random}`;
}

/**
 * Generate a client ID with a given prefix
 */
export function generateClientId(prefix: string = "client"): string {
  return generateRequestId(prefix);
}

/**
 * Extract timestamp from request ID
 */
export function extractTimestamp(requestId: string): number | null {
  const parts = requestId.split("-");
  if (parts.length < 2) return null;
  const timestamp = parseInt(parts[1], 10);
  return isNaN(timestamp) ? null : timestamp;
}

/**
 * Check if request ID is valid
 */
export function isValidRequestId(requestId: string): boolean {
  const parts = requestId.split("-");
  return parts.length >= 2 && !isNaN(parseInt(parts[1], 10));
}

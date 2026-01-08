/**
 * Request ID Generator
 *
 * Generates unique request IDs for Socket.IO communication.
 *
 * @module socketio/utils/request-id
 */

/**
 * Generate a unique request ID
 *
 * Format: {prefix}-{timestamp}-{random}
 * Example: req-1704067200000-a1b2c3d4e
 *
 * @param prefix - Optional prefix for the ID (default: 'req')
 * @returns Unique request ID
 */
export function generateRequestId(prefix: string = "req"): string {
  const timestamp = Date.now();
  const random = Math.random().toString(36).substring(2, 11);
  return `${prefix}-${timestamp}-${random}`;
}

/**
 * Generate a client ID
 *
 * Format: word-client-{timestamp}-{random}
 *
 * @returns Unique client ID
 */
export function generateClientId(): string {
  return generateRequestId("word-client");
}

/**
 * Extract timestamp from request ID
 *
 * @param requestId - Request ID to parse
 * @returns Timestamp in milliseconds, or null if invalid
 */
export function extractTimestamp(requestId: string): number | null {
  const parts = requestId.split("-");
  if (parts.length < 2) {
    return null;
  }

  const timestamp = parseInt(parts[1], 10);
  return isNaN(timestamp) ? null : timestamp;
}

/**
 * Check if request ID is valid
 *
 * @param requestId - Request ID to validate
 * @returns True if valid
 */
export function isValidRequestId(requestId: string): boolean {
  const parts = requestId.split("-");
  return parts.length >= 2 && !isNaN(parseInt(parts[1], 10));
}

/**
 * Request/Response Validators
 *
 * Validation utilities for Socket.IO requests and responses.
 *
 * @module socketio/utils/validators
 */

import type { BaseRequest, BaseResponse, HandshakeData } from "@office4ai/shared";

/**
 * Validation error
 */
export class ValidationError extends Error {
  constructor(message: string) {
    super(`Validation error: ${message}`);
    this.name = "ValidationError";
  }
}

/**
 * Validate base request fields
 *
 * @param request - Request to validate
 * @returns True if valid, throws ValidationError if invalid
 */
export function validateRequest(request: unknown): request is BaseRequest {
  if (!request || typeof request !== "object") {
    throw new ValidationError("Request must be an object");
  }

  const req = request as Partial<BaseRequest>;

  if (!req.requestId || typeof req.requestId !== "string") {
    throw new ValidationError("Missing or invalid requestId");
  }

  if (!req.documentUri || typeof req.documentUri !== "string") {
    throw new ValidationError("Missing or invalid documentUri");
  }

  // Validate documentUri format
  // 支持的格式 / Supported formats:
  // - file:/// (已保存文档 / Saved documents)
  // - word:session- (未保存文档 / Unsaved documents)
  // - http:// / https:// (远程文档 / Remote documents)
  if (
    !req.documentUri.startsWith("file:///") &&
    !req.documentUri.startsWith("word:session-") &&
    !req.documentUri.startsWith("http://") &&
    !req.documentUri.startsWith("https://")
  ) {
    throw new ValidationError(
      "documentUri must start with file:///, word:session-, http://, or https://"
    );
  }

  return true;
}

/**
 * Validate handshake data
 *
 * @param data - Handshake data to validate
 * @returns True if valid, throws ValidationError if invalid
 */
export function validateHandshakeData(data: unknown): data is HandshakeData {
  if (!data || typeof data !== "object") {
    throw new ValidationError("Handshake data must be an object");
  }

  const handshake = data as Partial<HandshakeData>;

  if (!handshake.clientId || typeof handshake.clientId !== "string") {
    throw new ValidationError("Missing or invalid clientId");
  }

  if (!handshake.documentUri || typeof handshake.documentUri !== "string") {
    throw new ValidationError("Missing or invalid documentUri");
  }

  return true;
}

/**
 * Validate base response fields
 *
 * @param response - Response to validate
 * @returns True if valid, throws ValidationError if invalid
 */
export function validateResponse(response: unknown): response is BaseResponse {
  if (!response || typeof response !== "object") {
    throw new ValidationError("Response must be an object");
  }

  const res = response as Partial<BaseResponse>;

  if (!res.requestId || typeof res.requestId !== "string") {
    throw new ValidationError("Missing or invalid requestId in response");
  }

  if (typeof res.success !== "boolean") {
    throw new ValidationError("Missing or invalid success flag in response");
  }

  if (!res.timestamp || typeof res.timestamp !== "number") {
    throw new ValidationError("Missing or invalid timestamp in response");
  }

  // If failed, must have error
  if (res.success === false && !res.error) {
    throw new ValidationError("Failed response must have error details");
  }

  // If error present, validate it
  if (res.error) {
    if (!res.error.code || typeof res.error.code !== "string") {
      throw new ValidationError("Error must have a code");
    }

    if (!res.error.message || typeof res.error.message !== "string") {
      throw new ValidationError("Error must have a message");
    }
  }

  return true;
}

/**
 * Validate string parameter
 *
 * @param value - Value to validate
 * @param paramName - Parameter name for error message
 * @returns Validated string
 */
export function validateString(value: unknown, paramName: string): string {
  if (typeof value !== "string" || value.trim().length === 0) {
    throw new ValidationError(`${paramName} must be a non-empty string`);
  }
  return value;
}

/**
 * Validate optional string parameter
 *
 * @param value - Value to validate
 * @param paramName - Parameter name for error message
 * @returns Validated string or undefined
 */
export function validateOptionalString(value: unknown, paramName: string): string | undefined {
  if (value === undefined || value === null) {
    return undefined;
  }

  if (typeof value !== "string") {
    throw new ValidationError(`${paramName} must be a string if provided`);
  }

  return value;
}

/**
 * Validate number parameter
 *
 * @param value - Value to validate
 * @param paramName - Parameter name for error message
 * @param min - Minimum value (optional)
 * @param max - Maximum value (optional)
 * @returns Validated number
 */
export function validateNumber(
  value: unknown,
  paramName: string,
  min?: number,
  max?: number
): number {
  if (typeof value !== "number" || isNaN(value)) {
    throw new ValidationError(`${paramName} must be a valid number`);
  }

  if (min !== undefined && value < min) {
    throw new ValidationError(`${paramName} must be at least ${min}`);
  }

  if (max !== undefined && value > max) {
    throw new ValidationError(`${paramName} must be at most ${max}`);
  }

  return value;
}

/**
 * Validate enum parameter
 *
 * @param value - Value to validate
 * @param allowedValues - Allowed values
 * @param paramName - Parameter name for error message
 * @returns Validated enum value
 */
export function validateEnum<T extends string>(
  value: unknown,
  allowedValues: readonly T[],
  paramName: string
): T {
  if (typeof value !== "string") {
    throw new ValidationError(`${paramName} must be a string`);
  }

  if (!allowedValues.includes(value as T)) {
    throw new ValidationError(`${paramName} must be one of: ${allowedValues.join(", ")}`);
  }

  return value as T;
}

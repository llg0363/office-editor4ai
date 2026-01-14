/**
 * Queue Mock Utilities
 *
 * Mock objects and helper functions for queue testing.
 */

import { vi, expect } from "vitest";
import type { QueuedRequest, RequestQueueConfig } from "@/socketio/queue/types";
import { RequestPriority } from "@/socketio/queue/types";
import type { BaseRequest, BaseResponse } from "@office4ai/shared";

/**
 * Timeout error details
 */
interface TimeoutErrorDetails {
  timeout: number;
  [key: string]: unknown;
}

/**
 * Create a mock logger
 */
export function createMockLogger() {
  return {
    debug: vi.fn(),
    info: vi.fn(),
    warn: vi.fn(),
    error: vi.fn(),
  };
}

/**
 * Create a default queue configuration
 */
export function createMockQueueConfig(overrides?: Partial<RequestQueueConfig>): RequestQueueConfig {
  return {
    maxSize: 10,
    concurrency: 1,
    defaultTimeout: 30000,
    queueFullStrategy: "reject",
    ...overrides,
  };
}

/**
 * Create a mock queued request
 */
export function createMockRequest(id: string, overrides?: Partial<QueuedRequest>): QueuedRequest {
  return {
    id,
    event: "test:event",
    data: {
      requestId: id,
      timestamp: Date.now(),
    } as BaseRequest,
    callback: vi.fn() as any, // Vitest mock function with .mock property
    priority: RequestPriority.MEDIUM,
    enqueuedAt: Date.now(),
    timeout: 30000,
    ...overrides,
  };
}

/**
 * Create a mock request with specific priority
 */
export function createMockRequestWithPriority(
  id: string,
  priority: RequestPriority
): QueuedRequest {
  return createMockRequest(id, { priority });
}

/**
 * Create a high priority mock request
 */
export function createHighPriorityRequest(id: string): QueuedRequest {
  return createMockRequest(id, { priority: RequestPriority.HIGH });
}

/**
 * Create a low priority mock request
 */
export function createLowPriorityRequest(id: string): QueuedRequest {
  return createMockRequest(id, { priority: RequestPriority.LOW });
}

/**
 * Create a mock request with specific timeout
 */
export function createMockRequestWithTimeout(id: string, timeout: number): QueuedRequest {
  return createMockRequest(id, { timeout });
}

/**
 * Create a mock callback that returns a specific response
 */
export function createMockCallback(response?: BaseResponse): ReturnType<typeof vi.fn> {
  return vi.fn(() => response) as any;
}

/**
 * Create a slow callback that resolves after a delay
 * Useful for testing concurrency
 */
export function createSlowCallback(delay: number): ReturnType<typeof vi.fn> {
  return vi.fn(async () => {
    await new Promise((resolve) => setTimeout(resolve, delay));
  }) as any;
}

/**
 * Create a failing callback that throws an error
 */
export function createFailingCallback(error: Error): ReturnType<typeof vi.fn> {
  return vi.fn(() => {
    throw error;
  }) as any;
}

/**
 * Create multiple mock requests with sequential IDs
 */
export function createMultipleMockRequests(
  count: number,
  _startId: string = "req0"
): QueuedRequest[] {
  const requests: QueuedRequest[] = [];
  for (let i = 0; i < count; i++) {
    requests.push(createMockRequest(`req${i}`));
  }
  return requests;
}

/**
 * Create multiple mock requests with different priorities
 */
export function createMixedPriorityRequests(): QueuedRequest[] {
  return [
    createMockRequestWithPriority("req1", RequestPriority.HIGH),
    createMockRequestWithPriority("req2", RequestPriority.LOW),
    createMockRequestWithPriority("req3", RequestPriority.MEDIUM),
    createMockRequestWithPriority("req4", RequestPriority.HIGH),
    createMockRequestWithPriority("req5", RequestPriority.LOW),
  ];
}

/**
 * Wait for a specific duration (for async tests)
 */
export function wait(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Create a mock lifecycle hooks object
 */
export function createMockLifecycleHooks() {
  return {
    onProcessingStarted: vi.fn() as any,
    onProcessingCompleted: vi.fn() as any,
  };
}

/**
 * Assert that a callback was called with success
 */
export function expectCallbackSuccess(
  callback: ReturnType<typeof vi.fn>,
  expectedRequestId: string
) {
  expect(callback).toHaveBeenCalledTimes(1);
  const response = callback.mock.calls[0][0] as BaseResponse;
  expect(response.requestId).toBe(expectedRequestId);
  expect(response.success).toBe(true);
}

/**
 * Assert that a callback was called with failure
 */
export function expectCallbackFailure(
  callback: ReturnType<typeof vi.fn>,
  expectedRequestId: string
) {
  expect(callback).toHaveBeenCalledTimes(1);
  const response = callback.mock.calls[0][0] as BaseResponse;
  expect(response.requestId).toBe(expectedRequestId);
  expect(response.success).toBe(false);
  expect(response.error).toBeDefined();
}

/**
 * Assert that a callback was called with timeout error
 */
export function expectCallbackTimeout(
  callback: ReturnType<typeof vi.fn>,
  expectedRequestId: string
) {
  expect(callback).toHaveBeenCalledTimes(1);
  const response = callback.mock.calls[0][0] as BaseResponse;
  expect(response.requestId).toBe(expectedRequestId);
  expect(response.success).toBe(false);
  expect(response.error?.code).toBe("1002"); // TIMEOUT
  const details = response.error?.details as TimeoutErrorDetails | undefined;
  expect(details?.timeout).toBeDefined();
}

/**
 * Get the first call's response from a mock callback
 */
export function getMockCallbackResponse(callback: ReturnType<typeof vi.fn>): BaseResponse {
  return (callback as any).mock.calls[0][0] as BaseResponse;
}

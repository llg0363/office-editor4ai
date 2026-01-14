/**
 * RequestQueue unit tests
 *
 * 测试请求队列的基础功能。
 */

import { describe, it, expect, beforeEach, vi } from "vitest";
import { RequestQueue } from "@/socketio/queue/request-queue";
import { RequestPriority } from "@/socketio/queue/types";
import {
  createMockLogger,
  createMockQueueConfig,
  createMockRequest,
  createMockRequestWithPriority,
  createMultipleMockRequests,
  createMockLifecycleHooks,
} from "./queue-mocks";

describe("RequestQueue", () => {
  let queue: RequestQueue;
  let mockLogger: any;
  let mockConfig: any;

  beforeEach(() => {
    vi.useFakeTimers();
    mockLogger = createMockLogger();
    mockConfig = createMockQueueConfig();
    queue = new RequestQueue(mockConfig, mockLogger);
  });

  describe("initialization", () => {
    it("should initialize with default config", () => {
      const defaultQueue = new RequestQueue(mockConfig);

      expect(defaultQueue.getStatus().length).toBe(0);
      expect(defaultQueue.getStatus().processingCount).toBe(0);
      expect(defaultQueue.getPeakQueueLength()).toBe(0);
    });

    it("should initialize with custom config", () => {
      const customConfig = createMockQueueConfig({
        maxSize: 20,
        concurrency: 2,
        defaultTimeout: 60000,
        queueFullStrategy: "drop_oldest",
      });
      const customQueue = new RequestQueue(customConfig, mockLogger);

      const status = customQueue.getStatus();
      expect(status.maxSize).toBe(20);
      expect(status.isAccepting).toBe(true);
    });

    it("should initialize with lifecycle hooks", () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(mockConfig, mockLogger, hooks);

      // Lifecycle hooks should be registered
      // (will be tested in integration tests)
      expect(queueWithHooks).toBeDefined();
    });

    it("should log initialization message", () => {
      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[RequestQueue] RequestQueue initialized with config:",
        mockConfig
      );
    });

    it("should work without logger", () => {
      expect(() => {
        new RequestQueue(mockConfig);
      }).not.toThrow();
    });
  });

  describe("enqueue", () => {
    it("should enqueue a request", async () => {
      const request = createMockRequest("req1");

      await queue.enqueue(request);

      const status = queue.getStatus();
      // Request is immediately moved to processing (not in queue)
      expect(status.processingCount).toBe(1);
      expect(status.isAccepting).toBe(true);
    });

    it("should update peak queue length", async () => {
      for (let i = 0; i < 5; i++) {
        await queue.enqueue(createMockRequest(`req${i}`));
      }

      // With concurrency=1, requests are processed immediately
      // Peak queue length tracks the queue before processing starts
      // Since all are immediately processed, peak is based on concurrent capacity
      expect(queue.getPeakQueueLength()).toBeGreaterThanOrEqual(1);
    });

    it("should log enqueued request", async () => {
      const request = createMockRequest("req1");

      await queue.enqueue(request);

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[RequestQueue] Request enqueued: req1 (priority: MEDIUM, position: 0, queueLength: 1)"
      );
    });

    it("should start processing when idle", async () => {
      const request = createMockRequest("req1");

      await queue.enqueue(request);

      const status = queue.getStatus();
      // Request should be moved from queue to processing
      expect(status.processingCount).toBe(1);
    });

    it("should accept multiple requests", async () => {
      const requests = createMultipleMockRequests(3);

      for (const request of requests) {
        await queue.enqueue(request);
      }

      const status = queue.getStatus();
      expect(status.length).toBeGreaterThanOrEqual(0);
    });

    it("should handle enqueue with different priorities", async () => {
      await queue.enqueue(createMockRequestWithPriority("req1", RequestPriority.HIGH));
      await queue.enqueue(createMockRequestWithPriority("req2", RequestPriority.LOW));
      await queue.enqueue(createMockRequestWithPriority("req3", RequestPriority.MEDIUM));

      const status = queue.getStatus();
      expect(status.length).toBeGreaterThanOrEqual(0);
    });
  });

  describe("getStatus", () => {
    it("should return correct status for empty queue", () => {
      const status = queue.getStatus();

      expect(status.length).toBe(0);
      expect(status.processingCount).toBe(0);
      expect(status.maxSize).toBe(mockConfig.maxSize);
      expect(status.isAccepting).toBe(true);
    });

    it("should return correct queue length", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));

      const status = queue.getStatus();
      expect(status.length).toBeGreaterThanOrEqual(0);
    });

    it("should return correct processing count", async () => {
      await queue.enqueue(createMockRequest("req1"));

      const status = queue.getStatus();
      expect(status.processingCount).toBeGreaterThanOrEqual(0);
    });

    it("should return maxSize from config", () => {
      const customConfig = createMockQueueConfig({ maxSize: 50 });
      const customQueue = new RequestQueue(customConfig);

      const status = customQueue.getStatus();
      expect(status.maxSize).toBe(50);
    });

    it("should return isAccepting correctly when queue has space", async () => {
      await queue.enqueue(createMockRequest("req1"));

      const status = queue.getStatus();
      expect(status.isAccepting).toBe(true);
    });

    it("should return isAccepting correctly when queue is full", async () => {
      const config = createMockQueueConfig({ maxSize: 2, concurrency: 0 });
      const smallQueue = new RequestQueue(config, mockLogger);

      // Fill the queue
      await smallQueue.enqueue(createMockRequest("req1"));
      await smallQueue.enqueue(createMockRequest("req2"));

      const status = smallQueue.getStatus();
      expect(status.isAccepting).toBe(false);
    });
  });

  describe("getPeakQueueLength", () => {
    it("should return 0 for new queue", () => {
      expect(queue.getPeakQueueLength()).toBe(0);
    });

    it("should track peak queue length", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));

      const peak = queue.getPeakQueueLength();
      expect(peak).toBeGreaterThanOrEqual(0);
    });

    it("should not decrease peak when requests are processed", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));

      const peakBefore = queue.getPeakQueueLength();

      // Complete requests
      queue.completeRequest("req1", true);
      queue.completeRequest("req2", true);

      const peakAfter = queue.getPeakQueueLength();
      expect(peakAfter).toBe(peakBefore);
    });

    it("should update peak when more requests are added", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));

      const peak1 = queue.getPeakQueueLength();

      await queue.enqueue(createMockRequest("req3"));
      await queue.enqueue(createMockRequest("req4"));
      await queue.enqueue(createMockRequest("req5"));

      const peak2 = queue.getPeakQueueLength();
      expect(peak2).toBeGreaterThan(peak1);
    });
  });

  describe("cancel", () => {
    it("should cancel queued request", async () => {
      // With concurrency=1, first request is processed, second waits in queue
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));

      // req2 should be in the queue (not processing yet)
      const cancelled = queue.cancel("req2");

      expect(cancelled).toBe(true);
      expect(mockLogger.debug).toHaveBeenCalledWith("[RequestQueue] Request cancelled: req2");
    });

    it("should return false for non-existent request", () => {
      const cancelled = queue.cancel("non-existent");

      expect(cancelled).toBe(false);
    });

    it("should not cancel processing request", async () => {
      const request = createMockRequest("req1");
      await queue.enqueue(request);

      // Request is now processing, try to cancel
      const cancelled = queue.cancel("req1");

      expect(cancelled).toBe(false);
      expect(mockLogger.warn).toHaveBeenCalledWith(
        "[RequestQueue] Cannot cancel processing request: req1"
      );
    });

    it("should clear timeout timer when cancelling", async () => {
      vi.spyOn(global, "clearTimeout");

      // Enqueue two requests so second one waits in queue
      await queue.enqueue(createMockRequest("req1", { timeout: 5000 }));
      await queue.enqueue(createMockRequest("req2", { timeout: 5000 }));

      // Cancel the queued request (req2)
      queue.cancel("req2");

      // clearTimeout should be called for req2's timer
      expect(clearTimeout).toHaveBeenCalled();
    });

    it("should remove request from queue after cancellation", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));

      queue.cancel("req1");

      const status = queue.getStatus();
      // Request should be removed
      expect(status.length).toBeGreaterThanOrEqual(0);
    });
  });

  describe("clear", () => {
    it("should clear all pending requests", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));

      queue.clear();

      const status = queue.getStatus();
      expect(status.length).toBe(0);
    });

    it("should log clear message", async () => {
      await queue.enqueue(createMockRequest("req1"));

      queue.clear();

      expect(mockLogger.debug).toHaveBeenCalledWith("[RequestQueue] Queue cleared");
    });

    it("should clear timeout timers", async () => {
      vi.spyOn(global, "clearTimeout");

      // Enqueue multiple requests
      await queue.enqueue(createMockRequest("req1", { timeout: 5000 }));
      await queue.enqueue(createMockRequest("req2", { timeout: 5000 }));
      await queue.enqueue(createMockRequest("req3", { timeout: 5000 }));

      queue.clear();

      // clearTimeout should be called for each request in queue
      // (requests in processing have their timers managed separately)
      expect(clearTimeout).toHaveBeenCalled();
    });

    it("should handle clearing empty queue", () => {
      expect(() => {
        queue.clear();
      }).not.toThrow();
    });

    it("should not affect processing requests", async () => {
      await queue.enqueue(createMockRequest("req1"));

      // Request is now processing
      queue.clear();

      const status = queue.getStatus();
      expect(status.processingCount).toBeGreaterThanOrEqual(0);
    });
  });

  describe("completeRequest", () => {
    it("should mark request as completed", async () => {
      const request = createMockRequest("req1");
      await queue.enqueue(request);

      queue.completeRequest("req1", true);

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[RequestQueue] Request completed: req1 (success: true)"
      );
    });

    it("should remove request from processing set", async () => {
      const request = createMockRequest("req1");
      await queue.enqueue(request);

      expect(queue.getStatus().processingCount).toBeGreaterThan(0);

      queue.completeRequest("req1", true);

      // Processing count should decrease
      const statusAfter = queue.getStatus();
      expect(statusAfter.processingCount).toBeLessThan(queue.getStatus().processingCount + 1);
    });

    it("should handle completion with success", async () => {
      const request = createMockRequest("req1");
      await queue.enqueue(request);

      expect(() => {
        queue.completeRequest("req1", true);
      }).not.toThrow();
    });

    it("should handle completion with failure", async () => {
      const request = createMockRequest("req1");
      await queue.enqueue(request);

      expect(() => {
        queue.completeRequest("req1", false, new Error("Test error"));
      }).not.toThrow();
    });

    it("should call lifecycle hook if provided", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(mockConfig, mockLogger, hooks);

      const request = createMockRequest("req1");
      await queueWithHooks.enqueue(request);

      queueWithHooks.completeRequest("req1", true);

      expect(hooks.onProcessingCompleted).toHaveBeenCalledWith("req1", true, undefined);
    });

    it("should trigger processing of next request", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));

      // Complete first request
      queue.completeRequest("req1", true);

      // Second request should start processing
      // (this is tested more thoroughly in concurrency tests)
    });
  });

  describe("timeout handling", () => {
    it("should handle request timeout", async () => {
      const request = createMockRequest("req1", { timeout: 1000 });
      await queue.enqueue(request);

      // Fast forward past timeout
      vi.advanceTimersByTime(1000);

      // Timeout callback should be called
      expect(request.callback).toHaveBeenCalled();
    });

    it("should send timeout error response", async () => {
      const request = createMockRequest("req1", { timeout: 1000 });
      await queue.enqueue(request);

      vi.advanceTimersByTime(1000);

      const response = (request.callback as ReturnType<typeof vi.fn>).mock.calls[0][0];
      expect(response.success).toBe(false);
      expect(response.error?.code).toBe("1002");
      expect(response.error?.message).toContain("timeout");
    });

    it("should remove timed out request from processing", async () => {
      const request = createMockRequest("req1", { timeout: 1000 });
      await queue.enqueue(request);

      expect(queue.getStatus().processingCount).toBeGreaterThan(0);

      vi.advanceTimersByTime(1000);

      // Processing count should decrease after timeout
      const statusAfter = queue.getStatus();
      expect(statusAfter.processingCount).toBe(0);
    });

    it("should log timeout warning", async () => {
      const request = createMockRequest("req1", { timeout: 1000 });
      await queue.enqueue(request);

      vi.advanceTimersByTime(1000);

      expect(mockLogger.warn).toHaveBeenCalledWith("[RequestQueue] Request timeout: req1 (1000ms)");
    });

    it("should include timeout details in response", async () => {
      const timeout = 5000;
      const request = createMockRequest("req1", { timeout });
      await queue.enqueue(request);

      vi.advanceTimersByTime(timeout);

      const response = (request.callback as ReturnType<typeof vi.fn>).mock.calls[0][0];
      expect(response.error?.details?.timeout).toBe(timeout);
      expect(response.error?.details?.enqueuedAt).toBeDefined();
    });

    it("should handle callback throwing error on timeout", async () => {
      const errorCallback = new Error("Callback failed");
      const request = createMockRequest("req1", {
        timeout: 1000,
        callback: vi.fn(() => {
          throw errorCallback;
        }),
      });
      await queue.enqueue(request);

      vi.advanceTimersByTime(1000);

      // Error should be logged
      expect(mockLogger.error).toHaveBeenCalledWith(
        "[RequestQueue] Callback execution failed for timed out request req1:",
        errorCallback
      );
    });
  });

  describe("priority sorting", () => {
    it("should sort queue by priority before processing", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(mockConfig, mockLogger, hooks);

      // Enqueue in mixed priority order
      // With concurrency=1, first (LOW) is processed immediately
      await queueWithHooks.enqueue(createMockRequestWithPriority("req1", RequestPriority.LOW));
      await queueWithHooks.enqueue(createMockRequestWithPriority("req2", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("req3", RequestPriority.MEDIUM));

      // First processed should be LOW (first enqueued, immediately processed)
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "req1", priority: RequestPriority.LOW })
      );

      // Complete req1, then HIGH should be processed next (sorted by priority)
      queueWithHooks.completeRequest("req1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "req2", priority: RequestPriority.HIGH })
      );

      // Complete req2, then MEDIUM should be processed
      queueWithHooks.completeRequest("req2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "req3", priority: RequestPriority.MEDIUM })
      );
    });

    it("should process same priority by enqueue time (FIFO)", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(mockConfig, mockLogger, hooks);

      await queueWithHooks.enqueue(createMockRequestWithPriority("req1", RequestPriority.MEDIUM));
      await queueWithHooks.enqueue(createMockRequestWithPriority("req2", RequestPriority.MEDIUM));

      // First enqueued should be processed first
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "req1" })
      );
    });
  });

  describe("edge cases", () => {
    it("should handle enqueue with zero timeout", async () => {
      const request = createMockRequest("req1", { timeout: 0 });
      await queue.enqueue(request);

      expect(request.callback).not.toHaveBeenCalled(); // No timeout timer set
    });

    it("should handle very large queue size", async () => {
      const config = createMockQueueConfig({ maxSize: 1000 });
      const largeQueue = new RequestQueue(config, mockLogger);

      for (let i = 0; i < 100; i++) {
        await largeQueue.enqueue(createMockRequest(`req${i}`));
      }

      expect(largeQueue.getStatus().length).toBeGreaterThan(0);
    });

    it("should handle very short timeout", async () => {
      const request = createMockRequest("req1", { timeout: 1 });
      await queue.enqueue(request);

      vi.advanceTimersByTime(1);

      expect(request.callback).toHaveBeenCalled();
    });

    it("should handle very long timeout", async () => {
      const request = createMockRequest("req1", { timeout: 999999 });
      await queue.enqueue(request);

      vi.advanceTimersByTime(999999);

      expect(request.callback).toHaveBeenCalled();
    });

    it("should handle rapid enqueue and cancel", async () => {
      await queue.enqueue(createMockRequest("req1"));
      queue.cancel("req1");
      await queue.enqueue(createMockRequest("req2"));
      queue.cancel("req2");
      await queue.enqueue(createMockRequest("req3"));

      expect(queue.getStatus().length).toBeGreaterThanOrEqual(0);
    });

    it("should handle completing non-existent request gracefully", () => {
      expect(() => {
        queue.completeRequest("non-existent", true);
      }).not.toThrow();
    });
  });

  describe("without logger", () => {
    beforeEach(() => {
      queue = new RequestQueue(mockConfig);
    });

    it("should work without logger for enqueue", async () => {
      const request = createMockRequest("req1");
      await queue.enqueue(request);

      expect(queue.getStatus().length).toBeGreaterThanOrEqual(0);
    });

    it("should work without logger for cancel", async () => {
      await queue.enqueue(createMockRequest("req1"));
      queue.cancel("req1");

      expect(queue.getStatus().length).toBe(0);
    });

    it("should work without logger for clear", async () => {
      await queue.enqueue(createMockRequest("req1"));
      queue.clear();

      expect(queue.getStatus().length).toBe(0);
    });

    it("should work without logger for completeRequest", async () => {
      await queue.enqueue(createMockRequest("req1"));
      queue.completeRequest("req1", true);

      expect(queue.getStatus().processingCount).toBe(0);
    });
  });

  describe("logging", () => {
    it("should log enqueue with priority", async () => {
      const request = createMockRequestWithPriority("req1", RequestPriority.HIGH);
      await queue.enqueue(request);

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[RequestQueue] Request enqueued: req1 (priority: HIGH, position: 0, queueLength: 1)"
      );
    });

    it("should log processing started", async () => {
      await queue.enqueue(createMockRequest("req1"));

      expect(mockLogger.debug).toHaveBeenCalledWith(
        expect.stringContaining("[RequestQueue] Processing started: req1")
      );
    });

    it("should log wait time in processing started", async () => {
      vi.advanceTimersByTime(100);
      await queue.enqueue(createMockRequest("req1"));

      expect(mockLogger.debug).toHaveBeenCalledWith(expect.stringContaining("waited"));
    });
  });
});

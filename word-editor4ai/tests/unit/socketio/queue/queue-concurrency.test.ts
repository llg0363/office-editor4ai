/**
 * Queue Concurrency unit tests
 *
 * 测试队列的并发控制功能。
 */

import { describe, it, expect, beforeEach, vi } from "vitest";
import { RequestQueue } from "@/socketio/queue/request-queue";
import { RequestPriority } from "@/socketio/queue/types";
import {
  createMockLogger,
  createMockQueueConfig,
  createMockRequest,
  createMultipleMockRequests,
  createMockLifecycleHooks,
} from "./queue-mocks";

describe("RequestQueue - Concurrency", () => {
  let queue: RequestQueue;
  let mockLogger: any;

  beforeEach(() => {
    vi.useFakeTimers();
    mockLogger = createMockLogger();
  });

  describe("concurrency = 1 (serialized)", () => {
    beforeEach(() => {
      const config = createMockQueueConfig({ concurrency: 1 });
      queue = new RequestQueue(config, mockLogger);
    });

    it("should process requests one at a time", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));

      // Only one request should be processing at a time
      expect(queue.getStatus().processingCount).toBe(1);

      // Complete first request
      queue.completeRequest("req1", true);
      expect(queue.getStatus().processingCount).toBe(1);

      // Complete second request
      queue.completeRequest("req2", true);
      expect(queue.getStatus().processingCount).toBe(1);
    });

    it("should maintain FIFO order with concurrency=1", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequest("req1"));
      await queueWithHooks.enqueue(createMockRequest("req2"));
      await queueWithHooks.enqueue(createMockRequest("req3"));

      // Requests should be processed in order
      expect(hooks.onProcessingStarted).toHaveBeenCalledTimes(1);
      expect(hooks.onProcessingStarted).toHaveBeenCalledWith(
        expect.objectContaining({ id: "req1" })
      );

      queueWithHooks.completeRequest("req1", true);
      expect(hooks.onProcessingStarted).toHaveBeenCalledWith(
        expect.objectContaining({ id: "req2" })
      );

      queueWithHooks.completeRequest("req2", true);
      expect(hooks.onProcessingStarted).toHaveBeenCalledWith(
        expect.objectContaining({ id: "req3" })
      );
    });

    it("should not start next request until current completes", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));

      // req1 should be processing, req2 should be queued
      expect(queue.getStatus().processingCount).toBe(1);

      // Before completing req1, req2 should not start
      expect(queue.getStatus().processingCount).toBe(1);

      // Complete req1
      queue.completeRequest("req1", true);

      // Now req2 should start processing
      expect(queue.getStatus().processingCount).toBe(1);
    });

    it("should handle burst of requests with concurrency=1", async () => {
      const requests = createMultipleMockRequests(10);

      for (const request of requests) {
        await queue.enqueue(request);
      }

      // Only one should be processing
      expect(queue.getStatus().processingCount).toBe(1);

      // Complete all one by one
      for (let i = 0; i < 9; i++) {
        queue.completeRequest(`req${i}`, true);
        // Should still be 1 while there are more requests
        expect(queue.getStatus().processingCount).toBe(1);
      }

      // Complete last request, no more to process
      queue.completeRequest(`req9`, true);
      expect(queue.getStatus().processingCount).toBe(0);
    });
  });

  describe("concurrency > 1 (parallel)", () => {
    beforeEach(() => {
      const config = createMockQueueConfig({ concurrency: 3 });
      queue = new RequestQueue(config, mockLogger);
    });

    it("should process multiple requests in parallel", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));

      // All 3 should be processing
      expect(queue.getStatus().processingCount).toBe(3);
    });

    it("should not exceed concurrency limit", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));
      await queue.enqueue(createMockRequest("req4"));
      await queue.enqueue(createMockRequest("req5"));

      // Only 3 should be processing (concurrency limit)
      expect(queue.getStatus().processingCount).toBe(3);

      // 2 should be queued
      expect(queue.getStatus().length).toBeGreaterThanOrEqual(2);
    });

    it("should start queued request when slot becomes available", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));
      await queue.enqueue(createMockRequest("req4"));

      // 3 processing, 1 queued
      expect(queue.getStatus().processingCount).toBe(3);

      // Complete one request
      queue.completeRequest("req1", true);

      // req4 should start processing
      expect(queue.getStatus().processingCount).toBe(3);
    });

    it("should handle completion in any order", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));

      // Complete in different order
      queue.completeRequest("req2", true);
      expect(queue.getStatus().processingCount).toBe(2);

      queue.completeRequest("req1", true);
      expect(queue.getStatus().processingCount).toBe(1);

      queue.completeRequest("req3", true);
      expect(queue.getStatus().processingCount).toBe(0);
    });

    it("should handle rapid completion and enqueue", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));
      await queue.enqueue(createMockRequest("req3"));

      // Complete req1
      queue.completeRequest("req1", true);

      // Add req4
      await queue.enqueue(createMockRequest("req4"));

      // Complete req2
      queue.completeRequest("req2", true);

      // Add req5
      await queue.enqueue(createMockRequest("req5"));

      // Should still be at concurrency limit
      expect(queue.getStatus().processingCount).toBe(3);
    });
  });

  describe("concurrency = 0 (disabled)", () => {
    beforeEach(() => {
      const config = createMockQueueConfig({ concurrency: 0 });
      queue = new RequestQueue(config, mockLogger);
    });

    it("should not process any requests", async () => {
      await queue.enqueue(createMockRequest("req1"));
      await queue.enqueue(createMockRequest("req2"));

      // No requests should be processing
      expect(queue.getStatus().processingCount).toBe(0);

      // All should be queued
      expect(queue.getStatus().length).toBe(2);
    });

    it("should keep all requests queued", async () => {
      for (let i = 0; i < 5; i++) {
        await queue.enqueue(createMockRequest(`req${i}`));
      }

      expect(queue.getStatus().processingCount).toBe(0);
      expect(queue.getStatus().length).toBe(5);
    });
  });

  describe("high concurrency", () => {
    beforeEach(() => {
      // maxSize must be >= concurrency + queued items
      const config = createMockQueueConfig({ concurrency: 10, maxSize: 20 });
      queue = new RequestQueue(config, mockLogger);
    });

    it("should handle high concurrency", async () => {
      const requests = createMultipleMockRequests(15);

      for (const request of requests) {
        await queue.enqueue(request);
      }

      // Should process up to concurrency limit
      expect(queue.getStatus().processingCount).toBe(10);

      // Rest should be queued
      expect(queue.getStatus().length).toBe(5);
    });

    it("should scale down as requests complete", async () => {
      const requests = createMultipleMockRequests(15);

      for (const request of requests) {
        await queue.enqueue(request);
      }

      // Complete all 15
      for (let i = 0; i < 15; i++) {
        queue.completeRequest(`req${i}`, true);
      }

      expect(queue.getStatus().processingCount).toBe(0);
      expect(queue.getStatus().length).toBe(0);
    });
  });

  describe("concurrent requests with different priorities", () => {
    let config: any;

    beforeEach(() => {
      config = createMockQueueConfig({ concurrency: 2 });
      queue = new RequestQueue(config, mockLogger);
    });

    it("should prioritize higher priority requests", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(config, mockLogger, hooks);

      // Enqueue LOW, then HIGH
      await queueWithHooks.enqueue(createMockRequest("req1", { priority: RequestPriority.LOW }));
      await queueWithHooks.enqueue(createMockRequest("req2", { priority: RequestPriority.HIGH }));

      // First processed is LOW (enqueued first, immediately processed)
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "req1", priority: RequestPriority.LOW })
      );

      // Complete req1, next should be HIGH
      queueWithHooks.completeRequest("req1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "req2", priority: RequestPriority.HIGH })
      );
    });

    it("should maintain concurrency with priority ordering", async () => {
      await queue.enqueue(createMockRequest("req1", { priority: RequestPriority.HIGH }));
      await queue.enqueue(createMockRequest("req2", { priority: RequestPriority.LOW }));
      await queue.enqueue(createMockRequest("req3", { priority: RequestPriority.HIGH }));
      await queue.enqueue(createMockRequest("req4", { priority: RequestPriority.LOW }));

      // Should process 2 HIGH priority requests
      expect(queue.getStatus().processingCount).toBe(2);

      // LOW priority requests should be queued
      expect(queue.getStatus().length).toBeGreaterThanOrEqual(2);
    });
  });

  describe("timeout with concurrency", () => {
    beforeEach(() => {
      const config = createMockQueueConfig({ concurrency: 3 });
      queue = new RequestQueue(config, mockLogger);
    });

    it("should handle timeout in concurrent processing", async () => {
      await queue.enqueue(createMockRequest("req1", { timeout: 1000 }));
      await queue.enqueue(createMockRequest("req2", { timeout: 1000 }));
      await queue.enqueue(createMockRequest("req3", { timeout: 1000 }));

      vi.advanceTimersByTime(1000);

      // All should timeout and be removed from processing
      expect(queue.getStatus().processingCount).toBe(0);
    });

    it("should continue processing after timeout", async () => {
      await queue.enqueue(createMockRequest("req1", { timeout: 1000 }));
      await queue.enqueue(createMockRequest("req2", { timeout: 1000 }));
      await queue.enqueue(createMockRequest("req3", { timeout: 1000 }));
      await queue.enqueue(createMockRequest("req4", { timeout: 5000 }));

      // First 3 timeout
      vi.advanceTimersByTime(1000);

      // req4 should still be processed
      expect(queue.getStatus().processingCount).toBe(1);
    });

    it("should not exceed concurrency after timeout", async () => {
      await queue.enqueue(createMockRequest("req1", { timeout: 1000 }));
      await queue.enqueue(createMockRequest("req2", { timeout: 1000 }));
      await queue.enqueue(createMockRequest("req3", { timeout: 1000 }));
      await queue.enqueue(createMockRequest("req4"));
      await queue.enqueue(createMockRequest("req5"));

      // 3 processing, 2 queued
      expect(queue.getStatus().processingCount).toBe(3);

      // First 2 timeout, req3 completes
      vi.advanceTimersByTime(1000);
      queue.completeRequest("req3", true);

      // req4 and req5 are now processing (2 slots available after req1, req2 timeout and req3 completion)
      expect(queue.getStatus().processingCount).toBe(2);
    });
  });

  describe("stress scenarios", () => {
    it("should handle rapid enqueue and completion", async () => {
      const config = createMockQueueConfig({ concurrency: 5, maxSize: 50 });
      const stressQueue = new RequestQueue(config, mockLogger);

      // Enqueue 20 requests rapidly
      for (let i = 0; i < 20; i++) {
        await stressQueue.enqueue(createMockRequest(`req${i}`));
      }

      // Should not exceed concurrency
      expect(stressQueue.getStatus().processingCount).toBe(5);

      // Complete all
      for (let i = 0; i < 20; i++) {
        stressQueue.completeRequest(`req${i}`, true);
      }

      expect(stressQueue.getStatus().processingCount).toBe(0);
    });

    it("should handle enqueue while at capacity", async () => {
      const config = createMockQueueConfig({ concurrency: 2, maxSize: 10 });
      const capacityQueue = new RequestQueue(config, mockLogger);

      // Fill concurrency
      await capacityQueue.enqueue(createMockRequest("req1"));
      await capacityQueue.enqueue(createMockRequest("req2"));

      // Fill queue
      await capacityQueue.enqueue(createMockRequest("req3"));
      await capacityQueue.enqueue(createMockRequest("req4"));
      await capacityQueue.enqueue(createMockRequest("req5"));

      expect(capacityQueue.getStatus().processingCount).toBe(2);
      expect(capacityQueue.getStatus().length).toBeGreaterThanOrEqual(3);

      // Complete one, should start next
      capacityQueue.completeRequest("req1", true);
      expect(capacityQueue.getStatus().processingCount).toBe(2);
    });

    it("should maintain concurrency with many queued requests", async () => {
      const config = createMockQueueConfig({ concurrency: 3, maxSize: 100 });
      const manyQueue = new RequestQueue(config, mockLogger);

      // Add 50 requests
      for (let i = 0; i < 50; i++) {
        await manyQueue.enqueue(createMockRequest(`req${i}`));
      }

      // Only 3 should be processing
      expect(manyQueue.getStatus().processingCount).toBe(3);

      // Complete all 50
      for (let i = 0; i < 50; i++) {
        manyQueue.completeRequest(`req${i}`, true);
      }

      expect(manyQueue.getStatus().processingCount).toBe(0);
    });
  });

  describe("edge cases", () => {
    it("should handle concurrency=1 with single request", async () => {
      const config = createMockQueueConfig({ concurrency: 1 });
      const singleQueue = new RequestQueue(config, mockLogger);

      await singleQueue.enqueue(createMockRequest("req1"));

      expect(singleQueue.getStatus().processingCount).toBe(1);
    });

    it("should handle concurrency larger than queue size", async () => {
      const config = createMockQueueConfig({ concurrency: 100, maxSize: 5 });
      const largeConcurrencyQueue = new RequestQueue(config, mockLogger);

      await largeConcurrencyQueue.enqueue(createMockRequest("req1"));
      await largeConcurrencyQueue.enqueue(createMockRequest("req2"));
      await largeConcurrencyQueue.enqueue(createMockRequest("req3"));

      // All should be processing (less than concurrency limit)
      expect(largeConcurrencyQueue.getStatus().processingCount).toBe(3);
    });

    it("should handle changing concurrency during operation", async () => {
      // Note: Concurrency cannot be changed after initialization
      // This test verifies that the queue respects the initial concurrency setting
      const config = createMockQueueConfig({ concurrency: 2 });
      const fixedQueue = new RequestQueue(config, mockLogger);

      await fixedQueue.enqueue(createMockRequest("req1"));
      await fixedQueue.enqueue(createMockRequest("req2"));
      await fixedQueue.enqueue(createMockRequest("req3"));

      expect(fixedQueue.getStatus().processingCount).toBe(2);
    });
  });
});

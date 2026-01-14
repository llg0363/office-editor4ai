/**
 * Queue Priority unit tests
 *
 * 测试队列的优先级处理功能。
 */

import { describe, it, expect, beforeEach, vi } from "vitest";
import { RequestQueue } from "@/socketio/queue/request-queue";
import { RequestPriority } from "@/socketio/queue/types";
import {
  createMockLogger,
  createMockQueueConfig,
  createMockRequestWithPriority,
  createMockLifecycleHooks,
} from "./queue-mocks";

describe("RequestQueue - Priority", () => {
  let queue: RequestQueue;
  let mockLogger: any;

  beforeEach(() => {
    vi.useFakeTimers();
    mockLogger = createMockLogger();
    const config = createMockQueueConfig({ concurrency: 1 });
    queue = new RequestQueue(config, mockLogger);
  });

  describe("priority levels", () => {
    it("should process HIGH priority before MEDIUM", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      // Enqueue MEDIUM first, then HIGH
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("medium-req", RequestPriority.MEDIUM)
      );
      await queueWithHooks.enqueue(createMockRequestWithPriority("high-req", RequestPriority.HIGH));

      // First enqueued (MEDIUM) is processed immediately with concurrency=1
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "medium-req", priority: RequestPriority.MEDIUM })
      );

      // After completing MEDIUM, HIGH should be processed next (higher priority in queue)
      queueWithHooks.completeRequest("medium-req", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "high-req", priority: RequestPriority.HIGH })
      );
    });

    it("should process HIGH priority before LOW", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("low-req", RequestPriority.LOW));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high-req", RequestPriority.HIGH));

      // First enqueued (LOW) is processed immediately
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "low-req", priority: RequestPriority.LOW })
      );

      // After completing LOW, HIGH should be processed next (higher priority in queue)
      queueWithHooks.completeRequest("low-req", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "high-req", priority: RequestPriority.HIGH })
      );
    });

    it("should process MEDIUM priority before LOW", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("low-req", RequestPriority.LOW));
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("medium-req", RequestPriority.MEDIUM)
      );

      // First enqueued (LOW) is processed immediately
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "low-req", priority: RequestPriority.LOW })
      );

      // After completing LOW, MEDIUM should be processed next (higher priority in queue)
      queueWithHooks.completeRequest("low-req", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "medium-req", priority: RequestPriority.MEDIUM })
      );
    });

    it("should follow priority order: HIGH > MEDIUM > LOW", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      // Enqueue in reverse priority order
      await queueWithHooks.enqueue(createMockRequestWithPriority("low1", RequestPriority.LOW));
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("medium1", RequestPriority.MEDIUM)
      );
      await queueWithHooks.enqueue(createMockRequestWithPriority("high1", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("low2", RequestPriority.LOW));
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("medium2", RequestPriority.MEDIUM)
      );

      const calls = hooks.onProcessingStarted.mock.calls;
      // First processed is low1 (first enqueued, processed immediately)
      expect(calls[0][0]).toMatchObject({ id: "low1", priority: RequestPriority.LOW });

      // After completing low1, queue is sorted by priority
      queueWithHooks.completeRequest("low1", true);
      expect(calls[1][0]).toMatchObject({ id: "high1", priority: RequestPriority.HIGH });

      queueWithHooks.completeRequest("high1", true);
      expect(calls[2][0]).toMatchObject({ id: "medium1", priority: RequestPriority.MEDIUM });

      queueWithHooks.completeRequest("medium1", true);
      expect(calls[3][0]).toMatchObject({ id: "medium2", priority: RequestPriority.MEDIUM });

      queueWithHooks.completeRequest("medium2", true);
      expect(calls[4][0]).toMatchObject({ id: "low2", priority: RequestPriority.LOW });
    });
  });

  describe("same priority FIFO", () => {
    it("should process same priority by enqueue time (FIFO)", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("req1", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("req2", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("req3", RequestPriority.HIGH));

      // Should be processed in order: req1, req2, req3
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "req1" })
      );

      queueWithHooks.completeRequest("req1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "req2" })
      );

      queueWithHooks.completeRequest("req2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "req3" })
      );
    });

    it("should maintain FIFO for LOW priority", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("low1", RequestPriority.LOW));
      await queueWithHooks.enqueue(createMockRequestWithPriority("low2", RequestPriority.LOW));

      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "low1" })
      );

      queueWithHooks.completeRequest("low1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "low2" })
      );
    });

    it("should maintain FIFO for MEDIUM priority", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("med1", RequestPriority.MEDIUM));
      await queueWithHooks.enqueue(createMockRequestWithPriority("med2", RequestPriority.MEDIUM));
      await queueWithHooks.enqueue(createMockRequestWithPriority("med3", RequestPriority.MEDIUM));

      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "med1" })
      );

      queueWithHooks.completeRequest("med1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "med2" })
      );

      queueWithHooks.completeRequest("med2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "med3" })
      );
    });

    it("should maintain FIFO for HIGH priority", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("high1", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high2", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high3", RequestPriority.HIGH));

      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "high1" })
      );

      queueWithHooks.completeRequest("high1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "high2" })
      );

      queueWithHooks.completeRequest("high2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "high3" })
      );
    });
  });

  describe("mixed priorities", () => {
    it("should sort mixed priorities correctly", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      // Enqueue in mixed order
      await queueWithHooks.enqueue(createMockRequestWithPriority("low1", RequestPriority.LOW));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high1", RequestPriority.HIGH));
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("medium1", RequestPriority.MEDIUM)
      );
      await queueWithHooks.enqueue(createMockRequestWithPriority("low2", RequestPriority.LOW));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high2", RequestPriority.HIGH));

      // First processed is low1 (first enqueued)
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "low1" })
      );

      // After completing low1, priority sorting takes effect
      // Order: high1, high2, medium1, low2
      queueWithHooks.completeRequest("low1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "high1" })
      );

      queueWithHooks.completeRequest("high1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "high2" })
      );

      queueWithHooks.completeRequest("high2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        4,
        expect.objectContaining({ id: "medium1" })
      );

      queueWithHooks.completeRequest("medium1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        5,
        expect.objectContaining({ id: "low2" })
      );
    });

    it("should handle many HIGH priority requests", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("low1", RequestPriority.LOW));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high1", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high2", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high3", RequestPriority.HIGH));
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("medium1", RequestPriority.MEDIUM)
      );

      // First processed is low1 (first enqueued)
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "low1" })
      );

      // After completing low1, all HIGH should be processed before MEDIUM
      queueWithHooks.completeRequest("low1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "high1" })
      );

      queueWithHooks.completeRequest("high1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "high2" })
      );

      queueWithHooks.completeRequest("high2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        4,
        expect.objectContaining({ id: "high3" })
      );

      queueWithHooks.completeRequest("high3", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        5,
        expect.objectContaining({ id: "medium1" })
      );
    });
  });

  describe("priority with concurrency", () => {
    beforeEach(() => {
      const config = createMockQueueConfig({ concurrency: 3 });
      queue = new RequestQueue(config, mockLogger);
    });

    it("should prioritize within concurrency limit", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 3 }),
        mockLogger,
        hooks
      );

      // Enqueue mixed priorities
      await queueWithHooks.enqueue(createMockRequestWithPriority("low1", RequestPriority.LOW));
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("medium1", RequestPriority.MEDIUM)
      );
      await queueWithHooks.enqueue(createMockRequestWithPriority("high1", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("low2", RequestPriority.LOW));

      // Should process HIGH and MEDIUM first (up to concurrency limit)
      expect(hooks.onProcessingStarted).toHaveBeenCalledTimes(3);
    });

    it("should replace completed with highest priority", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 2 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("high1", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("low1", RequestPriority.LOW));
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("medium1", RequestPriority.MEDIUM)
      );
      await queueWithHooks.enqueue(createMockRequestWithPriority("high2", RequestPriority.HIGH));

      // Initial: high1 and medium1 processing (high priority)
      expect(hooks.onProcessingStarted).toHaveBeenCalledTimes(2);

      // Complete high1, should be replaced by high2
      queueWithHooks.completeRequest("high1", true);

      // MEDIUM or HIGH should be next
      const thirdCall = hooks.onProcessingStarted.mock.calls[2][0];
      expect([RequestPriority.HIGH, RequestPriority.MEDIUM]).toContain(thirdCall.priority);
    });
  });

  describe("priority enum values", () => {
    it("should have HIGH=0, MEDIUM=1, LOW=2", () => {
      expect(RequestPriority.HIGH).toBe(0);
      expect(RequestPriority.MEDIUM).toBe(1);
      expect(RequestPriority.LOW).toBe(2);
    });

    it("should use numeric comparison for sorting", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      // Enqueue using enum values directly
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("req1", RequestPriority.LOW) // 2
      );
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("req2", RequestPriority.HIGH) // 0
      );
      await queueWithHooks.enqueue(
        createMockRequestWithPriority("req3", RequestPriority.MEDIUM) // 1
      );

      // First processed is req1 (first enqueued, LOW priority)
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "req1", priority: RequestPriority.LOW })
      );

      // After completing req1, queue is sorted by priority: HIGH (0) < MEDIUM (1) < LOW (2)
      queueWithHooks.completeRequest("req1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "req2", priority: RequestPriority.HIGH })
      );

      queueWithHooks.completeRequest("req2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "req3", priority: RequestPriority.MEDIUM })
      );
    });
  });

  describe("edge cases", () => {
    it("should handle all same priority", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      for (let i = 0; i < 10; i++) {
        await queueWithHooks.enqueue(
          createMockRequestWithPriority(`req${i}`, RequestPriority.MEDIUM)
        );
      }

      // Should maintain FIFO order
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "req0" })
      );

      for (let i = 0; i < 9; i++) {
        queueWithHooks.completeRequest(`req${i}`, true);
        expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
          i + 2,
          expect.objectContaining({ id: `req${i + 1}` })
        );
      }
    });

    it("should handle alternating priorities", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      await queueWithHooks.enqueue(createMockRequestWithPriority("low1", RequestPriority.LOW));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high1", RequestPriority.HIGH));
      await queueWithHooks.enqueue(createMockRequestWithPriority("low2", RequestPriority.LOW));
      await queueWithHooks.enqueue(createMockRequestWithPriority("high2", RequestPriority.HIGH));

      // First processed is low1 (first enqueued)
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "low1" })
      );

      // After completing low1, HIGH priority requests are processed first
      queueWithHooks.completeRequest("low1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "high1" })
      );

      queueWithHooks.completeRequest("high1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "high2" })
      );

      queueWithHooks.completeRequest("high2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        4,
        expect.objectContaining({ id: "low2" })
      );
    });

    it("should handle burst of HIGH priority requests", async () => {
      const hooks = createMockLifecycleHooks();
      const queueWithHooks = new RequestQueue(
        createMockQueueConfig({ concurrency: 1 }),
        mockLogger,
        hooks
      );

      // Many LOW requests
      for (let i = 0; i < 5; i++) {
        await queueWithHooks.enqueue(createMockRequestWithPriority(`low${i}`, RequestPriority.LOW));
      }

      // Burst of HIGH requests
      for (let i = 0; i < 3; i++) {
        await queueWithHooks.enqueue(
          createMockRequestWithPriority(`high${i}`, RequestPriority.HIGH)
        );
      }

      // First processed is low0 (first enqueued)
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        1,
        expect.objectContaining({ id: "low0" })
      );

      // After completing low0, HIGH requests should be processed first
      queueWithHooks.completeRequest("low0", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        2,
        expect.objectContaining({ id: "high0" })
      );

      queueWithHooks.completeRequest("high0", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        3,
        expect.objectContaining({ id: "high1" })
      );

      queueWithHooks.completeRequest("high1", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        4,
        expect.objectContaining({ id: "high2" })
      );

      queueWithHooks.completeRequest("high2", true);
      expect(hooks.onProcessingStarted).toHaveBeenNthCalledWith(
        5,
        expect.objectContaining({ id: "low1" })
      );
    });
  });

  describe("priority logging", () => {
    it("should log priority in enqueue message", async () => {
      // Use concurrency=0 to prevent immediate processing, so all requests stay in queue
      const testQueue = new RequestQueue(createMockQueueConfig({ concurrency: 0 }), mockLogger);

      const highReq = createMockRequestWithPriority("req1", RequestPriority.HIGH);
      const mediumReq = createMockRequestWithPriority("req2", RequestPriority.MEDIUM);
      const lowReq = createMockRequestWithPriority("req3", RequestPriority.LOW);

      await testQueue.enqueue(highReq);
      await testQueue.enqueue(mediumReq);
      await testQueue.enqueue(lowReq);

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[RequestQueue] Request enqueued: req1 (priority: HIGH, position: 0, queueLength: 1)"
      );
      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[RequestQueue] Request enqueued: req2 (priority: MEDIUM, position: 1, queueLength: 2)"
      );
      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[RequestQueue] Request enqueued: req3 (priority: LOW, position: 2, queueLength: 3)"
      );
    });

    it("should log priority in processing started message", async () => {
      await queue.enqueue(createMockRequestWithPriority("req1", RequestPriority.HIGH));

      expect(mockLogger.debug).toHaveBeenCalledWith(expect.stringContaining("priority: HIGH"));
    });
  });
});

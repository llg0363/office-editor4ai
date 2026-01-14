/**
 * TimeoutManager unit tests
 *
 * 测试超时管理器的核心功能。
 */

import { describe, it, expect, vi, beforeEach, afterEach, Mock } from "vitest";
import { TimeoutManager } from "@/socketio/timeout/timeout-manager";
import type { BaseResponse } from "@/socketio/types/protocol";

describe("TimeoutManager", () => {
  let manager: TimeoutManager;
  let mockLogger: any;

  beforeEach(() => {
    vi.useFakeTimers();
    mockLogger = {
      debug: vi.fn(),
      info: vi.fn(),
      warn: vi.fn(),
      error: vi.fn(),
    };
    manager = new TimeoutManager(mockLogger);
  });

  afterEach(() => {
    vi.useRealTimers();
  });

  describe("setTimeout", () => {
    it("should set timeout and return start timestamp", () => {
      const callback = vi.fn();
      const startTime = manager.setTimeout("req1", "test:event", 5000, callback);

      expect(startTime).toBeTypeOf("number");
      expect(manager.hasActiveTimeout("req1")).toBe(true);
      expect(manager.getActiveCount()).toBe(1);
    });

    it("should call callback after timeout duration", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      // Fast forward to just before timeout
      vi.advanceTimersByTime(4999);
      expect(callback).not.toHaveBeenCalled();

      // Fast forward to timeout
      vi.advanceTimersByTime(1);
      expect(callback).toHaveBeenCalledTimes(1);
    });

    it("should send timeout error response in callback", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      expect(callback).toHaveBeenCalledWith(
        expect.objectContaining({
          requestId: "req1",
          success: false,
          error: expect.objectContaining({
            code: "1002",
            message: "Request timeout after 5000ms",
            details: expect.objectContaining({
              event: "test:event",
              timeout: 5000,
              duration: expect.any(Number),
            }),
          }),
          timestamp: expect.any(Number),
        })
      );
    });

    it("should replace existing timeout for same request", () => {
      const callback1 = vi.fn();
      const callback2 = vi.fn();

      manager.setTimeout("req1", "test:event", 5000, callback1);
      expect(manager.getActiveCount()).toBe(1);

      manager.setTimeout("req1", "test:event", 3000, callback2);
      expect(manager.getActiveCount()).toBe(1);

      // Fast forward past first timeout but before second
      vi.advanceTimersByTime(4000);

      // First callback should not be called (replaced)
      expect(callback1).not.toHaveBeenCalled();

      // Second callback should be called (its timeout)
      expect(callback2).toHaveBeenCalledTimes(1);
    });

    it("should handle callback throwing error gracefully", () => {
      const errorCallback = new Error("Callback failed");
      const callback = vi.fn(() => {
        throw errorCallback;
      });

      manager.setTimeout("req1", "test:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      // Callback should be called despite throwing
      expect(callback).toHaveBeenCalled();

      // Error should be logged
      expect(mockLogger.error).toHaveBeenCalledWith(
        "[TimeoutManager] Callback execution failed for timed out request req1:",
        errorCallback
      );
    });

    it("should log timeout set message", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      expect(mockLogger.debug).toHaveBeenCalledWith("[TimeoutManager] Timeout set: req1 (5000ms)");
    });

    it("should handle timeout=0 (immediate timeout)", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 0, callback);

      // Need to advance timers to trigger the timeout
      vi.runAllTimers();

      expect(callback).toHaveBeenCalledTimes(1);
    });

    it("should handle very large timeout values", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 999999, callback);

      vi.advanceTimersByTime(999999);

      expect(callback).toHaveBeenCalledTimes(1);
    });
  });

  describe("clearTimeout", () => {
    it("should clear timeout and prevent callback", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      manager.clearTimeout("req1");

      expect(manager.hasActiveTimeout("req1")).toBe(false);
      expect(manager.getActiveCount()).toBe(0);

      // Fast forward past timeout
      vi.advanceTimersByTime(10000);

      // Callback should not be called
      expect(callback).not.toHaveBeenCalled();
    });

    it("should log timeout cleared message", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      manager.clearTimeout("req1");

      expect(mockLogger.debug).toHaveBeenCalledWith("[TimeoutManager] Timeout cleared: req1");
    });

    it("should handle clearing non-existent timeout gracefully", () => {
      expect(() => {
        manager.clearTimeout("non-existent");
      }).not.toThrow();

      expect(mockLogger.debug).not.toHaveBeenCalledWith("[TimeoutManager] Timeout cleared:");
    });

    it("should remove timeout from active timeouts", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);
      expect(manager.getActiveCount()).toBe(1);

      manager.clearTimeout("req1");
      expect(manager.getActiveCount()).toBe(0);
    });
  });

  describe("clearAll", () => {
    it("should clear all active timeouts", () => {
      const callback1 = vi.fn();
      const callback2 = vi.fn();
      const callback3 = vi.fn();

      manager.setTimeout("req1", "test:event", 5000, callback1);
      manager.setTimeout("req2", "test:event", 3000, callback2);
      manager.setTimeout("req3", "test:event", 7000, callback3);

      expect(manager.getActiveCount()).toBe(3);

      manager.clearAll();

      expect(manager.getActiveCount()).toBe(0);
      expect(manager.hasActiveTimeout("req1")).toBe(false);
      expect(manager.hasActiveTimeout("req2")).toBe(false);
      expect(manager.hasActiveTimeout("req3")).toBe(false);
    });

    it("should prevent all callbacks from being called", () => {
      const callback1 = vi.fn();
      const callback2 = vi.fn();
      const callback3 = vi.fn();

      manager.setTimeout("req1", "test:event", 5000, callback1);
      manager.setTimeout("req2", "test:event", 3000, callback2);
      manager.setTimeout("req3", "test:event", 7000, callback3);

      manager.clearAll();

      // Fast forward past all timeouts
      vi.advanceTimersByTime(10000);

      expect(callback1).not.toHaveBeenCalled();
      expect(callback2).not.toHaveBeenCalled();
      expect(callback3).not.toHaveBeenCalled();
    });

    it("should log clear all message", () => {
      manager.setTimeout("req1", "test:event", 5000, vi.fn());
      manager.setTimeout("req2", "test:event", 3000, vi.fn());

      manager.clearAll();

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[TimeoutManager] Clearing all timeouts (2 requests)"
      );
    });

    it("should handle clearing empty manager gracefully", () => {
      expect(() => {
        manager.clearAll();
      }).not.toThrow();

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[TimeoutManager] Clearing all timeouts (0 requests)"
      );
    });
  });

  describe("getActiveCount", () => {
    it("should return 0 for new manager", () => {
      expect(manager.getActiveCount()).toBe(0);
    });

    it("should return correct count after setting timeouts", () => {
      manager.setTimeout("req1", "test:event", 5000, vi.fn());
      expect(manager.getActiveCount()).toBe(1);

      manager.setTimeout("req2", "test:event", 3000, vi.fn());
      expect(manager.getActiveCount()).toBe(2);

      manager.setTimeout("req3", "test:event", 7000, vi.fn());
      expect(manager.getActiveCount()).toBe(3);
    });

    it("should return correct count after clearing timeouts", () => {
      manager.setTimeout("req1", "test:event", 5000, vi.fn());
      manager.setTimeout("req2", "test:event", 3000, vi.fn());
      manager.setTimeout("req3", "test:event", 7000, vi.fn());

      manager.clearTimeout("req1");
      expect(manager.getActiveCount()).toBe(2);

      manager.clearTimeout("req2");
      expect(manager.getActiveCount()).toBe(1);

      manager.clearTimeout("req3");
      expect(manager.getActiveCount()).toBe(0);
    });

    it("should return correct count after timeout fires", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      expect(manager.getActiveCount()).toBe(1);

      vi.advanceTimersByTime(5000);

      expect(manager.getActiveCount()).toBe(0);
    });
  });

  describe("hasActiveTimeout", () => {
    it("should return false for non-existent request", () => {
      expect(manager.hasActiveTimeout("req1")).toBe(false);
    });

    it("should return true for active timeout", () => {
      manager.setTimeout("req1", "test:event", 5000, vi.fn());
      expect(manager.hasActiveTimeout("req1")).toBe(true);
    });

    it("should return false after clearing timeout", () => {
      manager.setTimeout("req1", "test:event", 5000, vi.fn());
      expect(manager.hasActiveTimeout("req1")).toBe(true);

      manager.clearTimeout("req1");
      expect(manager.hasActiveTimeout("req1")).toBe(false);
    });

    it("should return false after timeout fires", () => {
      manager.setTimeout("req1", "test:event", 5000, vi.fn());
      expect(manager.hasActiveTimeout("req1")).toBe(true);

      vi.advanceTimersByTime(5000);
      expect(manager.hasActiveTimeout("req1")).toBe(false);
    });

    it("should handle multiple requests independently", () => {
      manager.setTimeout("req1", "test:event", 5000, vi.fn());
      manager.setTimeout("req2", "test:event", 3000, vi.fn());
      manager.setTimeout("req3", "test:event", 7000, vi.fn());

      expect(manager.hasActiveTimeout("req1")).toBe(true);
      expect(manager.hasActiveTimeout("req2")).toBe(true);
      expect(manager.hasActiveTimeout("req3")).toBe(true);

      manager.clearTimeout("req2");

      expect(manager.hasActiveTimeout("req1")).toBe(true);
      expect(manager.hasActiveTimeout("req2")).toBe(false);
      expect(manager.hasActiveTimeout("req3")).toBe(true);
    });
  });

  describe("edge cases", () => {
    it("should handle multiple timeouts for different requests", () => {
      const callback1 = vi.fn();
      const callback2 = vi.fn();
      const callback3 = vi.fn();

      manager.setTimeout("req1", "test:event", 3000, callback1);
      manager.setTimeout("req2", "test:event", 5000, callback2);
      manager.setTimeout("req3", "test:event", 7000, callback3);

      // Fast forward to first timeout
      vi.advanceTimersByTime(3000);
      expect(callback1).toHaveBeenCalledTimes(1);
      expect(callback2).not.toHaveBeenCalled();
      expect(callback3).not.toHaveBeenCalled();

      // Fast forward to second timeout
      vi.advanceTimersByTime(2000);
      expect(callback2).toHaveBeenCalledTimes(1);
      expect(callback3).not.toHaveBeenCalled();

      // Fast forward to third timeout
      vi.advanceTimersByTime(2000);
      expect(callback3).toHaveBeenCalledTimes(1);
    });

    it("should handle setting timeout immediately after clearing", () => {
      const callback1 = vi.fn();
      const callback2 = vi.fn();

      manager.setTimeout("req1", "test:event", 5000, callback1);
      manager.clearTimeout("req1");
      manager.setTimeout("req1", "test:event", 3000, callback2);

      vi.advanceTimersByTime(3000);

      expect(callback1).not.toHaveBeenCalled();
      expect(callback2).toHaveBeenCalledTimes(1);
    });

    it("should handle setting same timeout multiple times rapidly", () => {
      const callbacks = Array.from({ length: 10 }, () => vi.fn());

      for (let i = 0; i < 10; i++) {
        manager.setTimeout("req1", "test:event", 5000, callbacks[i]);
      }

      expect(manager.getActiveCount()).toBe(1);

      vi.advanceTimersByTime(5000);

      // Only the last callback should be called
      callbacks.forEach((cb, index) => {
        if (index === 9) {
          expect(cb).toHaveBeenCalledTimes(1);
        } else {
          expect(cb).not.toHaveBeenCalled();
        }
      });
    });

    it("should handle clearing timeout while callback is executing", () => {
      let clearDuringCallback = false;
      const callback = vi.fn(() => {
        manager.clearTimeout("req1");
        clearDuringCallback = true;
      });

      manager.setTimeout("req1", "test:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      expect(callback).toHaveBeenCalled();
      expect(clearDuringCallback).toBe(true);
      expect(manager.getActiveCount()).toBe(0);
    });
  });

  describe("without logger", () => {
    beforeEach(() => {
      manager = new TimeoutManager(undefined);
    });

    it("should work without logger", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      expect(callback).toHaveBeenCalled();
    });

    it("should not throw when logging without logger", () => {
      expect(() => {
        manager.setTimeout("req1", "test:event", 5000, vi.fn());
        manager.clearTimeout("req1");
        manager.clearAll();
      }).not.toThrow();
    });
  });

  describe("timeout response details", () => {
    it("should include correct timeout duration in response", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      const response = callback.mock.calls[0][0];
      expect(response.error.details.timeout).toBe(5000);
      expect(response.error.details.duration).toBeGreaterThanOrEqual(5000);
      expect(response.error.details.duration).toBeLessThan(5100); // Allow some margin
    });

    it("should include event name in response", () => {
      const callback = vi.fn();
      manager.setTimeout("req1", "custom:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      const response = callback.mock.calls[0][0];
      expect(response.error.details.event).toBe("custom:event");
    });

    it("should include request ID in response", () => {
      const callback = vi.fn<(response: BaseResponse<unknown>) => void>();
      manager.setTimeout("my-request-id", "test:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      const response = callback.mock.calls[0][0];
      expect(response.requestId).toBe("my-request-id");
    });

    it("should set success to false in response", () => {
      const callback = vi.fn<(response: BaseResponse<unknown>) => void>();
      manager.setTimeout("req1", "test:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      const response = callback.mock.calls[0][0];
      expect(response.success).toBe(false);
    });

    it("should include timestamp in response", () => {
      const beforeTime = Date.now();
      const callback = vi.fn();
      manager.setTimeout("req1", "test:event", 5000, callback);

      vi.advanceTimersByTime(5000);

      const response = callback.mock.calls[0][0];
      expect(response.timestamp).toBeGreaterThanOrEqual(beforeTime);
      expect(response.timestamp).toBeLessThanOrEqual(Date.now());
    });
  });

  describe("concurrent timeout handling", () => {
    it("should handle many concurrent timeouts", () => {
      const callbacks: Array<Mock<(response: BaseResponse<unknown>) => void>> = [];

      for (let i = 0; i < 100; i++) {
        callbacks.push(vi.fn<(response: BaseResponse<unknown>) => void>());
        manager.setTimeout(`req${i}`, "test:event", 5000 + i * 100, callbacks[i]);
      }

      expect(manager.getActiveCount()).toBe(100);

      // Fast forward to first timeout
      vi.advanceTimersByTime(5000);
      expect(callbacks[0]).toHaveBeenCalledTimes(1);
      expect(manager.getActiveCount()).toBe(99);

      // Fast forward to all timeouts
      vi.advanceTimersByTime(10000);

      callbacks.forEach((cb) => {
        expect(cb).toHaveBeenCalledTimes(1);
      });

      expect(manager.getActiveCount()).toBe(0);
    });

    it("should handle timeouts firing in rapid succession", () => {
      const callbacks = Array.from({ length: 10 }, () =>
        vi.fn<(response: BaseResponse<unknown>) => void>()
      );

      // Set timeouts with very small differences
      for (let i = 0; i < 10; i++) {
        manager.setTimeout(`req${i}`, "test:event", i * 10, callbacks[i]);
      }

      // Fast forward past all timeouts
      vi.advanceTimersByTime(100);

      callbacks.forEach((cb) => {
        expect(cb).toHaveBeenCalledTimes(1);
      });
    });
  });

  describe("initialization", () => {
    it("should log initialization message", () => {
      expect(mockLogger.debug).toHaveBeenCalledWith("[TimeoutManager] TimeoutManager initialized");
    });

    it("should create manager without logger", () => {
      expect(() => {
        new TimeoutManager(undefined);
      }).not.toThrow();
    });

    it("should start with no active timeouts", () => {
      expect(manager.getActiveCount()).toBe(0);
      expect(manager.hasActiveTimeout("any")).toBe(false);
    });
  });
});

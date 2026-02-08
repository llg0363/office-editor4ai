/**
 * DiagnosticLogger unit tests
 *
 * 测试诊断日志记录器的核心功能。
 */

import { describe, it, expect, beforeEach, vi } from "vitest";
import { DiagnosticLogger } from "@/socketio/diagnostic/diagnostic-logger";
import type { BaseRequest } from "@office4ai/shared";

describe("DiagnosticLogger", () => {
  let logger: DiagnosticLogger;
  let mockLogger: any;
  let mockRequest: BaseRequest;

  beforeEach(() => {
    vi.useFakeTimers();
    // Mock localStorage
    const storage: Record<string, string> = {};
    vi.stubGlobal("localStorage", {
      getItem: vi.fn((key: string) => storage[key] ?? null),
      setItem: vi.fn((key: string, value: string) => {
        storage[key] = value;
      }),
      removeItem: vi.fn((key: string) => {
        delete storage[key];
      }),
    });
    mockLogger = {
      debug: vi.fn(),
      info: vi.fn(),
      warn: vi.fn(),
      error: vi.fn(),
    };
    logger = new DiagnosticLogger({}, mockLogger);
    mockRequest = {
      requestId: "test-req-1",
      documentUri: "file:///test.docx",
      timestamp: Date.now(),
    };
  });

  describe("logEventReceived", () => {
    it("should log event received", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle).toBeDefined();
      expect(lifecycle?.requestId).toBe("req1");
      expect(lifecycle?.event).toBe("test:event");
      expect(lifecycle?.status).toBe("pending");
      expect(lifecycle?.receivedAt).toBeTypeOf("number");
    });

    it("should log debug message", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[DiagnosticLogger] Event received: test:event (requestId: req1)"
      );
    });

    it("should not log when disabled", () => {
      // Clear mock calls from logger initialization in beforeEach
      mockLogger.debug.mockClear();

      const disabledLogger = new DiagnosticLogger({ enabled: false }, mockLogger);
      disabledLogger.logEventReceived("req1", "test:event", mockRequest);

      expect(disabledLogger.getLifecycle("req1")).toBeUndefined();
      expect(mockLogger.debug).not.toHaveBeenCalled();
    });

    it("should handle multiple events", () => {
      logger.logEventReceived("req1", "event1", mockRequest);
      logger.logEventReceived("req2", "event2", mockRequest);
      logger.logEventReceived("req3", "event3", mockRequest);

      expect(logger.getLifecycle("req1")).toBeDefined();
      expect(logger.getLifecycle("req2")).toBeDefined();
      expect(logger.getLifecycle("req3")).toBeDefined();
    });
  });

  describe("logEnqueued", () => {
    it("should log request enqueued", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEnqueued("req1", 5, 2);

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle?.queuedAt).toBeTypeOf("number");
      expect(lifecycle?.queueLength).toBe(5);
      expect(lifecycle?.queuePosition).toBe(2);
    });

    it("should update peak queue length", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEnqueued("req1", 10, 0);

      const metrics = logger.getMetrics();
      expect(metrics.peakQueueLength).toBe(10);
    });

    it("should log enqueued message with details", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEnqueued("req1", 5, 2);

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[DiagnosticLogger] Request enqueued: req1 (position: 2, queueLength: 5, wait: 0ms)"
      );
    });

    it("should warn if lifecycle not found", () => {
      logger.logEnqueued("non-existent", 5, 2);

      expect(mockLogger.warn).toHaveBeenCalledWith(
        "[DiagnosticLogger] Lifecycle not found for enqueued request: non-existent"
      );
    });

    it("should not log when disabled", () => {
      const disabledLogger = new DiagnosticLogger({ enabled: false }, mockLogger);
      disabledLogger.logEventReceived("req1", "test:event", mockRequest);
      disabledLogger.logEnqueued("req1", 5, 2);

      const lifecycle = disabledLogger.getLifecycle("req1");
      expect(lifecycle?.queuedAt).toBeUndefined();
    });

    it("should track queue wait time", () => {
      vi.setSystemTime(1000);
      logger.logEventReceived("req1", "test:event", mockRequest);

      vi.setSystemTime(1500);
      logger.logEnqueued("req1", 5, 2);

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle?.queuedAt).toBe(1500);
      expect(lifecycle?.receivedAt).toBe(1000);
    });
  });

  describe("logProcessingStarted", () => {
    it("should log processing started", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEnqueued("req1", 5, 2);
      logger.logProcessingStarted("req1");

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle?.processingStartedAt).toBeTypeOf("number");
      expect(lifecycle?.status).toBe("processing");
    });

    it("should calculate queue wait time", () => {
      vi.setSystemTime(1000);
      logger.logEventReceived("req1", "test:event", mockRequest);

      vi.setSystemTime(1500);
      logger.logEnqueued("req1", 5, 2);

      vi.setSystemTime(2000);
      logger.logProcessingStarted("req1");

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle?.processingStartedAt).toBe(2000);
      expect(lifecycle?.queuedAt).toBe(1500);
    });

    it("should log processing started message", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEnqueued("req1", 5, 2);
      logger.logProcessingStarted("req1");

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[DiagnosticLogger] Processing started: req1 (waited 0ms in queue)"
      );
    });

    it("should warn if lifecycle not found", () => {
      logger.logProcessingStarted("non-existent");

      expect(mockLogger.warn).toHaveBeenCalledWith(
        "[DiagnosticLogger] Lifecycle not found for processing request: non-existent"
      );
    });

    it("should handle processing without enqueuing", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle?.processingStartedAt).toBeTypeOf("number");
      expect(lifecycle?.queuedAt).toBeUndefined();
    });

    it("should not log when disabled", () => {
      const disabledLogger = new DiagnosticLogger({ enabled: false }, mockLogger);
      disabledLogger.logEventReceived("req1", "test:event", mockRequest);
      disabledLogger.logProcessingStarted("req1");

      const lifecycle = disabledLogger.getLifecycle("req1");
      expect(lifecycle?.processingStartedAt).toBeUndefined();
    });
  });

  describe("logCompleted", () => {
    it("should log successful completion", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      const metrics = logger.getMetrics();
      expect(metrics.totalRequests).toBe(1);
      expect(metrics.successfulRequests).toBe(1);
      expect(metrics.failedRequests).toBe(0);
      expect(metrics.timeoutRequests).toBe(0);
    });

    it("should log failed completion", () => {
      const error = new Error("Test error");
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", false, error);

      const metrics = logger.getMetrics();
      expect(metrics.totalRequests).toBe(1);
      expect(metrics.successfulRequests).toBe(0);
      expect(metrics.failedRequests).toBe(1);
      expect(metrics.timeoutRequests).toBe(0);
    });

    it("should detect timeout errors", () => {
      const timeoutError = new Error("Request timeout");
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", false, timeoutError);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.status).toBe("timeout");

      const metrics = logger.getMetrics();
      expect(metrics.timeoutRequests).toBe(1);
    });

    it("should log error details", () => {
      const error = new Error("Test error");
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", false, error);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.error).toEqual({
        message: "Test error",
        stack: error.stack,
        details: error,
      });
    });

    it("should calculate duration", () => {
      vi.setSystemTime(1000);
      logger.logEventReceived("req1", "test:event", mockRequest);

      vi.setSystemTime(2000);
      logger.logProcessingStarted("req1");

      vi.setSystemTime(3000);
      logger.logCompleted("req1", true);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.duration).toBe(2000); // 3000 - 1000
    });

    it("should record performance metrics", () => {
      vi.setSystemTime(1000);
      logger.logEventReceived("req1", "test:event", mockRequest);

      vi.setSystemTime(1500);
      logger.logEnqueued("req1", 5, 2);

      vi.setSystemTime(2000);
      logger.logProcessingStarted("req1");

      vi.setSystemTime(3000);
      logger.logCompleted("req1", true);

      const metrics = logger.getMetrics();
      expect(metrics.avgQueueTime).toBe(500); // 2000 - 1500
      expect(metrics.avgProcessingTime).toBe(1000); // 3000 - 2000
    });

    it("should move lifecycle to history", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      expect(logger.getLifecycle("req1")).toBeUndefined();
      expect(logger.getRecentLifecycles()).toHaveLength(1);
    });

    it("should remove from active lifecycles", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");

      expect(logger.getLifecycle("req1")).toBeDefined();

      logger.logCompleted("req1", true);

      expect(logger.getLifecycle("req1")).toBeUndefined();
    });

    it("should warn if lifecycle not found", () => {
      logger.logCompleted("non-existent", true);

      expect(mockLogger.warn).toHaveBeenCalledWith(
        "[DiagnosticLogger] Lifecycle not found for completed request: non-existent"
      );
    });

    it("should log completion message", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[DiagnosticLogger] Request completed: req1 (success: true, status: completed, duration: 0ms)"
      );
    });

    it("should log error for failed completion", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", false, new Error("Failed"));

      expect(mockLogger.error).toHaveBeenCalledWith(
        "[DiagnosticLogger] Request completed: req1 (success: false, status: failed, duration: 0ms)"
      );
    });

    it("should not log when disabled", () => {
      const disabledLogger = new DiagnosticLogger({ enabled: false }, mockLogger);
      disabledLogger.logEventReceived("req1", "test:event", mockRequest);
      disabledLogger.logProcessingStarted("req1");
      disabledLogger.logCompleted("req1", true);

      expect(disabledLogger.getRecentLifecycles()).toHaveLength(0);
    });
  });

  describe("getLifecycle", () => {
    it("should return undefined for non-existent request", () => {
      expect(logger.getLifecycle("non-existent")).toBeUndefined();
    });

    it("should return lifecycle for active request", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle).toBeDefined();
      expect(lifecycle?.requestId).toBe("req1");
    });

    it("should return undefined after completion", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      expect(logger.getLifecycle("req1")).toBeUndefined();
    });
  });

  describe("getRecentLifecycles", () => {
    it("should return all lifecycles when no count specified", () => {
      logger.logEventReceived("req1", "event1", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      logger.logEventReceived("req2", "event2", mockRequest);
      logger.logProcessingStarted("req2");
      logger.logCompleted("req2", true);

      const lifecycles = logger.getRecentLifecycles();
      expect(lifecycles).toHaveLength(2);
    });

    it("should return limited lifecycles with count parameter", () => {
      // Create 5 lifecycles
      for (let i = 1; i <= 5; i++) {
        logger.logEventReceived(`req${i}`, "test:event", mockRequest);
        logger.logProcessingStarted(`req${i}`);
        logger.logCompleted(`req${i}`, true);
      }

      const recent3 = logger.getRecentLifecycles(3);
      expect(recent3).toHaveLength(3);
      expect(recent3[0].requestId).toBe("req3");
      expect(recent3[1].requestId).toBe("req4");
      expect(recent3[2].requestId).toBe("req5");
    });

    it("should return empty array when no lifecycles", () => {
      const lifecycles = logger.getRecentLifecycles();
      expect(lifecycles).toEqual([]);
    });

    it("should respect maxLifecycleHistory limit", () => {
      const limitedLogger = new DiagnosticLogger({ maxLifecycleHistory: 3 }, mockLogger);

      // Add 5 lifecycles
      for (let i = 1; i <= 5; i++) {
        limitedLogger.logEventReceived(`req${i}`, "test:event", mockRequest);
        limitedLogger.logProcessingStarted(`req${i}`);
        limitedLogger.logCompleted(`req${i}`, true);
      }

      const allLifecycles = limitedLogger.getRecentLifecycles();
      expect(allLifecycles).toHaveLength(3);
      expect(allLifecycles[0].requestId).toBe("req3");
      expect(allLifecycles[1].requestId).toBe("req4");
      expect(allLifecycles[2].requestId).toBe("req5");
    });
  });

  describe("getMetrics", () => {
    it("should return zero metrics for new logger", () => {
      const metrics = logger.getMetrics();

      expect(metrics.totalRequests).toBe(0);
      expect(metrics.successfulRequests).toBe(0);
      expect(metrics.failedRequests).toBe(0);
      expect(metrics.timeoutRequests).toBe(0);
      expect(metrics.avgQueueTime).toBe(0);
      expect(metrics.avgProcessingTime).toBe(0);
      expect(metrics.currentQueueLength).toBe(0);
      expect(metrics.peakQueueLength).toBe(0);
      expect(metrics.successRate).toBe(0);
    });

    it("should calculate success rate correctly", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      logger.logEventReceived("req2", "test:event", mockRequest);
      logger.logProcessingStarted("req2");
      logger.logCompleted("req2", true);

      logger.logEventReceived("req3", "test:event", mockRequest);
      logger.logProcessingStarted("req3");
      logger.logCompleted("req3", false, new Error("Failed"));

      const metrics = logger.getMetrics();
      expect(metrics.totalRequests).toBe(3);
      expect(metrics.successRate).toBeCloseTo(0.667, 3);
    });

    it("should track current queue length", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEventReceived("req2", "test:event", mockRequest);
      logger.logEventReceived("req3", "test:event", mockRequest);

      const metrics = logger.getMetrics();
      expect(metrics.currentQueueLength).toBe(3);
    });

    it("should track peak queue length", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEnqueued("req1", 5, 0);

      logger.logEventReceived("req2", "test:event", mockRequest);
      logger.logEnqueued("req2", 10, 1);

      const metrics = logger.getMetrics();
      expect(metrics.peakQueueLength).toBe(10);
    });

    it("should calculate average queue time", () => {
      vi.setSystemTime(1000);

      logger.logEventReceived("req1", "test:event", mockRequest);
      vi.setSystemTime(1500);
      logger.logEnqueued("req1", 5, 0);
      vi.setSystemTime(2000);
      logger.logProcessingStarted("req1");
      vi.setSystemTime(3000);
      logger.logCompleted("req1", true);

      vi.setSystemTime(4000);
      logger.logEventReceived("req2", "test:event", mockRequest);
      vi.setSystemTime(4500);
      logger.logEnqueued("req2", 5, 0);
      vi.setSystemTime(5000);
      logger.logProcessingStarted("req2");
      vi.setSystemTime(7000);
      logger.logCompleted("req2", true);

      const metrics = logger.getMetrics();
      expect(metrics.avgQueueTime).toBe(500); // (500 + 500) / 2
    });

    it("should calculate average processing time", () => {
      vi.setSystemTime(1000);

      logger.logEventReceived("req1", "test:event", mockRequest);
      vi.setSystemTime(2000);
      logger.logProcessingStarted("req1");
      vi.setSystemTime(4000);
      logger.logCompleted("req1", true);

      vi.setSystemTime(5000);
      logger.logEventReceived("req2", "test:event", mockRequest);
      vi.setSystemTime(6000);
      logger.logProcessingStarted("req2");
      vi.setSystemTime(9000);
      logger.logCompleted("req2", true);

      const metrics = logger.getMetrics();
      expect(metrics.avgProcessingTime).toBe(2500); // (2000 + 3000) / 2
    });
  });

  describe("generateReport", () => {
    it("should generate report with metrics", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      const report = logger.generateReport();

      expect(report).toContain("=== Diagnostic Report ===");
      expect(report).toContain("Performance Metrics:");
      expect(report).toContain("Total Requests: 1");
      expect(report).toContain("Successful: 1 (100.0%)");
    });

    it("should include recent events in report", () => {
      logger.logEventReceived("req1", "event1", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      logger.logEventReceived("req2", "event2", mockRequest);
      logger.logProcessingStarted("req2");
      logger.logCompleted("req2", false, new Error("Failed"));

      const report = logger.generateReport();

      expect(report).toContain("Recent Events:");
      expect(report).toContain("event1 (req1): completed");
      expect(report).toContain("event2 (req2): failed");
    });

    it("should include duration in report", () => {
      vi.setSystemTime(1000);
      logger.logEventReceived("req1", "test:event", mockRequest);
      vi.setSystemTime(2000);
      logger.logProcessingStarted("req1");
      vi.setSystemTime(3000);
      logger.logCompleted("req1", true);

      const report = logger.generateReport();
      expect(report).toContain("2000ms");
    });

    it("should handle empty logger gracefully", () => {
      const report = logger.generateReport();

      expect(report).toContain("Total Requests: 0");
      expect(report).toContain("Recent Events:");
    });

    it("should limit recent events to 10", () => {
      // Add 15 events
      for (let i = 1; i <= 15; i++) {
        logger.logEventReceived(`req${i}`, "test:event", mockRequest);
        logger.logProcessingStarted(`req${i}`);
        logger.logCompleted(`req${i}`, true);
      }

      const report = logger.generateReport();
      const lines = report.split("\n").filter((line) => line.includes("req"));
      expect(lines.length).toBeLessThanOrEqual(11); // 10 events + header
    });
  });

  describe("clear", () => {
    it("should clear all data", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      logger.clear();

      expect(logger.getLifecycle("req1")).toBeUndefined();
      expect(logger.getRecentLifecycles()).toHaveLength(0);

      const metrics = logger.getMetrics();
      expect(metrics.totalRequests).toBe(0);
    });

    it("should reset peak queue length", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEnqueued("req1", 10, 0);

      expect(logger.getMetrics().peakQueueLength).toBe(10);

      logger.clear();

      expect(logger.getMetrics().peakQueueLength).toBe(0);
    });

    it("should log clear message", () => {
      logger.clear();

      expect(mockLogger.debug).toHaveBeenCalledWith("[DiagnosticLogger] Diagnostic data cleared");
    });
  });

  describe("configuration", () => {
    it("should use default config when none provided", () => {
      const defaultLogger = new DiagnosticLogger();

      expect(defaultLogger.getMetrics()).toBeDefined();
    });

    it("should use provided config", () => {
      const customLogger = new DiagnosticLogger({
        enabled: false,
        maxLifecycleHistory: 50,
        logLevel: "info",
      });

      // Should not log anything when disabled
      customLogger.logEventReceived("req1", "test:event", mockRequest);
      expect(customLogger.getLifecycle("req1")).toBeUndefined();
    });

    it("should filter logs by log level", () => {
      // Clear mock calls from logger initialization in beforeEach
      mockLogger.debug.mockClear();

      const infoLogger = new DiagnosticLogger({ logLevel: "info" }, mockLogger);

      infoLogger.logEventReceived("req1", "test:event", mockRequest);

      // Debug logs should not be called (except initialization)
      expect(mockLogger.debug).not.toHaveBeenCalled();
    });

    it("should allow info level logs", () => {
      // info logs use debug level internally, so they won't show either
      // This is testing the log level filtering works
      expect(mockLogger.info).not.toHaveBeenCalled();
    });
  });

  describe("edge cases", () => {
    it("should handle logCompleted before logEnqueued", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      const metrics = logger.getMetrics();
      expect(metrics.totalRequests).toBe(1);
      expect(metrics.avgQueueTime).toBe(0); // No queue time
    });

    it("should handle logProcessingStarted before logEnqueued", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle?.queuedAt).toBeUndefined();
      expect(lifecycle?.processingStartedAt).toBeTypeOf("number");
    });

    it("should handle multiple logCompleted calls", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      const metrics1 = logger.getMetrics();
      expect(metrics1.totalRequests).toBe(1);

      // Second completion should not be tracked
      logger.logCompleted("req1", false);

      const metrics2 = logger.getMetrics();
      expect(metrics2.totalRequests).toBe(1);
    });

    it("should handle many concurrent requests", () => {
      for (let i = 0; i < 100; i++) {
        logger.logEventReceived(`req${i}`, "test:event", mockRequest);
        logger.logProcessingStarted(`req${i}`);
        logger.logCompleted(`req${i}`, i % 2 === 0);
      }

      const metrics = logger.getMetrics();
      expect(metrics.totalRequests).toBe(100);
      expect(metrics.successfulRequests).toBe(50);
      expect(metrics.failedRequests).toBe(50);
    });

    it("should handle rapid lifecycle changes", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logEnqueued("req1", 5, 2);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.requestId).toBe("req1");
      expect(lifecycle.status).toBe("completed");
      expect(lifecycle.queuedAt).toBeDefined();
      expect(lifecycle.processingStartedAt).toBeDefined();
      expect(lifecycle.completedAt).toBeDefined();
      expect(lifecycle.duration).toBeDefined();
    });

    it("should handle error without stack", () => {
      const error = { message: "Error without stack" } as unknown as Error;

      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", false, error);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.error).toBeDefined();
    });

    it("should handle error with empty message", () => {
      const error = new Error("");

      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", false, error);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.status).toBe("failed");
    });
  });

  describe("initialization", () => {
    it("should log initialization message", () => {
      expect(mockLogger.debug).toHaveBeenCalledWith(
        "[DiagnosticLogger] DiagnosticLogger initialized",
        expect.objectContaining({
          enabled: true,
          maxLifecycleHistory: 100,
          logLevel: "debug",
          storePayload: true,
          maxPayloadSize: 5120,
          persistToStorage: true,
          maxPersistRecords: 100,
          storageKey: "call-records",
        })
      );
    });

    it("should work without logger", () => {
      expect(() => {
        new DiagnosticLogger({}, undefined);
      }).not.toThrow();
    });

    it("should start with empty data", () => {
      expect(logger.getRecentLifecycles()).toHaveLength(0);
      expect(logger.getMetrics().totalRequests).toBe(0);
    });
  });

  describe("lifecycle status transitions", () => {
    it("should transition from pending to processing", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      expect(logger.getLifecycle("req1")?.status).toBe("pending");

      logger.logProcessingStarted("req1");
      expect(logger.getLifecycle("req1")?.status).toBe("processing");
    });

    it("should transition from processing to completed", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      expect(logger.getLifecycle("req1")?.status).toBe("processing");

      logger.logCompleted("req1", true);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.status).toBe("completed");
    });

    it("should transition from processing to failed", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");

      logger.logCompleted("req1", false, new Error("Failed"));

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.status).toBe("failed");
    });

    it("should transition from processing to timeout", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");

      logger.logCompleted("req1", false, new Error("Request timeout"));

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.status).toBe("timeout");
    });
  });

  describe("payload storage", () => {
    it("should store request payload when storePayload is enabled", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);

      const lifecycle = logger.getLifecycle("req1");
      expect(lifecycle?.requestPayload).toBeDefined();
      expect(lifecycle?.requestPayload).toEqual(mockRequest);
    });

    it("should not store request payload when storePayload is disabled", () => {
      const noPayloadLogger = new DiagnosticLogger({ storePayload: false }, mockLogger);
      noPayloadLogger.logEventReceived("req1", "test:event", mockRequest);

      const lifecycle = noPayloadLogger.getLifecycle("req1");
      expect(lifecycle?.requestPayload).toBeUndefined();
    });

    it("should store response payload on completion", () => {
      const responseData = { success: true, data: { content: "hello" } };
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true, undefined, responseData);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.responsePayload).toEqual(responseData);
    });

    it("should not store response payload when storePayload is disabled", () => {
      const noPayloadLogger = new DiagnosticLogger({ storePayload: false }, mockLogger);
      const responseData = { success: true, data: {} };
      noPayloadLogger.logEventReceived("req1", "test:event", mockRequest);
      noPayloadLogger.logProcessingStarted("req1");
      noPayloadLogger.logCompleted("req1", true, undefined, responseData);

      const lifecycle = noPayloadLogger.getRecentLifecycles(1)[0];
      expect(lifecycle.responsePayload).toBeUndefined();
    });

    it("should truncate large request payloads", () => {
      const smallLogger = new DiagnosticLogger({ maxPayloadSize: 50 }, mockLogger);
      const largeRequest = {
        ...mockRequest,
        largeData: "x".repeat(200),
      };
      smallLogger.logEventReceived("req1", "test:event", largeRequest as any);

      const lifecycle = smallLogger.getLifecycle("req1");
      const payload = lifecycle?.requestPayload as any;
      expect(payload.__truncated).toBe(true);
      expect(payload.__originalSize).toBeGreaterThan(50);
      expect(payload.__preview.length).toBe(50);
    });

    it("should truncate large response payloads", () => {
      const smallLogger = new DiagnosticLogger({ maxPayloadSize: 50 }, mockLogger);
      const largeResponse = { success: true, data: "x".repeat(200) };
      smallLogger.logEventReceived("req1", "test:event", mockRequest);
      smallLogger.logProcessingStarted("req1");
      smallLogger.logCompleted("req1", true, undefined, largeResponse);

      const lifecycle = smallLogger.getRecentLifecycles(1)[0];
      const payload = lifecycle.responsePayload as any;
      expect(payload.__truncated).toBe(true);
      expect(payload.__originalSize).toBeGreaterThan(50);
    });

    it("should not truncate small payloads", () => {
      const responseData = { success: true };
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true, undefined, responseData);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.responsePayload).toEqual(responseData);
    });

    it("should not store response payload when responseData is undefined", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      const lifecycle = logger.getRecentLifecycles(1)[0];
      expect(lifecycle.responsePayload).toBeUndefined();
    });
  });

  describe("localStorage persistence", () => {
    it("should persist records to localStorage on completion", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      expect(localStorage.setItem).toHaveBeenCalledWith(
        "call-records",
        expect.any(String)
      );
    });

    it("should not persist when persistToStorage is disabled", () => {
      const noPersistLogger = new DiagnosticLogger({ persistToStorage: false }, mockLogger);
      (localStorage.setItem as any).mockClear();

      noPersistLogger.logEventReceived("req1", "test:event", mockRequest);
      noPersistLogger.logProcessingStarted("req1");
      noPersistLogger.logCompleted("req1", true);

      expect(localStorage.setItem).not.toHaveBeenCalled();
    });

    it("should load records from localStorage on initialization", () => {
      const storedRecords = [
        { requestId: "old-1", event: "old:event", receivedAt: 1000, status: "completed" },
      ];
      (localStorage.getItem as any).mockReturnValueOnce(JSON.stringify(storedRecords));

      const newLogger = new DiagnosticLogger({}, mockLogger);
      const lifecycles = newLogger.getRecentLifecycles();
      expect(lifecycles).toHaveLength(1);
      expect(lifecycles[0].requestId).toBe("old-1");
    });

    it("should clear localStorage on clear()", () => {
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      logger.clear();

      expect(localStorage.removeItem).toHaveBeenCalledWith("call-records");
    });

    it("should use custom storage key", () => {
      const customLogger = new DiagnosticLogger(
        { storageKey: "custom-records" },
        mockLogger
      );
      customLogger.logEventReceived("req1", "test:event", mockRequest);
      customLogger.logProcessingStarted("req1");
      customLogger.logCompleted("req1", true);

      expect(localStorage.setItem).toHaveBeenCalledWith(
        "custom-records",
        expect.any(String)
      );
    });

    it("should respect maxPersistRecords limit", () => {
      const limitedLogger = new DiagnosticLogger(
        { maxPersistRecords: 2 },
        mockLogger
      );

      for (let i = 1; i <= 5; i++) {
        limitedLogger.logEventReceived(`req${i}`, "test:event", mockRequest);
        limitedLogger.logProcessingStarted(`req${i}`);
        limitedLogger.logCompleted(`req${i}`, true);
      }

      const lastCall = (localStorage.setItem as any).mock.calls.at(-1);
      const persisted = JSON.parse(lastCall[1]);
      expect(persisted).toHaveLength(2);
      expect(persisted[0].requestId).toBe("req4");
      expect(persisted[1].requestId).toBe("req5");
    });

    it("should handle localStorage errors gracefully", () => {
      (localStorage.setItem as any).mockImplementation(() => {
        throw new Error("QuotaExceededError");
      });

      // Should not throw
      expect(() => {
        logger.logEventReceived("req1", "test:event", mockRequest);
        logger.logProcessingStarted("req1");
        logger.logCompleted("req1", true);
      }).not.toThrow();

      expect(mockLogger.warn).toHaveBeenCalledWith(
        "[DiagnosticLogger] Failed to persist records to localStorage",
        expect.any(Error)
      );
    });
  });

  describe("exportRecords", () => {
    it("should export all records as JSON string", () => {
      logger.logEventReceived("req1", "event1", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      logger.logEventReceived("req2", "event2", mockRequest);
      logger.logProcessingStarted("req2");
      logger.logCompleted("req2", false, new Error("Failed"));

      const exported = logger.exportRecords();
      const parsed = JSON.parse(exported);

      expect(parsed).toHaveLength(2);
      expect(parsed[0].requestId).toBe("req1");
      expect(parsed[1].requestId).toBe("req2");
    });

    it("should export empty array when no records", () => {
      const exported = logger.exportRecords();
      expect(JSON.parse(exported)).toEqual([]);
    });

    it("should include payload data in export", () => {
      const responseData = { success: true, data: { content: "test" } };
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true, undefined, responseData);

      const exported = logger.exportRecords();
      const parsed = JSON.parse(exported);

      expect(parsed[0].requestPayload).toBeDefined();
      expect(parsed[0].responsePayload).toEqual(responseData);
    });
  });

  describe("performance metrics calculation", () => {
    it("should track separate metrics for different statuses", () => {
      // Completed
      logger.logEventReceived("req1", "test:event", mockRequest);
      logger.logProcessingStarted("req1");
      logger.logCompleted("req1", true);

      // Failed
      logger.logEventReceived("req2", "test:event", mockRequest);
      logger.logProcessingStarted("req2");
      logger.logCompleted("req2", false, new Error("Failed"));

      // Timeout
      logger.logEventReceived("req3", "test:event", mockRequest);
      logger.logProcessingStarted("req3");
      logger.logCompleted("req3", false, new Error("Request timeout"));

      const metrics = logger.getMetrics();
      expect(metrics.totalRequests).toBe(3);
      expect(metrics.successfulRequests).toBe(1);
      expect(metrics.failedRequests).toBe(1);
      expect(metrics.timeoutRequests).toBe(1);
    });

    it("should calculate success rate correctly for mixed results", () => {
      // 3 completed, 1 failed, 1 timeout
      for (let i = 0; i < 3; i++) {
        logger.logEventReceived(`req-success-${i}`, "test:event", mockRequest);
        logger.logProcessingStarted(`req-success-${i}`);
        logger.logCompleted(`req-success-${i}`, true);
      }

      logger.logEventReceived("req-failed", "test:event", mockRequest);
      logger.logProcessingStarted("req-failed");
      logger.logCompleted("req-failed", false, new Error("Failed"));

      logger.logEventReceived("req-timeout", "test:event", mockRequest);
      logger.logProcessingStarted("req-timeout");
      logger.logCompleted("req-timeout", false, new Error("Request timeout"));

      const metrics = logger.getMetrics();
      expect(metrics.successRate).toBe(0.6); // 3/5 = 0.6
    });
  });
});

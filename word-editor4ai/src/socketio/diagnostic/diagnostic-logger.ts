/**
 * Diagnostic Logger
 *
 * Records complete event lifecycle and performance metrics
 *
 * @module socketio/diagnostic/diagnostic-logger
 */

import type { EventLifecycle, DiagnosticConfig, PerformanceMetrics } from "./types";
import { PerformanceMetricsCalculator } from "./performance-metrics";
import type { BaseRequest } from "@office4ai/shared";
import type { Logger } from "../types";

/**
 * Logs diagnostic information for event lifecycles
 */
export class DiagnosticLogger {
  private lifecycles: Map<string, EventLifecycle> = new Map();
  private lifecycleHistory: EventLifecycle[] = [];
  private config: DiagnosticConfig;
  private metricsCalculator: PerformanceMetricsCalculator;
  private logger?: Logger;
  private peakQueueLength: number = 0;

  constructor(config?: Partial<DiagnosticConfig>, logger?: Logger) {
    this.config = {
      enabled: config?.enabled ?? true,
      maxLifecycleHistory: config?.maxLifecycleHistory ?? 100,
      logLevel: config?.logLevel ?? "debug",
    };
    this.logger = logger;
    this.metricsCalculator = new PerformanceMetricsCalculator();

    this.log("debug", "DiagnosticLogger initialized", this.config);
  }

  /**
   * Log event received
   *
   * @param requestId - Request ID
   * @param event - Event name
   * @param _data - Request data (unused but kept for interface consistency)
   */
  logEventReceived(requestId: string, event: string, _data: BaseRequest): void {
    if (!this.config.enabled) return;

    const lifecycle: EventLifecycle = {
      requestId,
      event,
      receivedAt: Date.now(),
      status: "pending",
    };

    this.lifecycles.set(requestId, lifecycle);

    this.log("debug", `Event received: ${event} (requestId: ${requestId})`);
  }

  /**
   * Log request enqueued
   *
   * @param requestId - Request ID
   * @param queueLength - Current queue length
   * @param position - Position in queue
   */
  logEnqueued(requestId: string, queueLength: number, position: number): void {
    if (!this.config.enabled) return;

    const lifecycle = this.lifecycles.get(requestId);
    if (!lifecycle) {
      this.log("warn", `Lifecycle not found for enqueued request: ${requestId}`);
      return;
    }

    lifecycle.queuedAt = Date.now();
    lifecycle.queueLength = queueLength;
    lifecycle.queuePosition = position;

    // Update peak queue length
    if (queueLength > this.peakQueueLength) {
      this.peakQueueLength = queueLength;
    }

    const queueWait = lifecycle.queuedAt - lifecycle.receivedAt;

    this.log(
      "debug",
      `Request enqueued: ${requestId} (position: ${position}, queueLength: ${queueLength}, ` +
        `wait: ${queueWait}ms)`
    );
  }

  /**
   * Log processing started
   *
   * @param requestId - Request ID
   */
  logProcessingStarted(requestId: string): void {
    if (!this.config.enabled) return;

    const lifecycle = this.lifecycles.get(requestId);
    if (!lifecycle) {
      this.log("warn", `Lifecycle not found for processing request: ${requestId}`);
      return;
    }

    lifecycle.processingStartedAt = Date.now();
    lifecycle.status = "processing";

    const queueWait = lifecycle.queuedAt ? lifecycle.processingStartedAt - lifecycle.queuedAt : 0;

    this.log("debug", `Processing started: ${requestId} (waited ${queueWait}ms in queue)`);
  }

  /**
   * Log request completed
   *
   * @param requestId - Request ID
   * @param success - Whether the request succeeded
   * @param error - Error if failed
   */
  logCompleted(requestId: string, success: boolean, error?: Error): void {
    if (!this.config.enabled) return;

    const lifecycle = this.lifecycles.get(requestId);
    if (!lifecycle) {
      this.log("warn", `Lifecycle not found for completed request: ${requestId}`);
      return;
    }

    lifecycle.completedAt = Date.now();
    lifecycle.duration = lifecycle.completedAt - lifecycle.receivedAt;
    lifecycle.status = success
      ? "completed"
      : error?.message?.includes("timeout")
        ? "timeout"
        : "failed";

    if (error && !success) {
      lifecycle.error = {
        message: error.message,
        stack: error.stack,
        details: error,
      };
    }

    // Calculate metrics
    const queueTime =
      lifecycle.queuedAt && lifecycle.processingStartedAt
        ? lifecycle.processingStartedAt - lifecycle.queuedAt
        : undefined;

    const processingTime =
      lifecycle.processingStartedAt && lifecycle.completedAt
        ? lifecycle.completedAt - lifecycle.processingStartedAt
        : undefined;

    this.metricsCalculator.record(lifecycle.status, queueTime, processingTime);

    // Move to history
    this.lifecycleHistory.push(lifecycle);
    if (this.lifecycleHistory.length > this.config.maxLifecycleHistory) {
      this.lifecycleHistory.shift();
    }

    // Remove from active lifecycles
    this.lifecycles.delete(requestId);

    this.log(
      success ? "debug" : "error",
      `Request completed: ${requestId} (success: ${success}, status: ${lifecycle.status}, ` +
        `duration: ${lifecycle.duration}ms)`
    );
  }

  /**
   * Get lifecycle for a request
   *
   * @param requestId - Request ID
   * @returns Event lifecycle or undefined
   */
  getLifecycle(requestId: string): EventLifecycle | undefined {
    return this.lifecycles.get(requestId);
  }

  /**
   * Get recent lifecycle histories
   *
   * @param count - Number of recent lifecycles to return
   * @returns Recent lifecycle histories
   */
  getRecentLifecycles(count?: number): EventLifecycle[] {
    if (count) {
      return this.lifecycleHistory.slice(-count);
    }
    return [...this.lifecycleHistory];
  }

  /**
   * Get performance metrics
   *
   * @returns Performance metrics
   */
  getMetrics(): PerformanceMetrics {
    return this.metricsCalculator.getMetrics(this.lifecycles.size, this.peakQueueLength);
  }

  /**
   * Generate diagnostic report
   *
   * @returns Diagnostic report as string
   */
  generateReport(): string {
    const metrics = this.getMetrics();
    const recent = this.getRecentLifecycles(10);

    let report = "=== Diagnostic Report ===\n\n";
    report += "Performance Metrics:\n";
    report += `  Total Requests: ${metrics.totalRequests}\n`;
    report += `  Successful: ${metrics.successfulRequests} (${(metrics.successRate * 100).toFixed(1)}%)\n`;
    report += `  Failed: ${metrics.failedRequests}\n`;
    report += `  Timeout: ${metrics.timeoutRequests}\n`;
    report += `  Avg Queue Time: ${metrics.avgQueueTime.toFixed(0)}ms\n`;
    report += `  Avg Processing Time: ${metrics.avgProcessingTime.toFixed(0)}ms\n`;
    report += `  Peak Queue Length: ${metrics.peakQueueLength}\n\n`;

    report += "Recent Events:\n";
    recent.forEach((lifecycle) => {
      report += `  ${lifecycle.event} (${lifecycle.requestId}): ${lifecycle.status}`;
      if (lifecycle.duration !== undefined) {
        report += ` (${lifecycle.duration}ms)`;
      }
      report += "\n";
    });

    return report;
  }

  /**
   * Clear all lifecycle data
   */
  clear(): void {
    this.lifecycles.clear();
    this.lifecycleHistory = [];
    this.metricsCalculator.reset();
    this.peakQueueLength = 0;

    this.log("debug", "Diagnostic data cleared");
  }

  /**
   * Log message (if logger is available and meets log level)
   *
   * @param level - Log level
   * @param message - Message
   * @param args - Additional arguments
   */
  private log(
    level: "debug" | "info" | "warn" | "error",
    message: string,
    ...args: unknown[]
  ): void {
    if (!this.logger) return;
    if (!this.config.enabled) return;

    // Check log level
    const levels = ["debug", "info", "warn", "error"];
    const currentLevelIndex = levels.indexOf(this.config.logLevel);
    const messageLevelIndex = levels.indexOf(level);

    if (messageLevelIndex < currentLevelIndex) return;

    this.logger[level](`[DiagnosticLogger] ${message}`, ...args);
  }
}

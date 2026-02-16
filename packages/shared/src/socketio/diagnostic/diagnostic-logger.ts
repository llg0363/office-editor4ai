/**
 * Diagnostic Logger
 *
 * Records complete event lifecycle and performance metrics
 *
 * @module shared/socketio/diagnostic/diagnostic-logger
 */

import type { EventLifecycle, DiagnosticConfig, PerformanceMetrics } from "./types";
import { PerformanceMetricsCalculator } from "./performance-metrics";
import type { BaseRequest } from "../../socketio-types";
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
      storePayload: config?.storePayload ?? true,
      maxPayloadSize: config?.maxPayloadSize ?? 5120,
      persistToStorage: config?.persistToStorage ?? true,
      maxPersistRecords: config?.maxPersistRecords ?? 100,
      storageKey: config?.storageKey ?? "call-records",
    };
    this.logger = logger;
    this.metricsCalculator = new PerformanceMetricsCalculator();

    if (this.config.persistToStorage) {
      this.loadFromStorage();
    }

    this.log("debug", "DiagnosticLogger initialized", this.config);
  }

  logEventReceived(requestId: string, event: string, data: BaseRequest): void {
    if (!this.config.enabled) return;

    const lifecycle: EventLifecycle = {
      requestId,
      event,
      receivedAt: Date.now(),
      status: "pending",
    };

    if (this.config.storePayload) {
      lifecycle.requestPayload = this.truncatePayload(data);
    }

    this.lifecycles.set(requestId, lifecycle);
    this.log("debug", `Event received: ${event} (requestId: ${requestId})`);
  }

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

    if (queueLength > this.peakQueueLength) {
      this.peakQueueLength = queueLength;
    }

    const queueWait = lifecycle.queuedAt - lifecycle.receivedAt;
    this.log(
      "debug",
      `Request enqueued: ${requestId} (position: ${position}, queueLength: ${queueLength}, wait: ${queueWait}ms)`
    );
  }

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

  logCompleted(requestId: string, success: boolean, error?: Error, responseData?: unknown): void {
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

    if (this.config.storePayload && responseData !== undefined) {
      lifecycle.responsePayload = this.truncatePayload(responseData);
    }

    const queueTime =
      lifecycle.queuedAt && lifecycle.processingStartedAt
        ? lifecycle.processingStartedAt - lifecycle.queuedAt
        : undefined;

    const processingTime =
      lifecycle.processingStartedAt && lifecycle.completedAt
        ? lifecycle.completedAt - lifecycle.processingStartedAt
        : undefined;

    this.metricsCalculator.record(lifecycle.status, queueTime, processingTime);

    this.lifecycleHistory.push(lifecycle);
    if (this.lifecycleHistory.length > this.config.maxLifecycleHistory) {
      this.lifecycleHistory.shift();
    }

    this.lifecycles.delete(requestId);

    if (this.config.persistToStorage) {
      this.persistToStorage();
    }

    this.log(
      success ? "debug" : "error",
      `Request completed: ${requestId} (success: ${success}, status: ${lifecycle.status}, duration: ${lifecycle.duration}ms)`
    );
  }

  getLifecycle(requestId: string): EventLifecycle | undefined {
    return this.lifecycles.get(requestId);
  }

  getRecentLifecycles(count?: number): EventLifecycle[] {
    if (count) {
      return this.lifecycleHistory.slice(-count);
    }
    return [...this.lifecycleHistory];
  }

  getMetrics(): PerformanceMetrics {
    return this.metricsCalculator.getMetrics(this.lifecycles.size, this.peakQueueLength);
  }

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

  exportRecords(): string {
    return JSON.stringify(this.lifecycleHistory, null, 2);
  }

  clear(): void {
    this.lifecycles.clear();
    this.lifecycleHistory = [];
    this.metricsCalculator.reset();
    this.peakQueueLength = 0;

    if (this.config.persistToStorage) {
      try {
        localStorage.removeItem(this.config.storageKey);
      } catch {
        // Ignore storage errors during clear
      }
    }

    this.log("debug", "Diagnostic data cleared");
  }

  private truncatePayload(data: unknown): unknown {
    try {
      const json = JSON.stringify(data);
      if (json.length > this.config.maxPayloadSize) {
        return {
          __truncated: true,
          __originalSize: json.length,
          __preview: json.slice(0, this.config.maxPayloadSize),
        };
      }
      return data;
    } catch {
      return { __truncated: true, __originalSize: -1, __preview: "[unserializable]" };
    }
  }

  private persistToStorage(): void {
    try {
      const records = this.lifecycleHistory.slice(-this.config.maxPersistRecords);
      localStorage.setItem(this.config.storageKey, JSON.stringify(records));
    } catch (e) {
      this.log("warn", "Failed to persist records to localStorage", e);
    }
  }

  private loadFromStorage(): void {
    try {
      const data = localStorage.getItem(this.config.storageKey);
      if (data) {
        const records: EventLifecycle[] = JSON.parse(data);
        this.lifecycleHistory = records;
        this.log("debug", `Loaded ${records.length} records from localStorage`);
      }
    } catch (e) {
      this.log("warn", "Failed to load records from localStorage", e);
    }
  }

  private log(
    level: "debug" | "info" | "warn" | "error",
    message: string,
    ...args: unknown[]
  ): void {
    if (!this.logger) return;
    if (!this.config.enabled) return;

    const levels = ["debug", "info", "warn", "error"];
    const currentLevelIndex = levels.indexOf(this.config.logLevel);
    const messageLevelIndex = levels.indexOf(level);

    if (messageLevelIndex < currentLevelIndex) return;

    this.logger[level](`[DiagnosticLogger] ${message}`, ...args);
  }
}

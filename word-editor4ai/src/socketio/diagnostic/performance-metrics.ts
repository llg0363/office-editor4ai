/**
 * Performance Metrics Calculator
 *
 * Calculates performance metrics from lifecycle data
 *
 * @module socketio/diagnostic/performance-metrics
 */

import type { PerformanceMetrics, LifecycleStatus } from "./types";

/**
 * Calculates performance metrics from lifecycle histories
 */
export class PerformanceMetricsCalculator {
  private totalRequests: number = 0;
  private successfulRequests: number = 0;
  private failedRequests: number = 0;
  private timeoutRequests: number = 0;

  private queueTimes: number[] = [];
  private processingTimes: number[] = [];

  /**
   * Record a request lifecycle completion
   *
   * @param status - Request status
   * @param queueTime - Time spent in queue (ms)
   * @param processingTime - Time spent processing (ms)
   */
  record(status: LifecycleStatus, queueTime?: number, processingTime?: number): void {
    this.totalRequests++;

    switch (status) {
      case "completed":
        this.successfulRequests++;
        break;
      case "failed":
        this.failedRequests++;
        break;
      case "timeout":
        this.timeoutRequests++;
        break;
    }

    if (queueTime !== undefined) {
      this.queueTimes.push(queueTime);
    }

    if (processingTime !== undefined) {
      this.processingTimes.push(processingTime);
    }
  }

  /**
   * Calculate average of an array
   *
   * @param values - Array of values
   * @returns Average value
   */
  private average(values: number[]): number {
    if (values.length === 0) return 0;
    return values.reduce((sum, value) => sum + value, 0) / values.length;
  }

  /**
   * Get current metrics
   *
   * @param currentQueueLength - Current queue length
   * @param peakQueueLength - Peak queue length
   * @returns Performance metrics
   */
  getMetrics(currentQueueLength: number, peakQueueLength: number): PerformanceMetrics {
    return {
      totalRequests: this.totalRequests,
      successfulRequests: this.successfulRequests,
      failedRequests: this.failedRequests,
      timeoutRequests: this.timeoutRequests,
      avgQueueTime: this.average(this.queueTimes),
      avgProcessingTime: this.average(this.processingTimes),
      currentQueueLength,
      peakQueueLength,
      successRate: this.totalRequests > 0 ? this.successfulRequests / this.totalRequests : 0,
    };
  }

  /**
   * Reset all metrics
   */
  reset(): void {
    this.totalRequests = 0;
    this.successfulRequests = 0;
    this.failedRequests = 0;
    this.timeoutRequests = 0;
    this.queueTimes = [];
    this.processingTimes = [];
  }
}

/**
 * PerformanceMetricsCalculator unit tests
 *
 * 测试性能指标计算器的核心功能。
 */

import { describe, it, expect, beforeEach } from 'vitest';
import { PerformanceMetricsCalculator } from '@/socketio/diagnostic/performance-metrics';

describe('PerformanceMetricsCalculator', () => {
  let calculator: PerformanceMetricsCalculator;

  beforeEach(() => {
    calculator = new PerformanceMetricsCalculator();
  });

  describe('record', () => {
    it('should record completed request', () => {
      calculator.record('completed', 100, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(1);
      expect(metrics.successfulRequests).toBe(1);
      expect(metrics.failedRequests).toBe(0);
      expect(metrics.timeoutRequests).toBe(0);
    });

    it('should record failed request', () => {
      calculator.record('failed', 100, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(1);
      expect(metrics.successfulRequests).toBe(0);
      expect(metrics.failedRequests).toBe(1);
      expect(metrics.timeoutRequests).toBe(0);
    });

    it('should record timeout request', () => {
      calculator.record('timeout', 100, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(1);
      expect(metrics.successfulRequests).toBe(0);
      expect(metrics.failedRequests).toBe(0);
      expect(metrics.timeoutRequests).toBe(1);
    });

    it('should record multiple requests', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 150, 250);
      calculator.record('failed', 120, 180);
      calculator.record('timeout', 80, 0);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(4);
      expect(metrics.successfulRequests).toBe(2);
      expect(metrics.failedRequests).toBe(1);
      expect(metrics.timeoutRequests).toBe(1);
    });

    it('should record queue time', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 150, 250);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(125); // (100 + 150) / 2
    });

    it('should record processing time', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 150, 250);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgProcessingTime).toBe(225); // (200 + 250) / 2
    });

    it('should handle undefined queue time', () => {
      calculator.record('completed', undefined, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(0);
    });

    it('should handle undefined processing time', () => {
      calculator.record('completed', 100, undefined);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgProcessingTime).toBe(0);
    });

    it('should handle undefined both times', () => {
      calculator.record('completed', undefined, undefined);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(0);
      expect(metrics.avgProcessingTime).toBe(0);
    });
  });

  describe('getMetrics', () => {
    it('should return zero metrics for new calculator', () => {
      const metrics = calculator.getMetrics(0, 0);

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

    it('should calculate correct average queue time', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 200, 300);
      calculator.record('completed', 300, 400);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(200); // (100 + 200 + 300) / 3
    });

    it('should calculate correct average processing time', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 200, 400);
      calculator.record('completed', 300, 600);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgProcessingTime).toBe(400); // (200 + 400 + 600) / 3
    });

    it('should calculate success rate correctly', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 100, 200);
      calculator.record('failed', 100, 200);
      calculator.record('timeout', 100, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.successRate).toBe(0.5); // 2/4 = 0.5
    });

    it('should return 100% success rate when all requests succeed', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 100, 200);
      calculator.record('completed', 100, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.successRate).toBe(1);
    });

    it('should return 0% success rate when no requests succeed', () => {
      calculator.record('failed', 100, 200);
      calculator.record('timeout', 100, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.successRate).toBe(0);
    });

    it('should return current queue length', () => {
      const metrics = calculator.getMetrics(5, 10);

      expect(metrics.currentQueueLength).toBe(5);
    });

    it('should return peak queue length', () => {
      const metrics = calculator.getMetrics(5, 15);

      expect(metrics.peakQueueLength).toBe(15);
    });

    it('should handle mixed status requests', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 100, 200);
      calculator.record('completed', 100, 200);
      calculator.record('failed', 100, 200);
      calculator.record('failed', 100, 200);
      calculator.record('timeout', 100, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(6);
      expect(metrics.successfulRequests).toBe(3);
      expect(metrics.failedRequests).toBe(2);
      expect(metrics.timeoutRequests).toBe(1);
      expect(metrics.successRate).toBe(0.5);
    });
  });

  describe('reset', () => {
    it('should reset all metrics', () => {
      // Record some data
      calculator.record('completed', 100, 200);
      calculator.record('failed', 150, 250);
      calculator.record('timeout', 80, 0);

      // Reset
      calculator.reset();

      // Verify all metrics are zero
      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(0);
      expect(metrics.successfulRequests).toBe(0);
      expect(metrics.failedRequests).toBe(0);
      expect(metrics.timeoutRequests).toBe(0);
      expect(metrics.avgQueueTime).toBe(0);
      expect(metrics.avgProcessingTime).toBe(0);
      expect(metrics.successRate).toBe(0);
    });

    it('should allow recording after reset', () => {
      // Record and reset
      calculator.record('completed', 100, 200);
      calculator.reset();

      // Record new data
      calculator.record('completed', 150, 250);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(1);
      expect(metrics.successfulRequests).toBe(1);
      expect(metrics.avgQueueTime).toBe(150);
      expect(metrics.avgProcessingTime).toBe(250);
    });

    it('should clear queue times array', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 200, 300);
      calculator.reset();

      calculator.record('completed', 50, 150);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(50); // Only the new request
    });

    it('should clear processing times array', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 200, 300);
      calculator.reset();

      calculator.record('completed', 100, 150);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgProcessingTime).toBe(150); // Only the new request
    });
  });

  describe('edge cases', () => {
    it('should handle empty queue times', () => {
      calculator.record('completed', undefined, 200);
      calculator.record('completed', undefined, 300);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(0);
      expect(metrics.avgProcessingTime).toBe(250);
    });

    it('should handle empty processing times', () => {
      calculator.record('completed', 100, undefined);
      calculator.record('completed', 200, undefined);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(150);
      expect(metrics.avgProcessingTime).toBe(0);
    });

    it('should handle zero times', () => {
      calculator.record('completed', 0, 0);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(0);
      expect(metrics.avgProcessingTime).toBe(0);
    });

    it('should handle very large times', () => {
      calculator.record('completed', 999999, 999999);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(999999);
      expect(metrics.avgProcessingTime).toBe(999999);
    });

    it('should handle negative times', () => {
      calculator.record('completed', -100, -200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(-100);
      expect(metrics.avgProcessingTime).toBe(-200);
    });

    it('should handle many requests', () => {
      for (let i = 0; i < 1000; i++) {
        calculator.record('completed', i, i * 2);
      }

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(1000);
      expect(metrics.successfulRequests).toBe(1000);
      expect(metrics.avgQueueTime).toBe(499.5); // (0 + 1 + ... + 999) / 1000
      expect(metrics.avgProcessingTime).toBe(999); // (0 + 2 + ... + 1998) / 1000
    });

    it('should handle only successful requests', () => {
      for (let i = 0; i < 10; i++) {
        calculator.record('completed', 100, 200);
      }

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(10);
      expect(metrics.successfulRequests).toBe(10);
      expect(metrics.failedRequests).toBe(0);
      expect(metrics.timeoutRequests).toBe(0);
      expect(metrics.successRate).toBe(1);
    });

    it('should handle only failed requests', () => {
      for (let i = 0; i < 10; i++) {
        calculator.record('failed', 100, 200);
      }

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(10);
      expect(metrics.successfulRequests).toBe(0);
      expect(metrics.failedRequests).toBe(10);
      expect(metrics.timeoutRequests).toBe(0);
      expect(metrics.successRate).toBe(0);
    });

    it('should handle only timeout requests', () => {
      for (let i = 0; i < 10; i++) {
        calculator.record('timeout', 100, 200);
      }

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.totalRequests).toBe(10);
      expect(metrics.successfulRequests).toBe(0);
      expect(metrics.failedRequests).toBe(0);
      expect(metrics.timeoutRequests).toBe(10);
      expect(metrics.successRate).toBe(0);
    });
  });

  describe('average calculation', () => {
    it('should calculate average correctly for single value', () => {
      calculator.record('completed', 100, 200);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(100);
      expect(metrics.avgProcessingTime).toBe(200);
    });

    it('should calculate average correctly for two values', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 200, 400);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(150);
      expect(metrics.avgProcessingTime).toBe(300);
    });

    it('should calculate average correctly for three values', () => {
      calculator.record('completed', 100, 200);
      calculator.record('completed', 200, 400);
      calculator.record('completed', 300, 600);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(200);
      expect(metrics.avgProcessingTime).toBe(400);
    });

    it('should return 0 for average when no values', () => {
      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBe(0);
      expect(metrics.avgProcessingTime).toBe(0);
    });

    it('should calculate average with decimal values', () => {
      calculator.record('completed', 100.5, 200.7);
      calculator.record('completed', 200.3, 400.9);

      const metrics = calculator.getMetrics(0, 0);

      expect(metrics.avgQueueTime).toBeCloseTo(150.4, 1);
      expect(metrics.avgProcessingTime).toBeCloseTo(300.8, 1);
    });
  });
});

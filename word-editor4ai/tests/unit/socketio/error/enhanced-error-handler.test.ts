/**
 * EnhancedErrorHandler unit tests
 *
 * 测试增强错误处理器的核心功能。
 */

import { describe, it, expect, beforeEach, vi } from 'vitest';
import { EnhancedErrorHandler } from '@/socketio/error/enhanced-error-handler';
import { DiagnosticLogger } from '@/socketio/diagnostic';
import type { BaseResponse } from '@office4ai/shared';

describe('EnhancedErrorHandler', () => {
  let handler: EnhancedErrorHandler;
  let mockLogger: any;
  let mockDiagnosticLogger: DiagnosticLogger;

  beforeEach(() => {
    mockLogger = {
      debug: vi.fn(),
      info: vi.fn(),
      warn: vi.fn(),
      error: vi.fn(),
    };
    mockDiagnosticLogger = new DiagnosticLogger({}, mockLogger);
    handler = new EnhancedErrorHandler(mockLogger, mockDiagnosticLogger);
  });

  describe('handleError', () => {
    it('should classify error and get error code', () => {
      const timeoutError = new Error('Request timeout');
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: timeoutError,
        },
        callback
      );

      expect(callback).toHaveBeenCalledTimes(1);
      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.success).toBe(false);
      expect(response.error?.code).toBe('1002'); // TIMEOUT
      expect(response.error?.details?.type).toBe('timeout');
    });

    it('should create error response with correct format', () => {
      const error = new Error('Validation failed');
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response).toMatchObject({
        requestId: 'req1',
        success: false,
        error: expect.objectContaining({
          code: '4000',
          message: 'Validation failed',
          details: expect.objectContaining({
            type: 'validation',
            event: 'test:event',
          }),
        }),
        timestamp: expect.any(Number),
      });
    });

    it('should always call callback', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Test error'),
        },
        callback
      );

      expect(callback).toHaveBeenCalledTimes(1);
    });

    it('should handle callback throwing error gracefully', () => {
      const callbackError = new Error('Callback failed');
      const callback = vi.fn(() => {
        throw callbackError;
      });

      expect(() => {
        handler.handleError(
          {
            requestId: 'req1',
            event: 'test:event',
            error: new Error('Original error'),
          },
          callback
        );
      }).not.toThrow();

      // Original callback should be called
      expect(callback).toHaveBeenCalled();

      // Error should be logged
      expect(mockLogger.error).toHaveBeenCalledWith(
        '[EnhancedErrorHandler] Callback execution failed for req1:',
        callbackError
      );
    });

    it('should log to diagnostic logger', () => {
      const callback = vi.fn();
      const error = new Error('Test error');

      // First create a lifecycle by logging event received and processing started
      mockDiagnosticLogger.logEventReceived('req1', 'test:event', {
        requestId: 'req1',
        timestamp: Date.now(),
      });
      mockDiagnosticLogger.logProcessingStarted('req1');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      // Check that diagnostic logger recorded the completion
      const recentLifecycles = mockDiagnosticLogger.getRecentLifecycles(1);
      expect(recentLifecycles).toHaveLength(1);
      expect(recentLifecycles[0].requestId).toBe('req1');
      expect(recentLifecycles[0].status).toBe('failed');
    });

    it('should log error message', () => {
      const callback = vi.fn();
      const error = new Error('Test error');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      expect(mockLogger.error).toHaveBeenCalledWith(
        '[EnhancedErrorHandler] Error in test:event (req1):',
        expect.objectContaining({
          errorType: 'unknown',
          errorCode: '1000',
          message: 'Test error',
        })
      );
    });

    it('should extract error message from Error object', () => {
      const error = new Error('Specific error message');
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe('Specific error message');
    });

    it('should convert non-Error objects to string', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: 'string error',
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe('string error');
    });

    it('should handle null error', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: null,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe('null');
    });

    it('should handle undefined error', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: undefined,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe('undefined');
    });

    it('should include additionalInfo in response details', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Test error'),
          additionalInfo: {
            customField: 'custom value',
            retryCount: 3,
          },
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.details).toMatchObject({
        customField: 'custom value',
        retryCount: 3,
      });
    });

    it('should include stack in response details if provided', () => {
      const error = new Error('Test error');
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
          stack: error.stack,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.details?.stack).toBe(error.stack);
    });

    it('should not include stack if not provided', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Test error'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.details?.stack).toBeUndefined();
    });

    it('should log error for timeout errors', () => {
      const callback = vi.fn();
      const timeoutError = new Error('Request timeout');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: timeoutError,
        },
        callback
      );

      expect(mockLogger.error).toHaveBeenCalledWith(
        '[EnhancedErrorHandler] Error in test:event (req1):',
        expect.objectContaining({
          errorType: 'timeout',
          errorCode: '1002',
        })
      );
    });

    it('should log error for validation errors', () => {
      const callback = vi.fn();
      const validationError = new Error('Invalid input');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: validationError,
        },
        callback
      );

      expect(mockLogger.error).toHaveBeenCalledWith(
        '[EnhancedErrorHandler] Error in test:event (req1):',
        expect.objectContaining({
          errorType: 'validation',
          errorCode: '4000',
        })
      );
    });

    it('should log error for office API errors', () => {
      const callback = vi.fn();
      const officeApiError = new Error('Document not found');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: officeApiError,
        },
        callback
      );

      expect(mockLogger.error).toHaveBeenCalledWith(
        '[EnhancedErrorHandler] Error in test:event (req1):',
        expect.objectContaining({
          errorType: 'office_api',
          errorCode: '3000',
        })
      );
    });

    it('should log error for network errors', () => {
      const callback = vi.fn();
      const networkError = new Error('Connection refused');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: networkError,
        },
        callback
      );

      expect(mockLogger.error).toHaveBeenCalledWith(
        '[EnhancedErrorHandler] Error in test:event (req1):',
        expect.objectContaining({
          errorType: 'network',
          errorCode: '1000',
        })
      );
    });
  });

  describe('integration with ErrorClassifier', () => {
    it('should use ErrorClassifier to determine error type', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Request timeout'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.details?.type).toBe('timeout');
    });

    it('should use ErrorClassifier to get error code', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Validation failed'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.code).toBe('4000');
    });
  });

  describe('integration with DiagnosticLogger', () => {
    it('should log completed request to diagnostic logger', () => {
      const callback = vi.fn();
      const error = new Error('Test error');

      // Log event received first
      mockDiagnosticLogger.logEventReceived('req1', 'test:event', {
        requestId: 'req1',
        documentUri: 'file:///test.docx',
        timestamp: Date.now(),
      });

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      const metrics = mockDiagnosticLogger.getMetrics();
      expect(metrics.totalRequests).toBe(1);
      expect(metrics.failedRequests).toBe(1);
    });

    it('should preserve error information in lifecycle', () => {
      const callback = vi.fn();
      const error = new Error('Test error');

      mockDiagnosticLogger.logEventReceived('req1', 'test:event', {
        requestId: 'req1',
        documentUri: 'file:///test.docx',
        timestamp: Date.now(),
      });

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      const lifecycle = mockDiagnosticLogger.getRecentLifecycles(1)[0];
      expect(lifecycle.error).toBeDefined();
      expect(lifecycle.error?.message).toBe('Test error');
      expect(lifecycle.status).toBe('failed');
    });

    it('should work without diagnostic logger', () => {
      const handlerWithoutDiagnostic = new EnhancedErrorHandler(mockLogger, undefined);
      const callback = vi.fn();

      expect(() => {
        handlerWithoutDiagnostic.handleError(
          {
            requestId: 'req1',
            event: 'test:event',
            error: new Error('Test error'),
          },
          callback
        );
      }).not.toThrow();

      expect(callback).toHaveBeenCalled();
    });

    it('should not log to diagnostic logger if not provided', () => {
      const handlerWithoutDiagnostic = new EnhancedErrorHandler(mockLogger, undefined);
      const callback = vi.fn();

      handlerWithoutDiagnostic.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Test error'),
        },
        callback
      );

      // Should not throw even though diagnostic logger is undefined
      expect(callback).toHaveBeenCalled();
    });
  });

  describe('error response format', () => {
    it('should include requestId in response', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'test-request-id',
          event: 'test:event',
          error: new Error('Test'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.requestId).toBe('test-request-id');
    });

    it('should set success to false', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Test'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.success).toBe(false);
    });

    it('should include timestamp', () => {
      const beforeTime = Date.now();
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Test'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.timestamp).toBeGreaterThanOrEqual(beforeTime);
      expect(response.timestamp).toBeLessThanOrEqual(Date.now());
    });

    it('should include error code', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Request timeout'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.code).toBe('1002');
    });

    it('should include error message', () => {
      const callback = vi.fn();
      const errorMessage = 'Custom error message';

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error(errorMessage),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe(errorMessage);
    });

    it('should include error type in details', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Request timeout'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.details?.type).toBe('timeout');
    });

    it('should include event name in details', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'custom:event',
          error: new Error('Test'),
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.details?.event).toBe('custom:event');
    });
  });

  describe('edge cases', () => {
    it('should handle error object with empty message', () => {
      const callback = vi.fn();
      const error = new Error('');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe('');
      expect(callback).toHaveBeenCalled();
    });

    it('should handle error object without message property', () => {
      const callback = vi.fn();
      const error = {} as unknown;

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      expect(callback).toHaveBeenCalled();
      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe('[object Object]');
    });

    it('should handle number as error', () => {
      const callback = vi.fn();

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: 12345,
        },
        callback
      );

      expect(callback).toHaveBeenCalled();
      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe('12345');
    });

    it('should handle object as error', () => {
      const callback = vi.fn();
      const error = { customError: true, message: 'Custom error' };

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      expect(callback).toHaveBeenCalled();
      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe('[object Object]');
    });

    it('should handle callback that returns value', () => {
      const callback = vi.fn(() => 'callback result');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: new Error('Test'),
        },
        callback
      );

      expect(callback).toHaveBeenCalled();
      // handleError doesn't care about callback return value
      // Just verify callback was called with correct arguments
      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.requestId).toBe('req1');
      expect(response.success).toBe(false);
    });

    it('should handle synchronous callback errors', () => {
      const callback = vi.fn(() => {
        throw new Error('Sync callback error');
      });

      expect(() => {
        handler.handleError(
          {
            requestId: 'req1',
            event: 'test:event',
            error: new Error('Original error'),
          },
          callback
        );
      }).not.toThrow();

      expect(callback).toHaveBeenCalled();
    });

    it('should handle errors with special characters in message', () => {
      const callback = vi.fn();
      const error = new Error('Error with special chars: \n\t\r<>\"\'');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toContain('special chars');
    });

    it('should handle very long error messages', () => {
      const callback = vi.fn();
      const longMessage = 'A'.repeat(10000);
      const error = new Error(longMessage);

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.message).toBe(longMessage);
    });
  });

  describe('initialization', () => {
    it('should log initialization message', () => {
      expect(mockLogger.debug).toHaveBeenCalledWith('[EnhancedErrorHandler] Initialized');
    });

    it('should work without logger', () => {
      expect(() => {
        new EnhancedErrorHandler(undefined, undefined);
      }).not.toThrow();
    });

    it('should work with diagnostic logger only', () => {
      expect(() => {
        new EnhancedErrorHandler(undefined, mockDiagnosticLogger);
      }).not.toThrow();
    });

    it('should initialize ErrorClassifier', () => {
      // Handler should be able to classify errors
      const callback = vi.fn();
      const timeoutError = new Error('Request timeout');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'test:event',
          error: timeoutError,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.details?.type).toBe('timeout');
      expect(response.error?.code).toBe('1002');
    });
  });

  describe('real-world error scenarios', () => {
    it('should handle Office.js API errors', () => {
      const callback = vi.fn();
      const officeError = new Error('Document context sync failed');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'word:get:content',
          error: officeError,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.code).toBe('3000'); // OFFICE_API
      expect(response.error?.details?.type).toBe('office_api');
    });

    it('should handle validation errors', () => {
      const callback = vi.fn();
      const validationError = new Error('Missing required field: text');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'word:insert:text',
          error: validationError,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.code).toBe('4000'); // VALIDATION_ERROR
      expect(response.error?.details?.type).toBe('validation');
    });

    it('should handle timeout errors', () => {
      const callback = vi.fn();
      const timeoutError = new Error('Word.run timed out after 30000ms');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'word:get:content',
          error: timeoutError,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.code).toBe('1002'); // TIMEOUT
      expect(response.error?.details?.type).toBe('timeout');
    });

    it('should handle network errors', () => {
      const callback = vi.fn();
      const networkError = new Error('Socket disconnected');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'word:get:content',
          error: networkError,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.code).toBe('1000'); // UNKNOWN_ERROR (network maps to 1000)
      expect(response.error?.details?.type).toBe('network');
    });

    it('should handle unknown errors', () => {
      const callback = vi.fn();
      const unknownError = new Error('Something went wrong');

      handler.handleError(
        {
          requestId: 'req1',
          event: 'word:get:content',
          error: unknownError,
        },
        callback
      );

      const response = callback.mock.calls[0][0] as BaseResponse;
      expect(response.error?.code).toBe('1000'); // UNKNOWN_ERROR
      expect(response.error?.details?.type).toBe('unknown');
    });
  });
});

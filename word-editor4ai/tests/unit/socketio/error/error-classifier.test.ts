/**
 * ErrorClassifier unit tests
 *
 * 测试错误分类器的核心功能。
 */

import { describe, it, expect, beforeEach } from 'vitest';
import { ErrorClassifier, ErrorType } from '@/socketio/error/error-classifier';

describe('ErrorClassifier', () => {
  let classifier: ErrorClassifier;

  beforeEach(() => {
    classifier = new ErrorClassifier();
  });

  describe('classify - timeout errors', () => {
    it('should classify error with "timeout" keyword', () => {
      const error = new Error('Request timeout');

      expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
    });

    it('should classify error with "timed out" keyword', () => {
      const error = new Error('Request timed out');

      expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
    });

    it('should classify error with "time out" keyword', () => {
      const error = new Error('Operation did time out');

      expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
    });

    it('should be case insensitive for timeout', () => {
      const error = new Error('TIMEOUT ERROR');

      expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
    });

    it('should classify timeout with mixed case', () => {
      const error = new Error('Request Timed Out');

      expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
    });
  });

  describe('classify - validation errors', () => {
    it('should classify error with "validation" keyword', () => {
      const error = new Error('Validation failed');

      expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
    });

    it('should classify error with "invalid" keyword', () => {
      const error = new Error('Invalid input data');

      expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
    });

    it('should classify error with "missing" keyword', () => {
      const error = new Error('Missing required field');

      expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
    });

    it('should classify error with "required" keyword', () => {
      const error = new Error('Field is required');

      expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
    });

    it('should classify error with ValidationError name', () => {
      const error = new Error('Some error');
      error.name = 'ValidationError';

      expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
    });

    it('should be case insensitive for validation', () => {
      const error = new Error('VALIDATION ERROR');

      expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
    });
  });

  describe('classify - Office API errors', () => {
    it('should classify error with "office" keyword', () => {
      const error = new Error('Office API error');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should classify error with "document" keyword', () => {
      const error = new Error('Document not found');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should classify error with "word" keyword', () => {
      const error = new Error('Word application error');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should classify error with "excel" keyword', () => {
      const error = new Error('Excel API failed');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should classify error with "powerpoint" keyword', () => {
      const error = new Error('PowerPoint error');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should classify error with "api" keyword', () => {
      const error = new Error('API call failed');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should classify error with "context" keyword', () => {
      const error = new Error('Context sync failed');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should classify error with "sync" keyword', () => {
      const error = new Error('Sync operation failed');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should be case insensitive for office API', () => {
      const error = new Error('DOCUMENT ERROR');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });
  });

  describe('classify - network errors', () => {
    it('should classify error with "network" keyword', () => {
      const error = new Error('Network error');

      expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
    });

    it('should classify error with "connection" keyword', () => {
      const error = new Error('Connection refused');

      expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
    });

    it('should classify error with "socket" keyword', () => {
      const error = new Error('Socket disconnected');

      expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
    });

    it('should classify error with "disconnect" keyword', () => {
      const error = new Error('Client disconnected');

      expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
    });

    it('should classify error with "econnrefused" keyword', () => {
      const error = new Error('ECONNREFUSED');

      expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
    });

    it('should classify error with "enotfound" keyword', () => {
      const error = new Error('ENOTFOUND');

      expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
    });

    it('should be case insensitive for network', () => {
      const error = new Error('NETWORK ERROR');

      expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
    });
  });

  describe('classify - unknown errors', () => {
    it('should classify unknown error as UNKNOWN', () => {
      const error = new Error('Some unknown error');

      expect(classifier.classify(error)).toBe(ErrorType.UNKNOWN);
    });

    it('should classify error without keywords as UNKNOWN', () => {
      const error = new Error('Something went wrong');

      expect(classifier.classify(error)).toBe(ErrorType.UNKNOWN);
    });

    it('should classify empty error message as UNKNOWN', () => {
      const error = new Error('');

      expect(classifier.classify(error)).toBe(ErrorType.UNKNOWN);
    });
  });

  describe('classify - edge cases', () => {
    it('should handle non-Error objects (string)', () => {
      expect(classifier.classify('string error')).toBe(ErrorType.UNKNOWN);
    });

    it('should handle non-Error objects (number)', () => {
      expect(classifier.classify(12345)).toBe(ErrorType.UNKNOWN);
    });

    it('should handle null', () => {
      expect(classifier.classify(null)).toBe(ErrorType.UNKNOWN);
    });

    it('should handle undefined', () => {
      expect(classifier.classify(undefined)).toBe(ErrorType.UNKNOWN);
    });

    it('should handle plain object', () => {
      expect(classifier.classify({ message: 'error' })).toBe(ErrorType.UNKNOWN);
    });

    it('should prioritize timeout over other types', () => {
      const error = new Error('Connection timeout');

      expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
    });

    it('should prioritize validation over office API', () => {
      const error = new Error('Document validation failed');

      expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
    });

    it('should prioritize validation over network', () => {
      const error = new Error('Network validation failed');

      expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
    });

    it('should prioritize office API over network', () => {
      const error = new Error('Document connection error');

      expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
    });

    it('should handle error with multiple keywords from same category', () => {
      const error = new Error('Request timeout - operation timed out');

      expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
    });
  });

  describe('getErrorCode', () => {
    it('should return "1002" for TIMEOUT', () => {
      expect(classifier.getErrorCode(ErrorType.TIMEOUT)).toBe('1002');
    });

    it('should return "4000" for VALIDATION', () => {
      expect(classifier.getErrorCode(ErrorType.VALIDATION)).toBe('4000');
    });

    it('should return "3000" for OFFICE_API', () => {
      expect(classifier.getErrorCode(ErrorType.OFFICE_API)).toBe('3000');
    });

    it('should return "1000" for NETWORK', () => {
      expect(classifier.getErrorCode(ErrorType.NETWORK)).toBe('1000');
    });

    it('should return "1000" for UNKNOWN', () => {
      expect(classifier.getErrorCode(ErrorType.UNKNOWN)).toBe('1000');
    });
  });

  describe('integration tests', () => {
    it('should classify and get error code for timeout', () => {
      const error = new Error('Request timeout');
      const errorType = classifier.classify(error);
      const errorCode = classifier.getErrorCode(errorType);

      expect(errorType).toBe(ErrorType.TIMEOUT);
      expect(errorCode).toBe('1002');
    });

    it('should classify and get error code for validation', () => {
      const error = new Error('Invalid input');
      const errorType = classifier.classify(error);
      const errorCode = classifier.getErrorCode(errorType);

      expect(errorType).toBe(ErrorType.VALIDATION);
      expect(errorCode).toBe('4000');
    });

    it('should classify and get error code for office API', () => {
      const error = new Error('Document sync failed');
      const errorType = classifier.classify(error);
      const errorCode = classifier.getErrorCode(errorType);

      expect(errorType).toBe(ErrorType.OFFICE_API);
      expect(errorCode).toBe('3000');
    });

    it('should classify and get error code for network', () => {
      const error = new Error('Connection refused');
      const errorType = classifier.classify(error);
      const errorCode = classifier.getErrorCode(errorType);

      expect(errorType).toBe(ErrorType.NETWORK);
      expect(errorCode).toBe('1000');
    });

    it('should classify and get error code for unknown', () => {
      const error = new Error('Something went wrong');
      const errorType = classifier.classify(error);
      const errorCode = classifier.getErrorCode(errorType);

      expect(errorType).toBe(ErrorType.UNKNOWN);
      expect(errorCode).toBe('1000');
    });
  });

  describe('real-world error messages', () => {
    describe('Word API errors', () => {
      it('should classify "Selection is empty" as unknown (no validation keyword)', () => {
        const error = new Error('Selection is empty');
        expect(classifier.classify(error)).toBe(ErrorType.UNKNOWN);
      });

      it('should classify "Document not found" as office API', () => {
        const error = new Error('Document not found');
        expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
      });

      it('should classify "Word context sync failed" as office API', () => {
        const error = new Error('Word context sync failed');
        expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
      });

      it('should classify "Body.getRange failed" as unknown (no office API keyword)', () => {
        const error = new Error('Body.getRange failed');
        expect(classifier.classify(error)).toBe(ErrorType.UNKNOWN);
      });

      it('should classify "Body.getRange API failed" as office API (with "api" keyword)', () => {
        const error = new Error('Body.getRange API failed');
        expect(classifier.classify(error)).toBe(ErrorType.OFFICE_API);
      });
    });

    describe('Socket.IO errors', () => {
      it('should classify "Socket connection timeout" as timeout', () => {
        const error = new Error('Socket connection timeout');
        expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
      });

      it('should classify "Socket disconnected" as network', () => {
        const error = new Error('Socket disconnected');
        expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
      });

      it('should classify "Connection refused" as network', () => {
        const error = new Error('Connection refused');
        expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
      });

      it('should classify "ECONNREFUSED" as network', () => {
        const error = new Error('ECONNREFUSED');
        expect(classifier.classify(error)).toBe(ErrorType.NETWORK);
      });
    });

    describe('Common validation errors', () => {
      it('should classify "Missing required field: text" as validation', () => {
        const error = new Error('Missing required field: text');
        expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
      });

      it('should classify "Invalid documentUri format" as validation', () => {
        const error = new Error('Invalid documentUri format');
        expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
      });

      it('should classify "Validation failed: Invalid options" as validation', () => {
        const error = new Error('Validation failed: Invalid options');
        expect(classifier.classify(error)).toBe(ErrorType.VALIDATION);
      });
    });

    describe('Timeout scenarios', () => {
      it('should classify "Request timeout after 30000ms" as timeout', () => {
        const error = new Error('Request timeout after 30000ms');
        expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
      });

      it('should classify "Operation timed out" as timeout', () => {
        const error = new Error('Operation timed out');
        expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
      });

      it('should classify "Word.run timed out" as timeout', () => {
        const error = new Error('Word.run timed out');
        expect(classifier.classify(error)).toBe(ErrorType.TIMEOUT);
      });
    });
  });
});

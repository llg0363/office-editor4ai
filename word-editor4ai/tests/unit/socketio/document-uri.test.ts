/**
 * Document URI 稳定性管理单元测试
 * Document URI stability management unit tests
 *
 * 测试策略 / Testing Strategy:
 * - 模拟 Word API 行为（fullName 返回值）
 * - 模拟 sessionStorage 行为（可用/不可用）
 * - 验证降级策略的正确性
 * - 验证 URI 格式规范
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

// 由于 getStableDocumentUri 依赖 Word API 和 sessionStorage，
// 我们需要模拟这些全局对象。
// Since getStableDocumentUri depends on Word API and sessionStorage,
// we need to mock these global objects.

// Mock Office.js Word API
// 注意：global.Word 已经在 tests/setup.ts 中定义
// Note: global.Word is already defined in tests/setup.ts
const mockWordRun = vi.fn();
const mockContext = {
  document: {
    load: vi.fn(),
    fullName: '',
  },
  sync: vi.fn(),
};

// Mock sessionStorage
const mockSessionStorage = {
  store: {} as Record<string, string>,
  getItem: vi.fn((key: string) => mockSessionStorage.store[key] || null),
  setItem: vi.fn((key: string, value: string) => {
    mockSessionStorage.store[key] = value;
  }),
  removeItem: vi.fn((key: string) => {
    delete mockSessionStorage.store[key];
  }),
  clear: vi.fn(() => {
    mockSessionStorage.store = {};
  }),
};

// Mock crypto.randomUUID
const mockRandomUUID = vi.fn(() => {
  return '00000000-0000-0000-0000-000000000000';
});

// 使用 vi.stubGlobal 模拟全局对象（crypto 是只读属性）
// 注意：Word 已经通过 vi.mock('office-js') 模拟了，不需要再用 stubGlobal
// Use vi.stubGlobal to mock global objects (crypto is read-only)
// Note: Word is already mocked via vi.mock('office-js'), no need for stubGlobal
vi.stubGlobal('sessionStorage', mockSessionStorage);

vi.stubGlobal('crypto', {
  randomUUID: mockRandomUUID,
});

describe('getStableDocumentUri', () => {
  let originalWordRun: any;

  beforeEach(() => {
    // 保存原始的 Word.run / Save original Word.run
    originalWordRun = (global as any).Word?.run;

    // 清理所有 mock（仅清除调用记录，不清除实现）
    // Clear all mocks (only clears call history, not implementations)
    vi.clearAllMocks();

    // 重置 sessionStorage mock 实现（防止其他测试修改了实现）
    // Reset sessionStorage mock implementation (in case other tests modified it)
    mockSessionStorage.getItem.mockImplementation((key: string) => mockSessionStorage.store[key] || null);
    mockSessionStorage.setItem.mockImplementation((key: string, value: string) => {
      mockSessionStorage.store[key] = value;
    });
    mockSessionStorage.removeItem.mockImplementation((key: string) => {
      delete mockSessionStorage.store[key];
    });
    mockSessionStorage.clear.mockImplementation(() => {
      mockSessionStorage.store = {};
    });

    // 清空 sessionStorage 存储
    // Clear sessionStorage storage
    mockSessionStorage.clear();

    // 重置 Word API mock
    // Reset Word API mock
    mockContext.document.fullName = '';
    mockWordRun.mockImplementation(async (callback: any) => {
      return await callback(mockContext);
    });

    // 覆盖全局 Word.run
    // Override global Word.run
    (global as any).Word.run = mockWordRun;
  });

  afterEach(() => {
    // 恢复原始的 Word.run / Restore original Word.run
    if (originalWordRun) {
      (global as any).Word.run = originalWordRun;
    }

    // 清理 sessionStorage
    // Clear sessionStorage
    mockSessionStorage.clear();
  });

  describe('Word API 可用时 / Word API available', () => {
    it('应返回 file:/// 格式的 URI / Should return file:/// format URI', async () => {
      // 模拟 Word API 返回有效路径
      // Mock Word API returning valid path
      mockContext.document.fullName = '/Users/test/document.docx';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 验证 URI 格式
      // Verify URI format
      expect(uri).toMatch(/^file:\/\//);
      expect(uri).toContain('document.docx');

      // 验证已缓存到 sessionStorage
      // Verify cached to sessionStorage
      const cached = mockSessionStorage.store['office4ai:documentUri'];
      expect(cached).toBeDefined();
      const parsedCache = JSON.parse(cached);
      expect(parsedCache.uri).toBe(uri);
      expect(parsedCache.source).toBe('file');
    });

    it('应正确编码特殊字符 / Should encode special characters correctly', async () => {
      // 模拟包含特殊字符的文件名
      // Mock filename with special characters
      mockContext.document.fullName = '/Users/test/测试文档.docx';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 验证 URI 包含编码的字符
      // Verify URI contains encoded characters
      expect(uri).toMatch(/^file:\/\//);
      expect(uri).toContain('%E6%B5%8B%E8%AF%95'); // UTF-8 编码的"测试"
    });

    it('应缓存到 sessionStorage / Should cache to sessionStorage', async () => {
      mockContext.document.fullName = 'C:\\Users\\test\\doc.docx';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 验证缓存
      // Verify cache
      expect(mockSessionStorage.setItem).toHaveBeenCalled();
      const cached = mockSessionStorage.store['office4ai:documentUri'];
      expect(cached).toBeDefined();

      const parsedCache = JSON.parse(cached);
      expect(parsedCache.uri).toBe(uri);
      expect(parsedCache.source).toBe('file');
      expect(parsedCache.createdAt).toBeGreaterThan(0);
    });
  });

  describe('Word API 不可用时 / Word API unavailable', () => {
    it('应从 sessionStorage 读取缓存 / Should read from sessionStorage cache', async () => {
      // 预设缓存
      // Pre-set cache
      const cachedUri = 'word:session-pre-cached';
      mockSessionStorage.store['office4ai:documentUri'] = JSON.stringify({
        uri: cachedUri,
        source: 'session',
        createdAt: Date.now(),
      });

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 验证返回缓存的 URI
      // Verify cached URI is returned
      expect(uri).toBe(cachedUri);
    });

    it('缓存不存在时应生成新 session URI / Should generate new session URI when cache not exists', async () => {
      // 模拟 Word API 失败（返回空字符串）
      // Mock Word API failure (return empty string)
      mockContext.document.fullName = '';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 验证 URI 格式
      // Verify URI format
      expect(uri).toMatch(/^word:session-/);
      expect(uri).toContain('00000000-0000-0000-0000-000000000000');

      // 验证已缓存
      // Verify cached
      const cached = mockSessionStorage.store['office4ai:documentUri'];
      expect(cached).toBeDefined();
      const parsedCache = JSON.parse(cached);
      expect(parsedCache.uri).toBe(uri);
      expect(parsedCache.source).toBe('session');
    });

    it('生成的 URI 应符合 word:session-{uuid} 格式 / Generated URI should match word:session-{uuid} format', async () => {
      mockContext.document.fullName = '';

      // Mock 不同的 UUID
      // Mock different UUID
      mockRandomUUID.mockReturnValue('abc123-def456-ghi789');

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      expect(uri).toBe('word:session-abc123-def456-ghi789');
    });
  });

  describe('幂等性 / Idempotence', () => {
    it('多次调用应返回相同 URI / Multiple calls should return same URI', async () => {
      // 第一次调用：Word API 可用
      // First call: Word API available
      mockContext.document.fullName = '/Users/test/document.docx';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri1 = await getStableDocumentUri();

      // 第二次调用：应该从缓存读取
      // Second call: should read from cache
      const uri2 = await getStableDocumentUri();

      expect(uri1).toBe(uri2);
    });

    it('sessionStorage 保留时刷新后应返回相同 URI / Should return same URI after refresh when sessionStorage preserved', async () => {
      mockContext.document.fullName = '/Users/test/document.docx';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');

      // 第一次调用
      // First call
      const uri1 = await getStableDocumentUri();
      const cache1 = mockSessionStorage.store['office4ai:documentUri'];

      // 模拟页面刷新：sessionStorage 保留，但 Word API 失败
      // Simulate page refresh: sessionStorage preserved, but Word API fails
      mockContext.document.fullName = ''; // Word API 失败

      // 第二次调用（模拟刷新后）
      // Second call (simulating after refresh)
      const uri2 = await getStableDocumentUri();

      // 应该返回相同的 URI（从缓存读取）
      // Should return same URI (read from cache)
      expect(uri1).toBe(uri2);

      // 缓存应该保持不变
      // Cache should remain unchanged
      const cache2 = mockSessionStorage.store['office4ai:documentUri'];
      expect(cache1).toBe(cache2);
    });
  });

  describe('边界情况 / Edge cases', () => {
    it('fullName 为空字符串时应降级 / Should fallback when fullName is empty string', async () => {
      mockContext.document.fullName = '';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 应生成 session URI
      // Should generate session URI
      expect(uri).toMatch(/^word:session-/);
    });

    it('fullName 仅包含空格时应降级 / Should fallback when fullName contains only spaces', async () => {
      mockContext.document.fullName = '   ';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 应生成 session URI
      // Should generate session URI
      expect(uri).toMatch(/^word:session-/);
    });

    it('fullName 包含前后空格时应正确处理 / Should trim leading/trailing spaces in fullName', async () => {
      mockContext.document.fullName = '  /Users/test/doc.docx  ';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 应正确处理空格
      // Should handle spaces correctly
      expect(uri).toMatch(/^file:\/\//);
      expect(uri).toContain('doc.docx');
    });

    it('sessionStorage 抛异常时应生成新 URI / Should generate new URI when sessionStorage throws', async () => {
      // 模拟 sessionStorage 不可用
      // Mock sessionStorage unavailable
      mockSessionStorage.getItem.mockImplementation(() => {
        throw new Error('sessionStorage not available');
      });
      mockSessionStorage.setItem.mockImplementation(() => {
        throw new Error('sessionStorage not available');
      });

      mockContext.document.fullName = '';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 应成功生成 URI（不抛异常）
      // Should successfully generate URI (no exception)
      expect(uri).toMatch(/^word:session-/);
    });

    it('Word API 抛异常时应降级到 sessionStorage / Should fallback to sessionStorage when Word API throws', async () => {
      // 模拟 Word API 抛出异常
      // Mock Word API throwing exception
      mockWordRun.mockImplementation(() => {
        throw new Error('Word API unavailable');
      });

      // 预设缓存
      // Pre-set cache
      const cachedUri = 'word:session-cached';
      mockSessionStorage.store['office4ai:documentUri'] = JSON.stringify({
        uri: cachedUri,
        source: 'session',
        createdAt: Date.now(),
      });

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 应返回缓存的 URI
      // Should return cached URI
      expect(uri).toBe(cachedUri);
    });

    it('缓存格式无效时应删除并生成新 URI / Should delete and generate new URI when cache format invalid', async () => {
      // 预设无效的缓存格式
      // Pre-set invalid cache format
      mockSessionStorage.store['office4ai:documentUri'] = 'invalid json';

      mockContext.document.fullName = '';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 应生成新的 URI
      // Should generate new URI
      expect(uri).toMatch(/^word:session-/);

      // 旧的缓存应该被删除
      // Old cache should be deleted
      expect(mockSessionStorage.store['office4ai:documentUri']).not.toBe('invalid json');
    });

    it('缓存缺少必需字段时应删除并生成新 URI / Should delete and generate new URI when cache missing required fields', async () => {
      // 预设缺少字段的缓存
      // Pre-set cache missing fields
      mockSessionStorage.store['office4ai:documentUri'] = JSON.stringify({
        uri: 'word:session-incomplete',
        // 缺少 source 字段
        // Missing source field
      });

      mockContext.document.fullName = '';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 应生成新的 URI
      // Should generate new URI
      expect(uri).toMatch(/^word:session-/);
    });

    it('Word API 和 sessionStorage 都失败时应生成新 URI / Should generate new URI when both Word API and sessionStorage fail', async () => {
      // Word API 失败
      // Word API fails
      mockContext.document.fullName = '';

      // sessionStorage 不可用
      // sessionStorage unavailable
      mockSessionStorage.getItem.mockImplementation(() => {
        throw new Error('sessionStorage not available');
      });
      mockSessionStorage.setItem.mockImplementation(() => {
        throw new Error('sessionStorage not available');
      });

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      // 应成功生成 URI（降级到生成新的 session URI）
      // Should successfully generate URI (fallback to generate new session URI)
      expect(uri).toMatch(/^word:session-/);
    });
  });

  describe('URI 格式验证 / URI format validation', () => {
    it('file:/// URI 应正确处理 Windows 路径 / Should handle Windows paths correctly for file:/// URIs', async () => {
      mockContext.document.fullName = 'C:\\Users\\test\\document.docx';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      expect(uri).toMatch(/^file:\/\//);
      expect(uri).toContain('document.docx');
    });

    it('file:/// URI 应正确处理 Unix 路径 / Should handle Unix paths correctly for file:/// URIs', async () => {
      mockContext.document.fullName = '/Users/test/document.docx';

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      expect(uri).toMatch(/^file:\/\//);
      expect(uri).toContain('document.docx');
    });

    it('word:session- URI 应包含有效 UUID / word:session- URI should contain valid UUID', async () => {
      mockContext.document.fullName = '';

      // Mock 真实的 UUID 格式
      // Mock real UUID format
      mockRandomUUID.mockReturnValue('550e8400-e29b-41d4-a716-446655440000');

      const { getStableDocumentUri } = await import('@/socketio/utils/document-uri');
      const uri = await getStableDocumentUri();

      expect(uri).toBe('word:session-550e8400-e29b-41d4-a716-446655440000');

      // 验证 UUID 格式（RFC 4122）
      // Verify UUID format (RFC 4122)
      const uuidMatch = uri.match(/word:session-([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i);
      expect(uuidMatch).toBeTruthy();
    });
  });
});

/**
 * 性能测试注释 / Performance test notes:
 *
 * 以下场景应在集成测试中验证：
 * Following scenarios should be verified in integration tests:
 *
 * 1. Socket.IO 连接握手时 documentUri 正确传递到服务端
 *    Socket.IO connection handshake sends documentUri to server correctly
 *
 * 2. 请求验证通过（新格式 URI 通过 validateRequest）
 *    Request validation passes (new format URI passes validateRequest)
 *
 * 3. 重连后会话恢复（使用相同 documentUri 重连）
 *    Session recovery after reconnection (reconnect with same documentUri)
 *
 * 4. 实际 Word 环境中的 fullName 获取
 *    fullName retrieval in actual Word environment
 */

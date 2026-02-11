/**
 * 文件名: replaceText.test.ts
 * 作者: JQQ
 * 创建日期: 2025/01/13
 * 最后修改日期: 2025/01/13
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: replaceText 工具函数的单元测试
 */

import { describe, it, expect, beforeEach, afterEach, vi } from "vitest";
import { replaceText } from "@/word-tools";

describe("replaceText", () => {
  let originalWordRun: any;

  beforeEach(() => {
    originalWordRun = global.Word?.run;
  });

  afterEach(() => {
    if (originalWordRun) {
      global.Word.run = originalWordRun;
    }
    vi.clearAllMocks();
  });

  /**
   * 创建用于替换操作的模拟上下文
   * Create mock context for replace operations
   */
  function createMockContextForSearch(matchCount: number = 1) {
    const mockSearchResults: any[] = [];
    for (let i = 0; i < matchCount; i++) {
      const mockRange = {
        insertText: vi.fn((_text: string, _insertLocation: string) => mockRange),
        font: {},
      };
      mockSearchResults.push(mockRange);
    }

    const mockSearchResult = {
      items: mockSearchResults,
      load: vi.fn(),
    };

    const mockBody = {
      search: vi.fn((_searchText: string, _options?: any) => mockSearchResult),
    };

    const mockSelection = {
      isEmpty: false,
      insertText: vi.fn(),
      load: vi.fn(),
    };

    const mockContext = {
      document: {
        body: mockBody,
        getSelection: vi.fn().mockReturnValue(mockSelection),
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };

    return { mockContext, mockSearchResult };
  }

  /**
   * 创建用于选区替换的模拟上下文
   * Create mock context for selection replacement
   */
  function createMockContextForSelection() {
    const mockRange = {
      insertText: vi.fn((_text: string, _insertLocation: string) => mockRange),
      font: {},
    };

    const mockSelection = {
      isEmpty: false,
      text: "Selected text",
      insertText: vi.fn((_text: string, _insertLocation: string) => mockRange),
      load: vi.fn().mockResolvedValue(undefined),
    };

    const mockContext = {
      document: {
        getSelection: vi.fn().mockReturnValue(mockSelection),
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };

    return { mockContext, mockSelection };
  }

  describe("基本功能", () => {
    it("应该成功替换单个匹配项", async () => {
      const { mockContext } = createMockContextForSearch(1);
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "旧文本",
          searchOptions: {
            matchCase: false,
            matchWholeWord: false,
          },
        },
        newText: "新文本",
        replaceAll: false,
      });

      expect(result.success).toBe(true);
      expect(result.count).toBe(1);
      expect(mockContext.document.body.search).toHaveBeenCalledWith("旧文本", {
        matchCase: false,
        matchWholeWord: false,
        matchWildcards: false,
      });
    });

    it("应该成功替换所有匹配项", async () => {
      const { mockContext } = createMockContextForSearch(5);
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "test",
          searchOptions: {
            matchCase: false,
            matchWholeWord: false,
          },
        },
        newText: "replaced",
        replaceAll: true,
      });

      expect(result.success).toBe(true);
      expect(result.count).toBe(5);
    });

    it("应该支持区分大小写", async () => {
      const { mockContext } = createMockContextForSearch(1);
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "Test",
          searchOptions: {
            matchCase: true,
            matchWholeWord: false,
          },
        },
        newText: "Replacement",
        replaceAll: true,
      });

      expect(result.success).toBe(true);
      expect(result.count).toBe(1);
      expect(mockContext.document.body.search).toHaveBeenCalledWith("Test", {
        matchCase: true,
        matchWholeWord: false,
        matchWildcards: false,
      });
    });

    it("应该支持全字匹配", async () => {
      const { mockContext } = createMockContextForSearch(1);
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "test",
          searchOptions: {
            matchCase: false,
            matchWholeWord: true,
          },
        },
        newText: "exam",
        replaceAll: true,
      });

      expect(result.success).toBe(true);
      expect(result.count).toBe(1);
      expect(mockContext.document.body.search).toHaveBeenCalledWith("test", {
        matchCase: false,
        matchWholeWord: true,
        matchWildcards: false,
      });
    });

    it("应该处理未找到匹配的情况", async () => {
      const { mockContext, mockSearchResult } = createMockContextForSearch(0);
      mockSearchResult.items = [];
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "不存在的文本xyz123",
          searchOptions: {
            matchCase: false,
            matchWholeWord: false,
          },
        },
        newText: "新文本",
        replaceAll: true,
      });

      expect(result.success).toBe(false);
      expect(result.count).toBe(0);
      expect(result.error).toContain("未找到匹配的文本");
    });

    it("应该替换当前选区", async () => {
      const { mockContext } = createMockContextForSelection();
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "selection",
        },
        newText: "选区新文本",
      });

      expect(result.success).toBe(true);
      expect(result.count).toBe(1);
      expect(mockContext.document.getSelection).toHaveBeenCalled();
    });

    it("应该在替换时应用文本格式", async () => {
      const { mockContext } = createMockContextForSearch(1);
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "test",
          searchOptions: { matchCase: false, matchWholeWord: false },
        },
        newText: "replacement",
        replaceAll: false,
        format: { bold: true, fontSize: 14, color: "#FF0000" },
      });

      expect(result.success).toBe(true);
      expect(result.count).toBe(1);
      // 验证格式已应用到替换后的 range
      const replacedRange = mockContext.document.body.search.mock.results[0].value.items[0];
      expect(replacedRange.font.bold).toBe(true);
      expect(replacedRange.font.size).toBe(14);
      expect(replacedRange.font.color).toBe("#FF0000");
    });
  });

  describe("边界情况", () => {
    it("应该处理空字符串替换文本", async () => {
      const { mockContext } = createMockContextForSearch(1);
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "test",
          searchOptions: {},
        },
        newText: "",
        replaceAll: true,
      });

      expect(result.success).toBe(true);
      expect(result.count).toBe(1);
    });

    it("应该正确处理特殊字符", async () => {
      const { mockContext } = createMockContextForSearch(1);
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "test\\n.*",
          searchOptions: {
            matchWildcards: true,
          },
        },
        newText: "replacement",
        replaceAll: true,
      });

      expect(result.success).toBe(true);
      expect(result.count).toBe(1);
      expect(mockContext.document.body.search).toHaveBeenCalledWith("test\\n.*", {
        matchCase: false,
        matchWholeWord: false,
        matchWildcards: true,
      });
    });
  });

  describe("错误处理", () => {
    it("应该处理空选区的情况", async () => {
      const mockSelection = {
        isEmpty: true,
        text: "",
        insertText: vi.fn(),
        load: vi.fn().mockResolvedValue(undefined),
      };

      const mockContext = {
        document: {
          getSelection: vi.fn().mockReturnValue(mockSelection),
        },
        sync: vi.fn().mockResolvedValue(undefined),
      };

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await replaceText({
        locator: {
          type: "selection",
        },
        newText: "新文本",
      });

      expect(result.success).toBe(false);
      expect(result.count).toBe(0);
      expect(result.error).toContain("没有选中的内容");
    });

    it("应该处理 Office API 错误", async () => {
      const mockContext = {
        document: {
          body: {
            search: vi.fn(),
          },
        },
        sync: vi.fn().mockRejectedValue(new Error("Office API Error")),
      };

      global.Word.run = vi.fn(async (callback) => {
        try {
          return await callback(mockContext);
        } catch (error) {
          throw error;
        }
      });

      const result = await replaceText({
        locator: {
          type: "search",
          searchText: "test",
          searchOptions: {},
        },
        newText: "replacement",
      });

      expect(result.success).toBe(false);
      expect(result.error).toBeDefined();
    });
  });
});

/**
 * 文件名: selectText.test.ts
 * 作者: JQQ
 * 创建日期: 2025/01/20
 * 最后修改日期: 2025/01/20
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: selectText 工具函数的单元测试
 */

import { describe, it, expect, beforeEach, afterEach, vi } from "vitest";
import { selectText } from "@/word-tools";

describe("selectText", () => {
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
   * 创建用于文本选择的模拟上下文
   * Create mock context for text selection operations
   */
  function createMockContextForSelect(matchCount: number = 1, searchText: string = "test") {
    const mockSearchResults: any[] = [];
    for (let i = 0; i < matchCount; i++) {
      const mockRange = {
        text: `${searchText} ${i + 1}`,
        start: i * 10,
        end: (i + 1) * 10,
        select: vi.fn(),
        load: vi.fn(),
      };
      mockSearchResults.push(mockRange);
    }

    const mockSearchResult = {
      items: mockSearchResults,
      load: vi.fn(),
    };

    const mockBody = {
      search: vi.fn((_text: string, _options?: any) => mockSearchResult),
    };

    const mockSelection = {
      type: "Normal",
      text: searchText,
      start: 0,
      end: searchText.length,
      isEmpty: false,
      load: vi.fn(),
    };

    const mockContext = {
      document: {
        body: mockBody,
        getSelection: vi.fn().mockReturnValue(mockSelection),
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };

    return { mockContext, mockSearchResult, mockSelection };
  }

  describe("基本功能", () => {
    it("应该成功选中第一个匹配项", async () => {
      const { mockContext } = createMockContextForSelect(3, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
      });

      expect(result.success).toBe(true);
      expect(result.matchCount).toBe(3);
      expect(result.selectedIndex).toBe(1);
      expect(result.selectedText).toBe("test 1");
      expect(mockContext.document.body.search).toHaveBeenCalledWith("test", {
        matchCase: false,
        matchWholeWord: false,
        matchWildcards: false,
      });
    });

    it("应该选中指定索引的匹配项", async () => {
      const { mockContext } = createMockContextForSelect(5, "hello");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "hello",
        selectIndex: 3,
      });

      expect(result.success).toBe(true);
      expect(result.matchCount).toBe(5);
      expect(result.selectedIndex).toBe(3);
      expect(result.selectedText).toBe("hello 3");
    });

    it("应该支持区分大小写搜索", async () => {
      const { mockContext } = createMockContextForSelect(1, "Test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "Test",
        searchOptions: {
          matchCase: true,
        },
      });

      expect(result.success).toBe(true);
      expect(mockContext.document.body.search).toHaveBeenCalledWith("Test", {
        matchCase: true,
        matchWholeWord: false,
        matchWildcards: false,
      });
    });

    it("应该支持全字匹配", async () => {
      const { mockContext } = createMockContextForSelect(1, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
        searchOptions: {
          matchWholeWord: true,
        },
      });

      expect(result.success).toBe(true);
      expect(mockContext.document.body.search).toHaveBeenCalledWith("test", {
        matchCase: false,
        matchWholeWord: true,
        matchWildcards: false,
      });
    });

    it("应该支持通配符搜索", async () => {
      const { mockContext } = createMockContextForSelect(1, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "t*st",
        searchOptions: {
          matchWildcards: true,
        },
      });

      expect(result.success).toBe(true);
      expect(mockContext.document.body.search).toHaveBeenCalledWith("t*st", {
        matchCase: false,
        matchWholeWord: false,
        matchWildcards: true,
      });
    });
  });

  describe("选择模式", () => {
    it("应该支持 select 模式（选中整个范围）", async () => {
      const { mockContext } = createMockContextForSelect(1, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
        selectionMode: "select",
      });

      expect(result.success).toBe(true);
      const targetRange = mockContext.document.body.search().items[0];
      expect(targetRange.select).toHaveBeenCalledWith("select");
    });

    it("应该支持 start 模式（移动到起始位置）", async () => {
      const { mockContext } = createMockContextForSelect(1, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
        selectionMode: "start",
      });

      expect(result.success).toBe(true);
      const targetRange = mockContext.document.body.search().items[0];
      expect(targetRange.select).toHaveBeenCalledWith("start");
    });

    it("应该支持 end 模式（移动到结束位置）", async () => {
      const { mockContext } = createMockContextForSelect(1, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
        selectionMode: "end",
      });

      expect(result.success).toBe(true);
      const targetRange = mockContext.document.body.search().items[0];
      expect(targetRange.select).toHaveBeenCalledWith("end");
    });
  });

  describe("边界情况", () => {
    it("应该处理未找到匹配的情况", async () => {
      const { mockContext, mockSearchResult } = createMockContextForSelect(0);
      mockSearchResult.items = [];
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "不存在的文本xyz123",
      });

      expect(result.success).toBe(false);
      expect(result.matchCount).toBe(0);
      expect(result.selectedIndex).toBe(0);
      expect(result.selectedText).toBe("");
    });

    it("应该将 selectIndex 限制在有效范围内（超出最大值）", async () => {
      const { mockContext } = createMockContextForSelect(3, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
        selectIndex: 10, // 超出范围
      });

      expect(result.success).toBe(true);
      expect(result.selectedIndex).toBe(3); // 应该选中最后一个
    });

    it("应该将 selectIndex 限制在有效范围内（小于1）", async () => {
      const { mockContext } = createMockContextForSelect(3, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
        selectIndex: 0, // 小于1
      });

      expect(result.success).toBe(true);
      expect(result.selectedIndex).toBe(1); // 应该选中第一个
    });

    it("应该返回选区信息", async () => {
      const { mockContext } = createMockContextForSelect(1, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
      });

      expect(result.success).toBe(true);
      expect(result.selectionInfo).toBeDefined();
      expect(result.selectionInfo?.type).toBe("Normal");
      expect(result.selectionInfo?.isEmpty).toBe(false);
      expect(result.selectionInfo?.start).toBeDefined();
      expect(result.selectionInfo?.end).toBeDefined();
    });
  });

  describe("参数验证", () => {
    it("应该拒绝超过 255 字符的搜索文本", async () => {
      const longText = "a".repeat(256);

      await expect(
        selectText({
          searchText: longText,
        })
      ).rejects.toThrow("搜索文本长度不能超过 255 字符");
    });

    it("应该接受正好 255 字符的搜索文本", async () => {
      const { mockContext } = createMockContextForSelect(1);
      const exactLengthText = "a".repeat(255);
      mockContext.document.body.search = vi.fn((_text: string) => createMockContextForSelect(1).mockSearchResult);
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: exactLengthText,
      });

      expect(result.success).toBe(true);
    });

    it("应该使用默认选择模式（select）", async () => {
      const { mockContext } = createMockContextForSelect(1, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
        // selectionMode 未指定
      });

      expect(result.success).toBe(true);
      const targetRange = mockContext.document.body.search().items[0];
      expect(targetRange.select).toHaveBeenCalledWith("select");
    });

    it("应该使用默认 selectIndex（1）", async () => {
      const { mockContext } = createMockContextForSelect(3, "test");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test",
        // selectIndex 未指定
      });

      expect(result.success).toBe(true);
      expect(result.selectedIndex).toBe(1);
    });
  });

  describe("错误处理", () => {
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

      await expect(
        selectText({
          searchText: "test",
        })
      ).rejects.toThrow();
    });

    it("应该处理 context.sync() 失败", async () => {
      const { mockContext, mockSearchResult } = createMockContextForSelect(1);
      mockContext.sync = vi.fn()
        .mockResolvedValueOnce(undefined) // 第一次 sync 成功
        .mockRejectedValueOnce(new Error("Sync failed")); // 第二次 sync 失败

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      await expect(
        selectText({
          searchText: "test",
        })
      ).rejects.toThrow();
    });
  });

  describe("复杂搜索场景", () => {
    it("应该支持组合搜索选项", async () => {
      const { mockContext } = createMockContextForSelect(1, "TestWord");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "TestWord",
        searchOptions: {
          matchCase: true,
          matchWholeWord: true,
          matchWildcards: false,
        },
        selectIndex: 1,
        selectionMode: "select",
      });

      expect(result.success).toBe(true);
      expect(mockContext.document.body.search).toHaveBeenCalledWith("TestWord", {
        matchCase: true,
        matchWholeWord: true,
        matchWildcards: false,
      });
    });

    it("应该处理搜索文本中的特殊字符", async () => {
      const { mockContext } = createMockContextForSelect(1, "test\nline");
      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await selectText({
        searchText: "test\nline",
      });

      expect(result.success).toBe(true);
    });
  });
});

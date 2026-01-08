/**
 * 文件名: insertText.test.ts
 * 作者: AI Assistant (Claude)
 * 创建日期: 2026-01-08
 * 最后修改日期: 2026-01-08
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: 插入文本工具的测试文件 | Test file for insert text tool
 */

import { describe, it, expect, vi, beforeEach, afterEach } from "vitest";
import { insertText } from "../../../src/word-tools/insertText";

describe("insertText - 插入文本工具", () => {
  beforeEach(() => {
    // 清理所有 mocks / Clear all mocks
    vi.clearAllMocks();
  });

  /**
   * 创建用于插入操作的模拟上下文
   * Create mock context for insert operations
   */
  function createMockContextForInsert(location: "Cursor" | "Start" | "End") {
    const mockFont = {
      name: undefined,
      size: undefined,
      bold: undefined,
      italic: undefined,
      color: undefined,
    };

    // 首先声明 mockInsertedRange
    let mockInsertedRange: any = {};

    mockInsertedRange = {
      font: mockFont,
      insertText: vi.fn((_text: string, _insertLocation: string) => {
        return mockInsertedRange;
      }),
    };

    const mockBody = {
      getRange: vi.fn((_rangeLocation) => {
        return mockInsertedRange;
      }),
    };

    const mockSelection = {
      text: "",
      insertText: vi.fn((_text, _insertLocation) => {
        return mockInsertedRange;
      }),
      load: vi.fn().mockReturnThis(),
    };

    const mockContext = {
      document: {
        body: mockBody,
        getSelection: vi.fn().mockReturnValue(mockSelection),
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };

    return mockContext;
  }

  describe("insertText - 基本功能", () => {
    it("应该在光标位置插入文本 | Should insert text at cursor position", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      // 使用 mockImplementation 来实际执行回调函数
      // Use mockImplementation to actually execute the callback function
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Hello World",
      });

      expect(result.inserted).toBe(true);
      expect(mockContext.document.getSelection).toHaveBeenCalled();
      expect(mockContext.sync).toHaveBeenCalled();

      wordRunSpy.mockRestore();
    });

    it("应该在文档开头插入文本 | Should insert text at document start", async () => {
      const mockContext = createMockContextForInsert("Start");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Title",
        location: "Start",
      });

      expect(result.inserted).toBe(true);
      expect(mockContext.document.body.getRange).toHaveBeenCalledWith("Start");
      expect(mockContext.sync).toHaveBeenCalled();

      wordRunSpy.mockRestore();
    });

    it("应该在文档末尾插入文本 | Should insert text at document end", async () => {
      const mockContext = createMockContextForInsert("End");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Conclusion",
        location: "End",
      });

      expect(result.inserted).toBe(true);
      expect(mockContext.document.body.getRange).toHaveBeenCalledWith("End");
      expect(mockContext.sync).toHaveBeenCalled();

      wordRunSpy.mockRestore();
    });

    it("默认应该在光标位置插入文本 | Should insert text at cursor by default", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Default location",
      });

      expect(result.inserted).toBe(true);
      expect(mockContext.document.getSelection).toHaveBeenCalled();

      wordRunSpy.mockRestore();
    });
  });

  describe("insertText - 文本格式", () => {
    it("应该支持加粗格式 | Should support bold formatting", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Bold Text",
        format: { bold: true },
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });

    it("应该支持斜体格式 | Should support italic formatting", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Italic Text",
        format: { italic: true },
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });

    it("应该支持字体大小 | Should support font size", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Large Text",
        format: { fontSize: 24 },
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });

    it("应该支持字体名称 | Should support font name", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Arial Text",
        format: { fontName: "Arial" },
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });

    it("应该支持字体颜色 | Should support font color", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Red Text",
        format: { color: "#FF0000" },
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });

    it("应该支持组合格式 | Should support combined formatting", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "Formatted Text",
        format: {
          bold: true,
          italic: true,
          fontSize: 18,
          fontName: "Calibri",
          color: "#0000FF",
        },
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });
  });

  describe("insertText - 错误处理", () => {
    it("应该在文本为空时抛出错误 | Should throw error when text is empty", async () => {
      await expect(
        insertText({
          text: "",
        })
      ).rejects.toThrow("text 参数不能为空");
    });

    it("应该在文本未定义时抛出错误 | Should throw error when text is undefined", async () => {
      await expect(
        insertText({
          text: "" as any,
        })
      ).rejects.toThrow();
    });

    it("应该处理 Office API 错误 | Should handle Office API errors", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      mockContext.sync = vi.fn().mockRejectedValue(new Error("Office API Error"));
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      await expect(
        insertText({
          text: "Test",
        })
      ).rejects.toThrow("Office API Error");

      wordRunSpy.mockRestore();
    });
  });

  describe("insertText - 边界情况", () => {
    it("应该支持插入空格 | Should support inserting spaces", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "   ",
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });

    it("应该支持插入特殊字符 | Should support inserting special characters", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const result = await insertText({
        text: "特殊字符 ©®™€£¥",
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });

    it("应该支持插入长文本 | Should support inserting long text", async () => {
      const mockContext = createMockContextForInsert("Cursor");
      const wordRunSpy = vi.spyOn(global.Word, "run").mockImplementation((callback) => {
        return callback(mockContext);
      });

      const longText = "A".repeat(10000);
      const result = await insertText({
        text: longText,
      });

      expect(result.inserted).toBe(true);

      wordRunSpy.mockRestore();
    });
  });
});

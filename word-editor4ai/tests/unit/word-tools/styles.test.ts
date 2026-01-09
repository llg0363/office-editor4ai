/**
 * 文件名: styles.test.ts
 * 创建日期: 2025/01/09
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: Word 样式工具的测试文件 | Test file for Word styles tool
 */

import { describe, it, expect, vi, beforeEach, afterEach } from "vitest";
import { getDocumentStyles, type StyleInfo } from "../../../src/word-tools";

describe("styles - Word 样式工具", () => {
  let originalWordRun: any;

  beforeEach(() => {
    // 保存原始的 Word.run
    originalWordRun = global.Word.run;

    // Mock Word.StyleType 枚举
    // Mock Word.StyleType enum
    if (!global.Word) {
      (global as any).Word = {};
    }
    global.Word.StyleType = {
      paragraph: "Paragraph",
      character: "Character",
      table: "Table",
      list: "List",
    } as any;
  });

  afterEach(() => {
    // 恢复原始的 Word.run
    global.Word.run = originalWordRun;
    vi.clearAllMocks();
  });

  describe("getDocumentStyles - 获取文档样式列表", () => {
    it("应该返回所有样式 | Should return all styles", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles();

      expect(result).toBeDefined();
      expect(result.length).toBe(2);
      expect(result[0]).toHaveProperty("name");
      expect(result[0]).toHaveProperty("type");
      expect(result[0]).toHaveProperty("builtIn");
      expect(result[0]).toHaveProperty("inUse");
    });

    it("应该只返回已使用的样式 | Should only return in-use styles", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles({ includeUnused: false });

      expect(result.length).toBe(2); // 只返回 inUse 为 true 的样式（标题一、正文）
      expect(result.every((style) => style.inUse)).toBe(true);
    });

    it("应该只返回内置样式 | Should only return built-in styles", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles({ includeCustom: false, includeUnused: true });

      expect(result.length).toBe(4); // 只返回 builtIn 为 true 的样式（标题一、正文、Strong、列表样式）
      expect(result.every((style) => style.builtIn)).toBe(true);
    });

    it("应该只返回自定义样式 | Should only return custom styles", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles({ includeBuiltIn: false, includeUnused: true });

      expect(result.length).toBe(1); // 只返回 builtIn 为 false 的样式
      expect(result.every((style) => !style.builtIn)).toBe(true);
    });

    it("应该返回包含描述的详细信息 | Should return detailed info with description", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles({ detailedInfo: true });

      expect(result.length).toBeGreaterThan(0);
      expect(result[0]).toHaveProperty("description");
    });

    it("应该返回所有样式包括未使用的 | Should return all styles including unused", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles({ includeUnused: true });

      expect(result.length).toBe(5); // 返回所有样式
    });

    it("应该正确转换样式类型 | Should correctly convert style types", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles({ includeUnused: true });

      const paragraphStyle = result.find((s) => s.type === "Paragraph");
      const characterStyle = result.find((s) => s.type === "Character");
      const tableStyle = result.find((s) => s.type === "Table");
      const listStyle = result.find((s) => s.type === "List");

      expect(paragraphStyle).toBeDefined();
      expect(characterStyle).toBeDefined();
      expect(tableStyle).toBeDefined();
      expect(listStyle).toBeDefined();
    });

    it("应该正确处理空样式列表 | Should handle empty style list correctly", async () => {
      const mockContext = {
        document: {
          getStyles: vi.fn().mockReturnValue({
            items: [],
            load: vi.fn().mockReturnThis(),
          }),
        },
        sync: vi.fn().mockResolvedValue(undefined),
      };

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles();

      expect(result).toBeDefined();
      expect(result.length).toBe(0);
    });

    it("应该正确处理错误 | Should handle errors correctly", async () => {
      global.Word.run = vi.fn(async () => {
        throw new Error("API Error");
      });

      await expect(getDocumentStyles()).rejects.toThrow(/Failed to retrieve document styles/);
    });
  });

  describe("StyleInfo 类型验证 | StyleInfo type validation", () => {
    it("应该包含所有必需的字段 | Should contain all required fields", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles();

      expect(result[0]).toHaveProperty("name");
      expect(result[0]).toHaveProperty("type");
      expect(result[0]).toHaveProperty("builtIn");
      expect(result[0]).toHaveProperty("inUse");
    });

    it("样式类型应该是有效的枚举值 | Style type should be valid enum value", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles();

      const validTypes = ["Paragraph", "Character", "Table", "List"];
      result.forEach((style) => {
        expect(validTypes).toContain(style.type);
      });
    });

    it("builtIn 和 inUse 应该是布尔值 | builtIn and inUse should be boolean", async () => {
      const mockStyles = createMockStyles();
      const mockContext = createMockContext(mockStyles);

      global.Word.run = vi.fn((callback) => Promise.resolve(callback(mockContext)));

      const result = await getDocumentStyles();

      result.forEach((style) => {
        expect(typeof style.builtIn).toBe("boolean");
        expect(typeof style.inUse).toBe("boolean");
      });
    });
  });
});

/**
 * 创建模拟的样式对象
 * Create mock style objects
 */
function createMockStyles() {
  return [
    {
      nameLocal: "标题一",
      type: "Paragraph", // Word.StyleType.paragraph
      builtIn: true,
      inUse: true,
      description: "标题1样式",
      load: vi.fn().mockReturnThis(),
    },
    {
      nameLocal: "正文",
      type: "Paragraph", // Word.StyleType.paragraph
      builtIn: true,
      inUse: true,
      description: "正文样式",
      load: vi.fn().mockReturnThis(),
    },
    {
      nameLocal: "Strong",
      type: "Character", // Word.StyleType.character
      builtIn: true,
      inUse: false,
      description: "强调字符",
      load: vi.fn().mockReturnThis(),
    },
    {
      nameLocal: "用户自定义样式",
      type: "Table", // Word.StyleType.table
      builtIn: false,
      inUse: false,
      description: "自定义表格样式",
      load: vi.fn().mockReturnThis(),
    },
    {
      nameLocal: "列表样式",
      type: "List", // Word.StyleType.list
      builtIn: true,
      inUse: false,
      description: "列表样式",
      load: vi.fn().mockReturnThis(),
    },
  ];
}

/**
 * 创建模拟的上下文对象
 * Create mock context object
 */
function createMockContext(styles: any[]) {
  return {
    document: {
      getStyles: vi.fn().mockReturnValue({
        items: styles,
        load: vi.fn().mockReturnThis(),
      }),
    },
    sync: vi.fn().mockResolvedValue(undefined),
  };
}

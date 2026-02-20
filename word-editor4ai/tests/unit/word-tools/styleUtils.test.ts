/**
 * 文件名: styleUtils.test.ts
 * 描述: 样式应用工具函数测试
 */

import { describe, expect, it } from "vitest";
import {
  applyStyleToRange,
  applyStyleToParagraph,
  toBuiltInStyleName,
} from "@/word-tools/styleUtils";

describe("toBuiltInStyleName - 内置样式名映射", () => {
  it("'Heading 2' → 'Heading2' | Should map 'Heading 2' to 'Heading2'", () => {
    expect(toBuiltInStyleName("Heading 2")).toBe("Heading2");
  });

  it("'Heading 1' → 'Heading1' | Should map 'Heading 1' to 'Heading1'", () => {
    expect(toBuiltInStyleName("Heading 1")).toBe("Heading1");
  });

  it("'Normal' → 'Normal' | Should map 'Normal' to 'Normal'", () => {
    expect(toBuiltInStyleName("Normal")).toBe("Normal");
  });

  it("'Strong' → 'Strong' | Should map 'Strong' to 'Strong'", () => {
    expect(toBuiltInStyleName("Strong")).toBe("Strong");
  });

  it("'Emphasis' → 'Emphasis' | Should map 'Emphasis' to 'Emphasis'", () => {
    expect(toBuiltInStyleName("Emphasis")).toBe("Emphasis");
  });

  it("'No Spacing' → 'NoSpacing' | Should map 'No Spacing' to 'NoSpacing'", () => {
    expect(toBuiltInStyleName("No Spacing")).toBe("NoSpacing");
  });

  it("'List Paragraph' → 'ListParagraph' | Should map spaced name", () => {
    expect(toBuiltInStyleName("List Paragraph")).toBe("ListParagraph");
  });

  it("自定义样式返回 undefined | Custom style returns undefined", () => {
    expect(toBuiltInStyleName("MyCustomStyle")).toBeUndefined();
  });

  it("不区分大小写 | Case insensitive matching", () => {
    expect(toBuiltInStyleName("heading 2")).toBe("Heading2");
    expect(toBuiltInStyleName("HEADING 2")).toBe("Heading2");
  });
});

describe("applyStyleToRange - 范围样式应用", () => {
  it("内置样式应使用 styleBuiltIn | Built-in style should use styleBuiltIn", () => {
    const mockRange: any = {
      style: undefined,
      styleBuiltIn: undefined,
    };

    applyStyleToRange(mockRange, "Heading 2");

    expect(mockRange.styleBuiltIn).toBe("Heading2");
    expect(mockRange.style).toBeUndefined();
  });

  it("自定义样式应使用 style | Custom style should use style", () => {
    const mockRange: any = {
      style: undefined,
      styleBuiltIn: undefined,
    };

    applyStyleToRange(mockRange, "MyCustomStyle");

    expect(mockRange.style).toBe("MyCustomStyle");
    expect(mockRange.styleBuiltIn).toBeUndefined();
  });

  it("Strong 应使用 styleBuiltIn | Strong should use styleBuiltIn", () => {
    const mockRange: any = {
      style: undefined,
      styleBuiltIn: undefined,
    };

    applyStyleToRange(mockRange, "Strong");

    expect(mockRange.styleBuiltIn).toBe("Strong");
  });
});

describe("applyStyleToParagraph - 段落样式应用", () => {
  it("内置样式应使用 styleBuiltIn | Built-in style should use styleBuiltIn", () => {
    const mockParagraph: any = {
      style: undefined,
      styleBuiltIn: undefined,
    };

    applyStyleToParagraph(mockParagraph, "Heading 1");

    expect(mockParagraph.styleBuiltIn).toBe("Heading1");
    expect(mockParagraph.style).toBeUndefined();
  });

  it("自定义样式应使用 style | Custom style should use style", () => {
    const mockParagraph: any = {
      style: undefined,
      styleBuiltIn: undefined,
    };

    applyStyleToParagraph(mockParagraph, "MyCustomHeading");

    expect(mockParagraph.style).toBe("MyCustomHeading");
    expect(mockParagraph.styleBuiltIn).toBeUndefined();
  });
});

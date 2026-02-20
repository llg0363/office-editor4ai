/**
 * 文件名: insertText.ts
 * 作者: AI Assistant (Claude)
 * 创建日期: 2026-01-08
 * 最后修改日期: 2026-01-08
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: 在文档中插入文本的工具核心逻辑
 */

import type { TextFormat } from "./types";
import { applyStyleToRange } from "./styleUtils";

export interface InsertTextOptions {
  /** 要插入的文本内容 / Text content to insert */
  text: string;
  /** 插入位置 / Insertion location */
  location?: "Cursor" | "Start" | "End";
  /** 文本格式 / Text formatting */
  format?: TextFormat;
}

export interface InsertTextResult {
  /** 是否成功插入 / Whether insertion was successful */
  inserted: boolean;
}

/**
 * 在文档中插入文本
 * Insert text into the document
 *
 * @param options - 插入选项 / Insertion options
 * @returns 插入结果 / Insertion result
 *
 * @throws {Error} 当 Office API 调用失败时抛出错误 / Throws error when Office API call fails
 *
 * @example
 * ```typescript
 * // 在光标位置插入文本
 * const result = await insertText({ text: "Hello World" });
 *
 * // 在文档开头插入带格式的文本
 * const result = await insertText({
 *   text: "Title",
 *   location: "Start",
 *   format: { bold: true, fontSize: 24 }
 * });
 *
 * // 在文档末尾插入文本
 * const result = await insertText({
 *   text: "Conclusion",
 *   location: "End",
 *   format: { italic: true }
 * });
 * ```
 */
export async function insertText(options: InsertTextOptions): Promise<InsertTextResult> {
  const { text, location = "Cursor", format } = options;

  // 验证参数 / Validate parameters
  if (!text || text.length === 0) {
    throw new Error("text 参数不能为空 / text parameter cannot be empty");
  }

  try {
    let inserted = false;

    await Word.run(async (context) => {
      let targetRange: Word.Range;

      // 根据位置确定目标范围 / Determine target range based on location
      if (location === "Start") {
        // 在文档开头插入 / Insert at document start
        const body = context.document.body;
        targetRange = body.getRange("Start");
      } else if (location === "End") {
        // 在文档末尾插入 / Insert at document end
        const body = context.document.body;
        targetRange = body.getRange("End");
      } else {
        // 在光标位置插入（默认） / Insert at cursor (default)
        const selection = context.document.getSelection();
        selection.load("text");
        await context.sync();
        targetRange = selection;
      }

      // 插入文本 / Insert text
      // 注意：location "Cursor" 映射到 Office.js 的 "Replace"（替换空选区）
      // Note: location "Cursor" maps to Office.js "Replace" (replace empty selection)
      const insertLocation: "Replace" | "Start" | "End" =
        location === "Cursor" ? "Replace" : location;
      const insertedRange = targetRange.insertText(text, insertLocation);

      // 应用格式（如果提供） / Apply formatting if provided
      if (format) {
        const font = insertedRange.font;
        if (format.bold !== undefined) {
          font.bold = format.bold;
        }
        if (format.italic !== undefined) {
          font.italic = format.italic;
        }
        if (format.fontSize !== undefined) {
          font.size = format.fontSize;
        }
        if (format.fontName !== undefined) {
          font.name = format.fontName;
        }
        if (format.color !== undefined) {
          font.color = format.color;
        }
      }

      // 应用样式（使用 styleBuiltIn 或 style，见 styleUtils.ts）
      if (format?.styleName) {
        applyStyleToRange(insertedRange, format.styleName);
      }

      await context.sync();

      inserted = true;
    });

    return { inserted };
  } catch (error) {
    console.error("插入文本失败 / Failed to insert text:", error);
    throw error;
  }
}

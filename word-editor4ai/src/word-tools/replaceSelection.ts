/**
 * 文件名: replaceSelection.ts
 * 作者: JQQ
 * 创建日期: 2025/12/03
 * 最后修改日期: 2025/12/03
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: 替换选中内容（文本和图片）的工具核心逻辑，与 Word API 交互
 */

import type { ReplaceSelectionOptions, TextFormatExtended, ProtocolImageData } from "./types";
import { applyStyleToRange } from "./styleUtils";

// 重新导出类型供外部使用 / Re-export types for external use
export type { ReplaceSelectionOptions, TextFormatExtended, ProtocolImageData };

/**
 * 应用文本格式到范围 / Apply text format to range
 *
 * @param range - Word 范围对象 / Word range object
 * @param format - 文本格式 / Text format
 *
 * @remarks
 * 此函数将指定的文本格式应用到给定的范围
 * This function applies the specified text format to the given range
 */
function applyTextFormat(range: Word.Range, format: TextFormatExtended): void {
  const font = range.font;

  if (format.fontName !== undefined) {
    font.name = format.fontName;
  }
  if (format.fontSize !== undefined) {
    font.size = format.fontSize;
  }
  if (format.bold !== undefined) {
    font.bold = format.bold;
  }
  if (format.italic !== undefined) {
    font.italic = format.italic;
  }
  if (format.underline !== undefined) {
    font.underline = format.underline as Word.UnderlineType;
  }
  if (format.color !== undefined) {
    font.color = format.color;
  }
  if (format.highlightColor !== undefined) {
    font.highlightColor = format.highlightColor;
  }
  if (format.strikeThrough !== undefined) {
    font.strikeThrough = format.strikeThrough;
  }
  if (format.superscript !== undefined) {
    font.superscript = format.superscript;
  }
  if (format.subscript !== undefined) {
    font.subscript = format.subscript;
  }
}

/**
 * 获取选中范围的原始格式 / Get original format of selection
 *
 * @param range - Word 范围对象 / Word range object
 * @returns Promise<TextFormat> 文本格式 / Text format
 *
 * @remarks
 * 此函数获取选中范围的原始文本格式
 * This function gets the original text format of the selection
 */
async function getOriginalFormat(range: Word.Range): Promise<TextFormatExtended> {
  const font = range.font;

  font.load([
    "name",
    "size",
    "bold",
    "italic",
    "underline",
    "color",
    "highlightColor",
    "strikeThrough",
    "superscript",
    "subscript",
  ]);

  return {
    fontName: font.name,
    fontSize: font.size,
    bold: font.bold,
    italic: font.italic,
    underline: font.underline,
    color: font.color,
    highlightColor: font.highlightColor,
    strikeThrough: font.strikeThrough,
    superscript: font.superscript,
    subscript: font.subscript,
  };
}

/**
 * 替换选中内容（文本和图片）
 * Replace selected content (text and images)
 *
 * @param options - 替换选项 / Replace options
 * @returns Promise<void>
 *
 * @remarks
 * 此函数替换当前选中的内容为新的文本和图片。
 * 如果未指定格式，则使用原选中范围的格式。
 * 图片会按顺序插入到文本之后。
 *
 * This function replaces the currently selected content with new text and images.
 * If format is not specified, it will use the original selection format.
 * Images will be inserted in order after the text.
 *
 * 格式优先级 / Format priority:
 * - format（最高优先级，包括 format.styleName）
 * - styleName（仅在 format 未提供时使用）
 * - 原始格式（默认）
 *
 * @example
 * ```typescript
 * // 替换选中内容为新文本，保持原格式
 * await replaceSelection({
 *   text: "新文本内容"
 * });
 *
 * // 替换选中内容为新文本，并应用新格式
 * await replaceSelection({
 *   text: "新文本内容",
 *   format: {
 *     fontName: "Arial",
 *     fontSize: 14,
 *     bold: true,
 *     color: "#FF0000"
 *   }
 * });
 *
 * // 替换选中内容为新文本，应用样式（简化写法）
 * await replaceSelection({
 *   text: "标题",
 *   styleName: "Heading 1"
 * });
 *
 * // 替换选中内容为新文本，应用样式和格式覆盖
 * await replaceSelection({
 *   text: "红色标题",
 *   format: {
 *     styleName: "Heading 1",
 *     color: "#FF0000"
 *   }
 * });
 *
 * // 替换选中内容为文本和图片
 * await replaceSelection({
 *   text: "这是一段文本",
 *   images: [
 *     {
 *       base64: "data:image/png;base64,iVBORw0KGgoAAAANS...",
 *       width: 200,
 *       height: 150,
 *       altText: "示例图片"
 *     }
 *   ]
 * });
 * ```
 */
export async function replaceSelection(options: ReplaceSelectionOptions): Promise<void> {
  const { text, format, styleName, images } = options;

  // v1.3: 允许 text 和 images 都为空（删除选中内容）
  // Word API: selection.insertText("", "Replace") 会自动删除选中内容
  // 当两者都为空时，等同于删除选中内容 / When both are empty, equivalent to deleting selected content
  // v1.3: Allow both text and images to be empty (delete selected content)
  // Word API: selection.insertText("", "Replace") will automatically delete selected content
  // When both are empty, equivalent to deleting selected content

  try {
    await Word.run(async (context) => {
      // 获取当前选中的范围 / Get current selection range
      const selection = context.document.getSelection();

      // 加载选中范围的基本属性 / Load basic properties of selection
      // eslint-disable-next-line office-addins/no-navigational-load
      selection.load(["text", "isEmpty", "font"]);
      await context.sync();

      // ⚠️ 协议合规性检查 / Protocol compliance check
      // word:replace:selection 必须有非空选择（高亮文本）
      // word:replace:selection requires a non-empty selection (highlighted text)
      if (selection.isEmpty) {
        throw new Error(
          "SELECTION_EMPTY: Current selection is empty (cursor position, no highlighted text). Use word:insert:text instead."
        );
      }

      // 保存原始格式（如果需要）/ Save original format (if needed)
      let originalFormat: TextFormatExtended | undefined;
      if (!format && !styleName) {
        originalFormat = await getOriginalFormat(selection);
        await context.sync();
      }

      // 确定要使用的格式 / Determine format to use
      // 优先级：format > styleName > originalFormat
      // Priority: format > styleName > originalFormat
      let formatToApply: TextFormatExtended | undefined;
      if (format) {
        // format 优先级最高 / format has highest priority
        formatToApply = format;
      } else if (styleName) {
        // 如果没有 format，使用 styleName / If no format, use styleName
        formatToApply = { styleName };
      } else {
        // 如果都没有，使用原始格式 / If neither, use original format
        formatToApply = originalFormat;
      }

      // 替换选中内容 / Replace selected content
      // 注意：由于前面已经检查了 selection.isEmpty，这里 selection 一定是非空的
      // Note: Since we checked selection.isEmpty above, selection is guaranteed to be non-empty here
      selection.clear();
      await context.sync();

      const targetRange = selection;

      // 插入文本 / Insert text
      let insertedRange: Word.Range | undefined;
      if (text) {
        insertedRange = targetRange.insertText(text, "Replace");

        // 应用格式 / Apply format
        if (formatToApply) {
          applyTextFormat(insertedRange, formatToApply);
        }

        // 应用样式（使用 styleBuiltIn 或 style，见 styleUtils.ts）
        if (formatToApply?.styleName) {
          applyStyleToRange(insertedRange, formatToApply.styleName);
        }

        await context.sync();
      }

      // 插入图片 / Insert images
      if (images && images.length > 0) {
        // 确定插入位置 / Determine insert position
        let imageInsertRange: Word.Range;
        if (insertedRange) {
          // 如果插入了文本，在文本后插入图片 / If text was inserted, insert images after text
          imageInsertRange = insertedRange.getRange("End");
        } else {
          // 如果没有插入文本，直接在目标位置插入 / If no text was inserted, insert at target position
          imageInsertRange = targetRange;
        }

        // 按顺序插入图片 / Insert images in order
        const insertedPictures: Word.InlinePicture[] = [];
        for (const imageData of images) {
          try {
            // 移除 base64 前缀（如果有）/ Remove base64 prefix (if exists)
            let base64Data = imageData.base64;
            if (base64Data.includes(",")) {
              base64Data = base64Data.split(",")[1];
            }

            // 插入图片 / Insert image
            const inlinePicture = imageInsertRange.insertInlinePictureFromBase64(base64Data, "End");

            // 设置图片属性 / Set image properties
            if (imageData.width !== undefined) {
              inlinePicture.width = imageData.width;
            }
            if (imageData.height !== undefined) {
              inlinePicture.height = imageData.height;
            }
            if (imageData.altText !== undefined) {
              inlinePicture.altTextTitle = imageData.altText;
            }

            insertedPictures.push(inlinePicture);

            // 更新插入位置到当前图片之后 / Update insert position to after current image
            imageInsertRange = inlinePicture.getRange("End");
          } catch (error) {
            console.warn(`插入图片失败 / Failed to insert image:`, error);
            // 继续插入下一张图片 / Continue to insert next image
          }
        }

        // 批量同步所有图片插入操作 / Batch sync all image insert operations
        if (insertedPictures.length > 0) {
          await context.sync();
        }
      }

      console.log("成功替换内容 / Successfully replaced content");
    });
  } catch (error) {
    console.error("替换内容失败 / Failed to replace content:", error);
    throw error;
  }
}

/**
 * 替换选中文本（简化版本）
 * Replace selected text (simplified version)
 *
 * @param text - 文本内容 / Text content
 * @param formatOrOptions - 文本格式或选项对象 / Text format or options object
 * @returns Promise<void>
 *
 * @remarks
 * 这是 replaceSelection 的简化版本，只替换文本
 * This is a simplified version of replaceSelection that only replaces text
 *
 * 支持两种调用方式以保持向后兼容：
 * Supports two calling styles for backward compatibility:
 * 1. replaceTextAtSelection(text, format) - 直接传递格式对象
 * 2. replaceTextAtSelection(text, { format, styleName }) - 传递选项对象
 *
 * @example
 * ```typescript
 * // 替换选中内容为新文本
 * await replaceTextAtSelection("新文本内容");
 *
 * // 旧方式：直接传递格式对象（向后兼容）
 * await replaceTextAtSelection("新文本内容", {
 *   fontName: "Arial",
 *   fontSize: 14,
 *   bold: true
 * });
 *
 * // 新方式：传递选项对象，支持样式
 * await replaceTextAtSelection("新文本内容", {
 *   styleName: "Heading 1"
 * });
 *
 * // 新方式：传递选项对象，支持格式和样式
 * await replaceTextAtSelection("新文本内容", {
 *   format: {
 *     fontName: "Arial",
 *     fontSize: 14,
 *     bold: true
 *   },
 *   styleName: "Heading 1"
 * });
 * ```
 */
export async function replaceTextAtSelection(
  text: string,
  formatOrOptions?: TextFormatExtended | { format?: TextFormatExtended; styleName?: string }
): Promise<void> {
  // 判断参数类型以支持向后兼容
  // Determine parameter type for backward compatibility
  let options: { format?: TextFormatExtended; styleName?: string };

  if (!formatOrOptions) {
    options = {};
  } else if (
    typeof formatOrOptions === "object" &&
    ("format" in formatOrOptions || "styleName" in formatOrOptions)
  ) {
    // 新方式：选项对象 / New way: options object
    options = formatOrOptions as { format?: TextFormatExtended; styleName?: string };
  } else {
    // 旧方式：直接传递格式对象 / Old way: pass format object directly
    options = { format: formatOrOptions as TextFormatExtended };
  }

  return replaceSelection({
    text,
    ...options,
  });
}

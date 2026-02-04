/**
 * 文件名: cursorControl.ts
 * 作者: JQQ
 * 创建日期: 2025/01/14
 * 最后修改日期: 2025/01/14
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: 光标控制工具的核心逻辑，与 Word.Selection API 交互
 */

// ============================================================================
// 类型定义 / Type Definitions
// ============================================================================

/**
 * 选区信息 / Selection Info
 * 表示当前选区或光标的状态信息
 * Represents the state information of the current selection or cursor
 */
export type SelectionInfo = {
  /** 是否为空（光标点）/ Is empty (cursor point) */
  isEmpty: boolean;
  /** 选区类型 / Selection type */
  type: "NoSelection" | "InsertionPoint" | "Normal";
  /** 起始位置（字符偏移）/ Start position (character offset) */
  start?: number;
  /** 结束位置（字符偏移）/ End position (character offset) */
  end?: number;
  /** 选区文本 / Selection text */
  text?: string;
};

/**
 * moveCursor 选项（支持 4 种模式的 union 类型）
 * moveCursor Options (union type supporting 4 modes)
 *
 * ⚠️ 重要提示 / IMPORTANT:
 * - direction 模式在 Word JavaScript API 中不可用
 * - direction mode is NOT available in Word JavaScript API
 * - 请使用 goToNext/goToPrevious、absolutePosition 或 relativeOffset 模式
 * - Please use goToNext/goToPrevious, absolutePosition, or relativeOffset modes
 *
 * 模式1 - 方向移动（不可用）/ Mode 1 - Directional movement (NOT available):
 * { direction: "left|right|up|down", count?, unit? }
 *
 * 模式2 - 绝对位置 / Mode 2 - Absolute position:
 * { absolutePosition: number }
 *
 * 模式3 - 相对偏移 / Mode 3 - Relative offset:
 * { relativeOffset: number }
 *
 * 模式4 - 语义跳转 / Mode 4 - Semantic navigation:
 * { goTo: { what, which?: "next"|"previous", count? } }
 */
export type MoveCursorOptions =
  | {
      direction: "left" | "right" | "up" | "down";
      count?: number;
      unit?: "character" | "word" | "sentence" | "paragraph";
    }
  | { absolutePosition: number }
  | { relativeOffset: number }
  | {
      goTo: {
        what: GoToTargetType;
        which?: "next" | "previous";
        count?: number;
      };
    };

/**
 * 扩展选区选项 / Expand Selection Options
 */
export type ExpandSelectionOptions = {
  /** 扩展单位 / Expansion unit */
  unit: "Character" | "Word" | "Sentence" | "Paragraph" | "Line" | "Table";
  /** 扩展方向 / Expansion direction (default: "forward") */
  direction?: "forward" | "backward" | "both";
};

/**
 * 跳转目标类型 / Go To Target Type
 *
 * @remarks
 * 这些值对应 Word.GoToItem 枚举
 * These values correspond to the Word.GoToItem enum
 */
export type GoToTargetType =
  | "Page" // 页面 / Page
  | "Section" // 节 / Section
  | "Heading" // 标题 / Heading
  | "Line" // 行 / Line
  | "Table" // 表格 / Table
  | "Comment" // 批注 / Comment
  | "Bookmark" // 书签 / Bookmark
  | "Field" // 域 / Field
  | "Graphic" // 图片 / Graphic
  | "Equation" // 公式 / Equation
  | "Endnote" // 尾注 / Endnote
  | "Footnote"; // 脚注 / Footnote

// ============================================================================
// 辅助函数 / Helper Functions
// ============================================================================

/**
 * 推断选区类型（兼容不支持 Selection.type 的平台）
 * Infer selection type (compatible with platforms that don't support Selection.type)
 *
 * @remarks
 * Selection.type 属性需要 WordApiDesktop 1.4（仅 Windows 桌面版）
 * Selection.type property requires WordApiDesktop 1.4 (Windows Desktop only)
 * 在 Word Online / Mac 上，selection.type 将返回 null/undefined
 * On Word Online / Mac, selection.type will return null/undefined
 *
 * @param selection - 加载了 type 和 isEmpty 属性的 Selection 对象
 * @returns 选区类型 / Selection type
 */
function inferSelectionType(selection: {
  type?: unknown;
  isEmpty: boolean;
}): "NoSelection" | "InsertionPoint" | "Normal" {
  if (selection.type != null) {
    // 直接使用 API 返回的类型（Windows Desktop）
    // Use API-returned type directly (Windows Desktop)
    return selection.type as "NoSelection" | "InsertionPoint" | "Normal";
  }
  // 降级：基于 isEmpty 推断类型（Word Online / Mac）
  // Fallback: infer type from isEmpty (Word Online / Mac)
  if (selection.isEmpty) {
    return "InsertionPoint";
  }
  return "Normal";
}

/**
 * 构建规范化的 SelectionInfo 对象
 * Build normalized SelectionInfo object
 *
 * @remarks
 * 修复 Mac 平台可能返回 start > end 的问题
 * Fix Mac platform may return start > end issue
 *
 * @param selection - 已加载属性的 Selection 对象
 * @returns 规范化的 SelectionInfo
 */
function buildSelectionInfo(selection: {
  type?: unknown;
  isEmpty: boolean;
  start: number;
  end: number;
  text: string;
}): SelectionInfo {
  // 规范化 start/end 值（修复 Mac 平台可能返回 start > end 的问题）
  let start = selection.start;
  let end = selection.end;
  if (start > end) {
    // 交换值，确保 start <= end
    [start, end] = [end, start];
  }
  // 对于 InsertionPoint，确保 start === end
  if (selection.isEmpty && start !== end) {
    // 使用较小的值作为光标位置
    end = start;
  }

  return {
    isEmpty: selection.isEmpty,
    type: inferSelectionType(selection),
    start,
    end,
    text: selection.text,
  };
}

// ============================================================================
// 工具函数实现 / Tool Function Implementations
// ============================================================================

/**
 * 1. getSelection - 获取选区信息 / Get Selection Info
 *
 * 获取当前选区或光标的位置和状态信息
 * Gets the position and state information of the current selection or cursor
 *
 * @returns Promise<SelectionInfo> 选区信息 / Selection information
 *
 * @remarks
 * 此函数获取当前选区的轻量级信息，包括位置、类型和文本
 * This function gets lightweight information about the current selection, including position, type, and text
 *
 * 与 getSelectedContent 的区别 / Difference from getSelectedContent:
 * - getSelection: 只返回位置信息（isEmpty, type, start, end, text）
 * - getSelectedContent: 返回完整内容结构（段落、表格、图片等）
 * - getSelection: Returns only position information
 * - getSelectedContent: Returns complete content structure (paragraphs, tables, images, etc.)
 *
 * @example
 * ```typescript
 * // 获取选区信息 / Get selection info
 * const info = await getSelection();
 * console.log('选区类型 / Selection type:', info.type);
 * console.log('位置 / Position:', info.start, '-', info.end);
 * ```
 *
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview | Word.Selection API}
 */
export async function getSelection(): Promise<SelectionInfo> {
  try {
    return await Word.run(async (context) => {
      // 获取当前选区 / Get current selection
      // eslint-disable-next-line @typescript-eslint/no-explicit-any -- getSelection() returns Selection type with special methods
      const selection = context.document.getSelection() as any;

      // 检查 WordApiDesktop 1.4 支持（start/end/type 属性需要此 API 集）
      // Check WordApiDesktop 1.4 support (start/end/type properties require this API set)
      const supportsDesktop14 = Office.context.requirements.isSetSupported("WordApiDesktop", "1.4");

      if (supportsDesktop14) {
        // 支持 WordApiDesktop 1.4：直接加载所有属性
        // WordApiDesktop 1.4 supported: load all properties directly
        selection.load(["text", "isEmpty", "start", "end", "type"]);
        await context.sync();
        return buildSelectionInfo(selection);
      } else {
        // 不支持 WordApiDesktop 1.4：使用替代方法计算位置
        // WordApiDesktop 1.4 not supported: use alternative method to calculate position
        selection.load(["text", "isEmpty"]);
        await context.sync();

        // 通过计算选区相对于文档开头的偏移来获取 start/end
        // Calculate start/end by computing offset from document start
        let start: number | undefined;
        let end: number | undefined;

        if (!selection.isEmpty) {
          // 有选区时：计算选区前的文本长度作为 start
          // When has selection: calculate text length before selection as start
          const docStart = context.document.body.getRange(Word.RangeLocation.start);
          const selectionStart = selection.getRange(Word.RangeLocation.start);
          const beforeRange = docStart.expandTo(selectionStart);
          beforeRange.load("text");
          await context.sync();
          start = beforeRange.text.length;
          end = start + (selection.text?.length || 0);
        } else {
          // 光标位置：计算光标前的文本长度
          // Cursor position: calculate text length before cursor
          const docStart = context.document.body.getRange(Word.RangeLocation.start);
          const beforeRange = docStart.expandTo(selection);
          beforeRange.load("text");
          await context.sync();
          start = beforeRange.text.length;
          end = start;
        }

        // 推断选区类型
        const type: "NoSelection" | "InsertionPoint" | "Normal" = selection.isEmpty
          ? "InsertionPoint"
          : "Normal";

        return {
          isEmpty: selection.isEmpty,
          type,
          start,
          end,
          text: selection.text,
        };
      }
    });
  } catch (error) {
    console.error("获取选区信息失败 / Failed to get selection info:", error);
    throw error;
  }
}

/**
 * 2. moveCursor - 统一的光标移动工具 / Unified Cursor Movement Tool
 *
 * 移动光标或定位到指定位置（支持 4 种模式）
 * Moves cursor or positions to specified location (supports 4 modes)
 *
 * @param options - 移动选项 / Movement options
 * @returns Promise<SelectionInfo> 移动后的选区信息 / Selection info after movement
 *
 * @remarks
 * 此函数支持 4 种移动模式，通过参数类型区分
 * This function supports 4 movement modes, distinguished by parameter types
 *
 * **⚠️ 重要 / IMPORTANT:**
 * - 方向移动模式 (direction) 在 Word JavaScript API 中不可用
 * - Directional movement mode (direction) is NOT available in Word JavaScript API
 * - 请使用语义跳转模式 (goTo) 或绝对位置/相对偏移模式
 * - Please use semantic navigation (goTo) or absolute/relative positioning modes
 *
 * **模式1 - 绝对位置 / Mode 1 - Absolute Position:**
 * ```typescript
 * await moveCursor({ absolutePosition: 100 });
 * ```
 *
 * **模式2 - 相对偏移 / Mode 2 - Relative Offset:**
 * ```typescript
 * await moveCursor({ relativeOffset: 10 });
 * ```
 *
 * **模式3 - 语义跳转 / Mode 3 - Semantic Navigation:**
 * ```typescript
 * // 跳转到下一个表格
 * await moveCursor({ goTo: { what: "Table", which: "next" } });
 *
 * // 跳转到上一个页面
 * await moveCursor({ goTo: { what: "Page", which: "previous" } });
 * ```
 *
 * 平台要求 / Platform Requirements:
 * - WordApi 1.1+: absolutePosition, relativeOffset (所有平台 / all platforms)
 * - WordApiDesktop 1.4: goTo mode (仅桌面版 Windows / Desktop only)
 *
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview | Word.Selection API}
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/word/word.range?view=word-js-preview | Word.Range API}
 */
export async function moveCursor(options: MoveCursorOptions): Promise<SelectionInfo> {
  try {
    return await Word.run(async (context) => {
      // eslint-disable-next-line @typescript-eslint/no-explicit-any -- getSelection() returns Selection type with special methods
      const selection = context.document.getSelection() as any;

      // 模式1: 方向移动（不可用）/ Mode 1: Directional movement (NOT available)
      if ("direction" in options) {
        const { direction, unit } = options;
        throw new Error(
          `API_NOT_SUPPORTED: Directional movement (direction: ${direction}, unit: ${unit}) is not supported in Word JavaScript API. ` +
            "The Selection.move() method exists in VBA but is NOT available in the JavaScript API. " +
            "Please use:\n" +
            "  - goTo mode for semantic navigation (e.g., { goTo: { what: 'Line', which: 'next' } })\n" +
            "  - absolutePosition for absolute positioning\n" +
            "  - relativeOffset for relative offset\n\n" +
            "References:\n" +
            "  - goToNext/goToPrevious: https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview#methods\n" +
            "  - Range.getRange(): https://learn.microsoft.com/en-us/javascript/api/word/word.range?view=word-js-preview#methods\n"
        );
      }
      // 模式2: 绝对位置 / Mode 2: Absolute position
      else if ("absolutePosition" in options) {
        const pos = options.absolutePosition;

        // 使用 RangeLocation 定位到指定字符位置
        // Use RangeLocation to position to specified character offset
        // 参考 / Reference:
        // - https://learn.microsoft.com/en-us/javascript/api/word/word.body?view=word-js-preview#word-word-body-getrange-member(1)
        // - Word JS API 不支持直接的字符偏移定位，需要通过获取文档内容来计算
        // - Word JS API doesn't support direct character offset positioning, need to calculate via document content

        // 获取文档 body 的起始位置范围
        // Get the start position range of document body
        const bodyStartRange = context.document.body.getRange(Word.RangeLocation.start);

        // 如果目标位置是 0，直接选中起始位置
        // If target position is 0, directly select start position
        if (pos <= 0) {
          bodyStartRange.select();
        } else {
          // 获取整个文档的文本内容来计算位置
          // Get entire document text content to calculate position
          const bodyRange = context.document.body.getRange(Word.RangeLocation.whole);
          bodyRange.load("text");
          await context.sync();

          // 计算实际可用的位置（不超过文档长度）
          // Calculate actual available position (not exceeding document length)
          const bodyText = bodyRange.text;
          const textLength = bodyText.length;
          const targetPos = Math.max(0, Math.min(pos, textLength));

          if (targetPos === 0) {
            bodyStartRange.select();
          } else if (targetPos >= textLength) {
            // 定位到文档末尾 / Position to document end
            const bodyEndRange = context.document.body.getRange(Word.RangeLocation.end);
            bodyEndRange.select();
          } else {
            // 使用搜索来定位：搜索目标位置前的文本，然后选中其末尾
            // Use search to position: search text before target position, then select its end
            // 注意：这是一个近似方法，因为 Word JS API 没有精确的字符偏移定位
            // Note: This is an approximate method since Word JS API lacks precise character offset positioning

            // Word API 搜索字符串长度限制为 255 个字符
            // Word API search string length limit is 255 characters
            const MAX_SEARCH_LENGTH = 255;
            const textBefore = bodyRange.text.substring(0, targetPos);

            // 如果搜索字符串过长，直接跳转到文档末尾
            // If search string is too long, jump to document end
            if (textBefore.length > MAX_SEARCH_LENGTH) {
              console.warn(
                `搜索字符串过长 (${textBefore.length} > ${MAX_SEARCH_LENGTH})，跳转到文档末尾 / ` +
                  `Search string too long, jumping to document end`
              );
              const bodyEndRange = context.document.body.getRange(Word.RangeLocation.end);
              bodyEndRange.select();
            } else {
              try {
                const searchResults = context.document.body.search(textBefore, {
                  matchCase: true,
                  matchWholeWord: false,
                });
                searchResults.load("items");
                await context.sync();

                if (searchResults.items.length > 0) {
                  // 选中第一个匹配结果的末尾位置
                  // Select the end position of first match result
                  const matchRange = searchResults.items[0].getRange(Word.RangeLocation.end);
                  matchRange.select();
                } else {
                  // 如果搜索失败，回退到文档起始位置
                  // If search fails, fallback to document start
                  console.warn(
                    "无法精确定位到指定位置，回退到文档起始 / Cannot precisely position, fallback to document start"
                  );
                  bodyStartRange.select();
                }
              } catch (searchError: unknown) {
                // 捕获搜索错误（如 SearchStringInvalidOrTooLong），跳转到文档末尾
                // Catch search errors (like SearchStringInvalidOrTooLong), jump to document end
                const errorMessage =
                  searchError instanceof Error ? searchError.message : String(searchError);
                if (
                  errorMessage.includes("SearchStringInvalidOrTooLong") ||
                  errorMessage.includes("TooLong")
                ) {
                  console.warn(
                    `搜索字符串无效或过长，跳转到文档末尾 / Search string invalid or too long, jumping to document end`
                  );
                  const bodyEndRange = context.document.body.getRange(Word.RangeLocation.end);
                  bodyEndRange.select();
                } else {
                  throw searchError;
                }
              }
            }
          }
        }

        await context.sync();
      }
      // 模式3: 相对偏移 / Mode 3: Relative offset
      else if ("relativeOffset" in options) {
        const offset = options.relativeOffset;

        // 获取当前选区位置 / Get current selection position
        // 注意：Selection 本身就是一个 Range，可以直接加载 start 属性
        // Note: Selection itself is a Range, can directly load start property
        selection.load("start");
        await context.sync();

        // 使用 selection.start 作为当前位置
        // Use selection.start as current position
        const currentStart = selection.start;

        // 计算新位置（相对于文档开头）
        // Calculate new position (relative to document start)
        // 注意：selection.start 是绝对位置
        // Note: selection.start is absolute position
        const newPos = currentStart + offset;

        if (newPos < 0) {
          throw new Error(
            "INVALID_PARAM: Relative offset results in negative position. " +
              "Current position: " +
              currentStart +
              ", Offset: " +
              offset
          );
        }

        // 获取文档范围并定位到新位置
        // Get document range and position to new location
        const bodyStartRange = context.document.body.getRange(Word.RangeLocation.start);

        // 如果新位置是 0 或负数，直接选中起始位置
        // If new position is 0 or negative, directly select start position
        if (newPos <= 0) {
          bodyStartRange.select();
        } else {
          // 获取整个文档的文本内容来计算位置
          // Get entire document text content to calculate position
          const bodyRange = context.document.body.getRange(Word.RangeLocation.whole);
          bodyRange.load("text");
          await context.sync();

          // 计算实际可用的位置（不超过文档长度）
          // Calculate actual available position (not exceeding document length)
          const bodyText = bodyRange.text;
          const textLength = bodyText.length;
          const targetPos = Math.max(0, Math.min(newPos, textLength));

          if (targetPos === 0) {
            bodyStartRange.select();
          } else if (targetPos >= textLength) {
            // 定位到文档末尾 / Position to document end
            const bodyEndRange = context.document.body.getRange(Word.RangeLocation.end);
            bodyEndRange.select();
          } else {
            // 使用搜索来定位：搜索目标位置前的文本，然后选中其末尾
            // Use search to position: search text before target position, then select its end

            // Word API 搜索字符串长度限制为 255 个字符
            // Word API search string length limit is 255 characters
            const MAX_SEARCH_LENGTH = 255;
            const textBefore = bodyRange.text.substring(0, targetPos);

            // 如果搜索字符串过长，直接跳转到文档末尾
            // If search string is too long, jump to document end
            if (textBefore.length > MAX_SEARCH_LENGTH) {
              console.warn(
                `搜索字符串过长 (${textBefore.length} > ${MAX_SEARCH_LENGTH})，跳转到文档末尾 / ` +
                  `Search string too long, jumping to document end`
              );
              const bodyEndRange = context.document.body.getRange(Word.RangeLocation.end);
              bodyEndRange.select();
            } else {
              try {
                const searchResults = context.document.body.search(textBefore, {
                  matchCase: true,
                  matchWholeWord: false,
                });
                searchResults.load("items");
                await context.sync();

                if (searchResults.items.length > 0) {
                  // 选中第一个匹配结果的末尾位置
                  // Select the end position of first match result
                  const matchRange = searchResults.items[0].getRange(Word.RangeLocation.end);
                  matchRange.select();
                } else {
                  // 如果搜索失败，回退到文档起始位置
                  // If search fails, fallback to document start
                  console.warn(
                    "无法精确定位到指定位置，回退到文档起始 / Cannot precisely position, fallback to document start"
                  );
                  bodyStartRange.select();
                }
              } catch (searchError: unknown) {
                // 捕获搜索错误（如 SearchStringInvalidOrTooLong），跳转到文档末尾
                // Catch search errors (like SearchStringInvalidOrTooLong), jump to document end
                const errorMessage =
                  searchError instanceof Error ? searchError.message : String(searchError);
                if (
                  errorMessage.includes("SearchStringInvalidOrTooLong") ||
                  errorMessage.includes("TooLong")
                ) {
                  console.warn(
                    `搜索字符串无效或过长，跳转到文档末尾 / Search string invalid or too long, jumping to document end`
                  );
                  const bodyEndRange = context.document.body.getRange(Word.RangeLocation.end);
                  bodyEndRange.select();
                } else {
                  throw searchError;
                }
              }
            }
          }
        }

        await context.sync();
      }
      // 模式4: 语义跳转 / Mode 4: Semantic navigation (WordApiDesktop 1.4)
      // 注意：此功能需要 WordApiDesktop 1.4，仅在 Windows 桌面版 Word 上可用
      // Note: This feature requires WordApiDesktop 1.4, only available on Windows Desktop Word
      // 参考 / Reference:
      // - https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview#methods
      else if ("goTo" in options) {
        const { what, which = "next" } = options.goTo;

        // 运行时检测方法是否存在 / Runtime check if method exists
        const goToMethod = which === "next" ? selection.goToNext : selection.goToPrevious;
        if (typeof goToMethod !== "function") {
          throw new Error(
            `API_NOT_AVAILABLE: goTo mode (goTo${which === "next" ? "Next" : "Previous"}) requires WordApiDesktop 1.4. ` +
              `This API is only available on Windows Desktop Word. ` +
              `Current platform: ${Office.context.platform}. ` +
              `Please use absolutePosition or relativeOffset modes instead.`
          );
        }

        // 使用 goToNext 或 goToPrevious / Use goToNext or goToPrevious
        // eslint-disable-next-line @typescript-eslint/no-explicit-any -- Word API enum type compatibility
        const range = goToMethod.call(selection, what as any);

        // 选中返回的 Range / Select the returned Range
        range.select();

        await context.sync();
      }

      // 加载并返回选区信息 / Load and return selection info
      // Note: 'type' property requires WordApiDesktop 1.4 (Windows Desktop only)
      selection.load(["text", "isEmpty", "start", "end", "type"]);
      await context.sync();

      return buildSelectionInfo(selection);
    });
  } catch (error) {
    console.error("移动光标失败 / Failed to move cursor:", error);
    throw error;
  }
}

/**
 * 3. expandSelection - 扩展选区 / Expand Selection
 *
 * 将选区扩展到指定单位
 * Expands the selection to the specified unit
 *
 * @param options - 扩展选项 / Expansion options
 * @returns Promise<SelectionInfo> 扩展后的选区信息 / Selection info after expansion
 *
 * @remarks
 * 此函数将当前选区（或光标）扩展到指定的单位
 * This function expands the current selection (or cursor) to the specified unit
 *
 * 方向说明 / Direction Description:
 * - "forward": 从选区结束位置向后扩展 / Expand from end of selection
 * - "backward": 从选区起始位置向前扩展 / Expand from start of selection
 * - "both": 双向扩展（光标模式下等同于 forward）/ Bidirectional expansion (equals forward in cursor mode)
 *
 * @example
 * ```typescript
 * // 向前扩展到整个单词 / Expand forward to entire word
 * await expandSelection({ unit: "Word", direction: "forward" });
 *
 * // 向后扩展到整个段落 / Expand backward to entire paragraph
 * await expandSelection({ unit: "Paragraph", direction: "backward" });
 *
 * // 扩展到整个行 / Expand to entire line
 * await expandSelection({ unit: "Line" });
 * ```
 *
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview | Word.Selection.expand()}
 */
export async function expandSelection(options: ExpandSelectionOptions): Promise<SelectionInfo> {
  // 注意：此功能需要 WordApiDesktop 1.4，仅在 Windows 桌面版 Word 上可用
  // Note: This feature requires WordApiDesktop 1.4, only available on Windows Desktop Word
  const { unit, direction = "forward" } = options;

  try {
    return await Word.run(async (context) => {
      // eslint-disable-next-line @typescript-eslint/no-explicit-any -- getSelection() returns Selection type with special methods
      const selection = context.document.getSelection() as any;

      // 运行时检测 expand 方法是否存在 / Runtime check if expand method exists
      if (typeof selection.expand !== "function") {
        throw new Error(
          `API_NOT_AVAILABLE: Selection.expand() requires WordApiDesktop 1.4. ` +
            `This API is only available on Windows Desktop Word. ` +
            `Current platform: ${Office.context.platform}.`
        );
      }

      // 检查当前选区状态 / Check current selection state
      selection.load("isEmpty");
      await context.sync();

      // 使用 expand() 方法 / Use expand() method
      if (selection.isEmpty && direction === "both") {
        // 光标模式下，双向扩展等同于向前扩展
        // In cursor mode, bidirectional expansion equals forward expansion
        selection.expand(unit);
        await context.sync();
      } else if (direction === "forward") {
        // 向前扩展 / Expand forward
        selection.expand(unit);
        await context.sync();
      } else if (direction === "backward") {
        // 向后扩展（需要先折叠到起始位置）
        // Expand backward (need to collapse to start first)
        selection.collapse("Start");
        await context.sync();
        selection.expand(unit);
        await context.sync();
      }

      // 加载并返回选区信息 / Load and return selection info
      // Note: 'type' property requires WordApiDesktop 1.4 (Windows Desktop only)
      selection.load(["text", "isEmpty", "start", "end", "type"]);
      await context.sync();

      return buildSelectionInfo(selection);
    });
  } catch (error) {
    console.error("扩展选区失败 / Failed to expand selection:", error);
    throw error;
  }
}

/**
 * 4. collapseSelection - 折叠选区到光标 / Collapse Selection to Cursor
 *
 * 将选区折叠为光标点（默认折叠到结束位置）
 * Collapses selection to a cursor point (defaults to end position)
 *
 * @returns Promise<SelectionInfo> 折叠后的选区信息 / Selection info after collapse
 *
 * @remarks
 * 此函数将当前选区折叠为一个光标点
 * This function collapses the current selection to a single cursor point
 *
 * 默认行为：折叠到选区的结束位置（最常用）
 * Default behavior: Collapse to end of selection (most common)
 *
 * @example
 * ```typescript
 * // 折叠选区到光标 / Collapse selection to cursor
 * await collapseSelection();
 *
 * // 组合使用：移动 → 扩展 → 折叠 / Combined: move → expand → collapse
 * await moveCursor({ goTo: { what: 'Line', which: 'next' } });
 * await expandSelection({ unit: 'Word' });
 * await collapseSelection();
 * ```
 *
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview | Word.Selection.collapse()}
 */
export async function collapseSelection(): Promise<SelectionInfo> {
  // 注意：此功能需要 WordApiDesktop 1.4，仅在 Windows 桌面版 Word 上可用
  // Note: This feature requires WordApiDesktop 1.4, only available on Windows Desktop Word
  try {
    return await Word.run(async (context) => {
      // eslint-disable-next-line @typescript-eslint/no-explicit-any -- getSelection() returns Selection type with special methods
      const selection = context.document.getSelection() as any;

      // 运行时检测 collapse 方法是否存在 / Runtime check if collapse method exists
      if (typeof selection.collapse !== "function") {
        throw new Error(
          `API_NOT_AVAILABLE: Selection.collapse() requires WordApiDesktop 1.4. ` +
            `This API is only available on Windows Desktop Word. ` +
            `Current platform: ${Office.context.platform}.`
        );
      }

      // 折叠到结束位置（最常用）/ Collapse to end position (most common)
      selection.collapse("End");

      // 加载并返回选区信息 / Load and return selection info
      selection.load(["isEmpty", "start", "end", "type"]);
      await context.sync();

      return {
        isEmpty: true,
        type: "InsertionPoint" as const,
        start: selection.start,
        end: selection.end,
      };
    });
  } catch (error) {
    console.error("折叠选区失败 / Failed to collapse selection:", error);
    throw error;
  }
}

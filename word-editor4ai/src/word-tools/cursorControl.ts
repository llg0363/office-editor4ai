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
 * - 请使用 goTo、absolutePosition 或 relativeOffset 模式
 * - Please use goTo, absolutePosition, or relativeOffset modes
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
 * { goTo: { what, which?, count? } }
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
        which?: "next" | "previous" | "absolute";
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
      const selection = context.document.getSelection();

      // 加载选区属性 / Load selection properties
      // eslint-disable-next-line office-addins/no-navigational-load -- 必须加载选区属性 / Must load selection properties
      selection.load(["text", "isEmpty", "start", "end", "type"]);
      await context.sync();

      return {
        isEmpty: selection.isEmpty,
        type: selection.type,
        start: selection.start,
        end: selection.end,
        text: selection.text,
      };
    });
  } catch (error) {
    console.error("获取选区信息失败 / Failed to get selection info:", error);
    throw error;
  }
}

/**
 * 2. moveCursor - 统一的光标移动工具 / Unified Cursor Movement Tool
 *
 * 移动光标或定位到指定位置（支持 3 种模式）
 * Moves cursor or positions to specified location (supports 3 modes)
 *
 * @param options - 移动选项 / Movement options
 * @returns Promise<SelectionInfo> 移动后的选区信息 / Selection info after movement
 *
 * @remarks
 * 此函数支持 3 种移动模式，通过参数类型区分
 * This function supports 3 movement modes, distinguished by parameter types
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
 * await moveCursor({ goTo: { what: "Table", which: "next", count: 1 } });
 * ```
 *
 * 平台要求 / Platform Requirements:
 * - WordApi 1.1+: absolutePosition, relativeOffset (all platforms)
 * - WordApiDesktop 1.4: goTo mode (Desktop only - Windows)
 *
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview | Word.Selection API}
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/word/word.range?view=word-js-preview | Word.Range API}
 */
export async function moveCursor(options: MoveCursorOptions): Promise<SelectionInfo> {
  try {
    return await Word.run(async (context) => {
      const selection = context.document.getSelection();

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
            "Reference: https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview"
        );
      }
      // 模式2: 绝对位置 / Mode 2: Absolute position
      else if ("absolutePosition" in options) {
        const pos = options.absolutePosition;

        // 使用 Document.getBody().getRange() 获取指定位置的 Range，然后选中
        // Use Document.getBody().getRange() to get Range at position, then select
        const range = context.document.body.getRange(pos, pos);
        range.select();

        await context.sync();
      }
      // 模式3: 相对偏移 / Mode 3: Relative offset
      else if ("relativeOffset" in options) {
        const offset = options.relativeOffset;

        // 获取当前选区位置 / Get current selection position
        const currentRange = selection.getRange();
        // eslint-disable-next-line office-addins/no-navigational-load -- 必须加载位置信息 / Must load position info
        currentRange.load("start");
        await context.sync();

        const newPos = currentRange.start + offset;

        if (newPos < 0) {
          throw new Error(
            "INVALID_PARAM: Relative offset results in negative position. " +
              "Current position: " +
              currentRange.start +
              ", Offset: " +
              offset
          );
        }

        // 获取新位置的 Range 并选中 / Get Range at new position and select
        const range = context.document.body.getRange(newPos, newPos);
        range.select();

        await context.sync();
      }
      // 模式4: 语义跳转 / Mode 4: Semantic navigation (WordApiDesktop 1.4)
      else if ("goTo" in options) {
        // 平台检测 / Platform detection
        if (!isSelectionApiAvailable()) {
          throw new Error(
            "PLATFORM_NOT_SUPPORTED: goTo mode requires WordApiDesktop 1.4 (Windows Desktop only). " +
              "Current platform: " +
              Office.context.platform +
              ". " +
              "Please use absolutePosition or relativeOffset modes instead, or run on Windows Desktop."
          );
        }

        const { what, which = "next", count = 1 } = options.goTo;

        // 映射 GoToTargetType 到 Word.GoToItem / Map GoToTargetType to Word.GoToItem
        const whatMap: Record<GoToTargetType, Word.GoToItem> = {
          Page: "Page",
          Section: "Section",
          Heading: "Heading",
          Line: "Line",
          Table: "Table",
          Comment: "Comment",
          Bookmark: "Bookmark",
          Field: "Field",
          Graphic: "Graphic",
          Equation: "Equation",
          Endnote: "Endnote",
          Footnote: "Footnote",
        };

        // 映射方向到 Word.GoToDirection / Map direction to Word.GoToDirection
        const whichMap: Record<string, Word.GoToDirection> = {
          next: "Next",
          previous: "Previous",
          absolute: "Absolute",
        };

        const wordWhat = whatMap[what];
        const wordWhich = whichMap[which];

        // 使用 Selection.goTo() 方法 / Use Selection.goTo() method
        // 参考 / Reference: https://learn.microsoft.com/en-us/javascript/api/word/word.selection?view=word-js-preview
        selection.goTo(wordWhat, wordWhich, count);

        await context.sync();
      }

      // 加载并返回选区信息 / Load and return selection info
      // eslint-disable-next-line office-addins/no-navigational-load -- 必须加载选区属性 / Must load selection properties
      selection.load(["text", "isEmpty", "start", "end", "type"]);
      await context.sync();

      return {
        isEmpty: selection.isEmpty,
        type: selection.type,
        start: selection.start,
        end: selection.end,
        text: selection.text,
      };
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
  // 平台检测 / Platform detection
  if (!isSelectionApiAvailable()) {
    throw new Error(
      "PLATFORM_NOT_SUPPORTED: Selection control API is only available on Word Desktop (Windows). " +
        "Current platform: " +
        Office.context.platform
    );
  }

  const { unit, direction = "forward" } = options;

  try {
    return await Word.run(async (context) => {
      const selection = context.document.getSelection();

      // 检查当前选区状态 / Check current selection state
      // eslint-disable-next-line office-addins/no-navigational-load -- 必须加载 isEmpty 属性 / Must load isEmpty property
      selection.load("isEmpty");
      await context.sync();

      if (selection.isEmpty && direction === "both") {
        // 光标模式下，双向扩展等同于向前扩展
        // In cursor mode, bidirectional expansion equals forward expansion
        selection.expand(unit);
      } else if (direction === "forward") {
        // 向前扩展 / Expand forward
        selection.expand(unit);
      } else if (direction === "backward") {
        // 向后扩展（需要先折叠到起始位置）
        // Expand backward (need to collapse to start first)
        selection.collapse("Start");
        await context.sync();
        selection.expand(unit);
      }

      // 加载并返回选区信息 / Load and return selection info
      // eslint-disable-next-line office-addins/no-navigational-load -- 必须加载选区属性 / Must load selection properties
      selection.load(["text", "isEmpty", "start", "end", "type"]);
      await context.sync();

      return {
        isEmpty: selection.isEmpty,
        type: selection.type,
        start: selection.start,
        end: selection.end,
        text: selection.text,
      };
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
  // 平台检测 / Platform detection
  if (!isSelectionApiAvailable()) {
    throw new Error(
      "PLATFORM_NOT_SUPPORTED: Selection control API is only available on Word Desktop (Windows). " +
        "Current platform: " +
        Office.context.platform
    );
  }

  try {
    return await Word.run(async (context) => {
      const selection = context.document.getSelection();

      // 折叠到结束位置（最常用）/ Collapse to end position (most common)
      selection.collapse("End");

      // 加载并返回选区信息 / Load and return selection info
      // eslint-disable-next-line office-addins/no-navigational-load -- 必须加载选区属性 / Must load selection properties
      selection.load(["isEmpty", "start", "end", "type"]);
      await context.sync();

      return {
        isEmpty: true,
        type: "InsertionPoint",
        start: selection.start,
        end: selection.end,
      };
    });
  } catch (error) {
    console.error("折叠选区失败 / Failed to collapse selection:", error);
    throw error;
  }
}

// ============================================================================
// 辅助函数 / Helper Functions
// ============================================================================

/**
 * 检测 Selection API 是否可用
 * Check if Selection API is available
 *
 * @returns boolean API 是否可用 / Whether API is available
 *
 * @remarks
 * Word.Selection API 需要 WordApiDesktop 1.4 且仅在桌面版 Windows 可用
 * Word.Selection API requires WordApiDesktop 1.4 and is only available on Windows Desktop
 *
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/requirement-sets/word/word-api-desktop-1.4-requirement-set?view=word-js-preview | WordApiDesktop 1.4}
 */
function isSelectionApiAvailable(): boolean {
  return (
    Office.context.requirements.isSetSupported("WordApi", "1.4") &&
    Office.context.platform === Office.PlatformType.PC
  );
}

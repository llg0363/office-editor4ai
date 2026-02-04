/**
 * 文件名: selectText.ts
 * 作者: JQQ
 * 创建日期: 2025/01/15
 * 最后修改日期: 2025/01/15
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: 根据文本内容选中该文本所在的区域
 */

// ============================================================================
// 类型定义 / Type Definitions
// ============================================================================

/**
 * Word API 搜索字符串长度限制 / Word API search string length limit
 */
const MAX_SEARCH_LENGTH = 255;

/**
 * 搜索选项 / Search Options
 */
export interface SelectTextSearchOptions {
  /** 是否区分大小写 / Match case */
  matchCase?: boolean;
  /** 是否全字匹配 / Match whole word */
  matchWholeWord?: boolean;
  /** 是否使用通配符 / Use wildcards */
  matchWildcards?: boolean;
}

/**
 * 选中文本选项 / Select Text Options
 */
export interface SelectTextOptions {
  /** 要搜索的文本 / Text to search for */
  searchText: string;
  /** 搜索选项 / Search options */
  searchOptions?: SelectTextSearchOptions;
  /** 选择模式 / Selection mode (default: "select") */
  selectionMode?: "select" | "start" | "end";
  /** 选择第几个匹配项 / Select which match (1-based, default: 1) */
  selectIndex?: number;
}

/**
 * 选中文本结果 / Select Text Result
 */
export interface SelectTextResult {
  /** 是否成功选中 / Success */
  success: boolean;
  /** 找到的匹配项数量 / Number of matches found */
  matchCount: number;
  /** 选中的匹配项索引 / Index of selected match (1-based) */
  selectedIndex: number;
  /** 选中的文本 / Selected text */
  selectedText: string;
  /** 选区信息 / Selection info */
  selectionInfo?: {
    /** 选区类型 / Selection type */
    type: "Normal" | "NoSelection" | "InsertionPoint";
    /** 选区起始位置 / Start position */
    start?: number;
    /** 选区结束位置 / End position */
    end?: number;
    /** 选区文本 / Selection text */
    text?: string;
    /** 是否为空 / Is empty */
    isEmpty: boolean;
  };
}

// ============================================================================
// 工具函数实现 / Tool Function Implementation
// ============================================================================

/**
 * 根据文本选中该文本所在的区域 / Select text by searching for it in the document
 *
 * @param options - 选中文本选项 / Select text options
 * @returns Promise<SelectTextResult> 选中文本结果 / Select text result
 *
 * @remarks
 * 此函数在文档中搜索指定文本，并选中第 N 个匹配项（默认第 1 个）
 * This function searches for specified text in the document and selects the Nth match (default: 1st)
 *
 * 功能特点 / Features:
 * - 支持多种搜索选项（区分大小写、全字匹配、通配符） / Supports various search options
 * - 支持选择第 N 个匹配项 / Supports selecting the Nth match
 * - 返回选区详细信息 / Returns detailed selection information
 * - 自动导航到选中位置 / Automatically navigates to the selected location
 *
 * @example
 * ```typescript
 * // 选中第一个匹配的文本
 * const result = await selectText({
 *   searchText: "Hello World",
 *   selectionMode: "select"
 * });
 * console.log(`选中了: ${result.selectedText}`);
 *
 * // 选中第二个匹配项（不区分大小写）
 * const result2 = await selectText({
 *   searchText: "test",
 *   searchOptions: { matchCase: false },
 *   selectIndex: 2,
 *   selectionMode: "select"
 * });
 * ```
 *
 * @see {@link https://learn.microsoft.com/en-us/javascript/api/word/word.range?view=word-js-preview#methods | Word.Range API}
 */
export async function selectText(options: SelectTextOptions): Promise<SelectTextResult> {
  const { searchText, searchOptions = {}, selectionMode = "select", selectIndex = 1 } = options;

  // 验证搜索文本长度 / Validate search text length
  if (searchText.length > MAX_SEARCH_LENGTH) {
    console.error(
      `搜索文本过长 (${searchText.length} > ${MAX_SEARCH_LENGTH}) / ` +
        `Search text too long (${searchText.length} > ${MAX_SEARCH_LENGTH})`
    );
    throw new Error(
      `搜索文本长度不能超过 ${MAX_SEARCH_LENGTH} 字符 / Search text length cannot exceed ${MAX_SEARCH_LENGTH} characters`
    );
  }

  try {
    return await Word.run(async (context) => {
      // 1. 在文档 body 中搜索文本 / Search for text in document body
      const searchResults = context.document.body.search(searchText, {
        matchCase: searchOptions.matchCase ?? false,
        matchWholeWord: searchOptions.matchWholeWord ?? false,
        matchWildcards: searchOptions.matchWildcards ?? false,
      });

      // 2. 加载搜索结果 / Load search results
      searchResults.load("items");
      await context.sync();

      // 3. 检查是否找到匹配项 / Check if any matches found
      const matchCount = searchResults.items.length;

      if (matchCount === 0) {
        return {
          success: false,
          matchCount: 0,
          selectedIndex: 0,
          selectedText: "",
        };
      }

      // 4. 验证 selectIndex / Validate selectIndex
      const index = Math.max(1, Math.min(selectIndex, matchCount));
      const targetRange = searchResults.items[index - 1];

      // 5. 加载目标范围属性 / Load target range properties
      targetRange.load(["text", "start", "end"]);
      await context.sync();

      // 6. 选中目标范围 / Select target range
      // eslint-disable-next-line @typescript-eslint/no-explicit-any -- Word.SelectionMode enum compatibility
      targetRange.select(selectionMode as any);
      await context.sync();

      // 7. 获取选区信息 / Get selection info after selection
      // eslint-disable-next-line @typescript-eslint/no-explicit-any -- Selection type has 'type' property at runtime but not in TypeScript types
      const selection = context.document.getSelection() as any;
      // Note: 'type' property requires WordApiDesktop 1.4 (Windows Desktop only)
      selection.load(["type", "text", "start", "end", "isEmpty"]);
      await context.sync();

      // 推断选区类型（兼容不支持 Selection.type 的平台）
      // Infer selection type (compatible with platforms that don't support Selection.type)
      let selectionType: "Normal" | "NoSelection" | "InsertionPoint";
      if (selection.type != null) {
        selectionType = selection.type;
      } else {
        // 降级：基于 isEmpty 推断类型（Word Online / Mac）
        selectionType = selection.isEmpty ? "InsertionPoint" : "Normal";
      }

      // 规范化 start/end 值（修复 Mac 平台可能返回 start > end 的问题）
      // Normalize start/end values (fix Mac platform may return start > end)
      let start = selection.start;
      let end = selection.end;
      if (start > end) {
        [start, end] = [end, start];
      }
      if (selection.isEmpty && start !== end) {
        end = start;
      }

      // 8. 返回结果 / Return result
      return {
        success: true,
        matchCount,
        selectedIndex: index,
        selectedText: targetRange.text || "",
        selectionInfo: {
          type: selectionType,
          text: selection.text,
          start,
          end,
          isEmpty: selection.isEmpty,
        },
      };
    });
  } catch (error) {
    console.error("选中文本失败 / Failed to select text:", error);
    throw error;
  }
}

/**
 * 文件名: styleUtils.ts
 * 描述: 样式应用工具函数
 *
 * Word API 有两个样式属性：
 * - range.style / paragraph.style — 用于自定义样式和本地化名称
 * - range.styleBuiltIn / paragraph.styleBuiltIn — 用于内置样式，跨语言环境通用
 *
 * 对于内置样式（如 Heading 1-9, Normal, Strong, Emphasis 等），
 * 必须使用 styleBuiltIn，否则在非英语环境下 range.style = "Heading 2" 会抛 InvalidArgument。
 * styleBuiltIn 的值格式为 PascalCase 无空格，如 "Heading2"（不是 "Heading 2"）。
 *
 * 对于自定义样式，使用 range.style = styleName。
 *
 * @see https://learn.microsoft.com/en-us/javascript/api/word/word.range
 * @see https://learn.microsoft.com/en-us/javascript/api/word/word.builtinstylename
 */

/**
 * 将样式名转换为 BuiltInStyleName 枚举值（如果是内置样式）。
 * 输入："Heading 2" → 输出："Heading2"
 * 输入："MyCustomStyle" → 输出：undefined
 *
 * Convert a style name to a BuiltInStyleName enum value, if it matches a built-in style.
 * Input: "Heading 2" → Output: "Heading2"
 * Input: "MyCustomStyle" → Output: undefined
 */
export function toBuiltInStyleName(styleName: string): string | undefined {
  // 移除空格以匹配 BuiltInStyleName 格式: "Heading 2" → "Heading2"
  const normalized = styleName.replace(/\s+/g, "");

  // 使用运行时 Word.BuiltInStyleName 枚举检查（生产环境）
  // Use runtime Word.BuiltInStyleName enum check (production environment)
  if (typeof Word !== "undefined" && Word.BuiltInStyleName) {
    const values = Object.values(Word.BuiltInStyleName);
    const match = values.find(
      (v) => typeof v === "string" && v.toLowerCase() === normalized.toLowerCase()
    );
    if (match) return match as string;
  }

  return undefined;
}

/**
 * 将样式应用到范围（Range）
 *
 * 自动检测是否为内置样式：
 * - 内置样式 → 使用 range.styleBuiltIn（跨语言环境安全）
 * - 自定义样式 → 使用 range.style
 *
 * 此函数是同步的，可以在 insertText 后的同一批次中调用，无需中间 sync。
 * This function is synchronous and can be called in the same batch as insertText.
 *
 * @param range - 要应用样式的范围
 * @param styleName - 样式名称（如 "Heading 2", "Normal", "Strong", "MyCustomStyle"）
 */
export function applyStyleToRange(range: Word.Range, styleName: string): void {
  const builtInName = toBuiltInStyleName(styleName);
  if (builtInName) {
    range.styleBuiltIn = builtInName as Word.BuiltInStyleName;
  } else {
    range.style = styleName;
  }
}

/**
 * 将样式应用到段落（Paragraph）
 *
 * 自动检测是否为内置样式：
 * - 内置样式 → 使用 paragraph.styleBuiltIn（跨语言环境安全）
 * - 自定义样式 → 使用 paragraph.style
 *
 * @param paragraph - 要应用样式的段落
 * @param styleName - 样式名称
 */
export function applyStyleToParagraph(paragraph: Word.Paragraph, styleName: string): void {
  const builtInName = toBuiltInStyleName(styleName);
  if (builtInName) {
    paragraph.styleBuiltIn = builtInName as Word.BuiltInStyleName;
  } else {
    paragraph.style = styleName;
  }
}

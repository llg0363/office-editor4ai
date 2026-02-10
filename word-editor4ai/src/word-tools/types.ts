/**
 * 文件名: types.ts
 * 作者: JQQ
 * 创建日期: 2025/12/02
 * 最后修改日期: 2025/01/08
 * 版权: 2023 JQQ. All rights reserved.
 * 描述: Word 工具集公共类型定义
 */

// ============================================================================
// 从 Zod schemas 推断的类型（通过 protocol.ts 重导出）
// Types inferred from Zod schemas (re-exported via protocol.ts)
// ============================================================================

// 直接重导出所有 protocol 类型
// Directly re-export all protocol types
export {
  // Content types
  type ParagraphElement,
  type InlinePictureElement,
  type TableCellInfo,
  type TableElement,
  type ContentControlElement,
  type AnyContentElement,
  type ContentInfo,
  type ContentMetadata,
  type GetContentOptions,
  // Socket.IO event types
  type GetSelectedContentRequest,
  type GetSelectedContentResponse,
  type InsertTextRequest,
  type InsertTextResponse,
  type TextFormat,
  type ReplaceContent,
  type ReplaceSelectionRequest,
  type ReplaceSelectionResponse,
  // Base types
  type BaseRequest,
  type BaseResponse,
  type ErrorResponse,
  // ImageData - 使用 ProtocolImageData 避免与浏览器全局 ImageData 冲突
  type ProtocolImageData,
} from "../socketio/types/protocol";

// 为了向后兼容，将 ProtocolImageData 重导出为 ImageData
// For backward compatibility, re-export ProtocolImageData as ImageData
export { type ProtocolImageData as ImageData } from "../socketio/types/protocol";

// 为内部扩展类型导入基础类型
// Import base types for internal extension types
import type {
  ParagraphElement,
  TableElement,
  ContentControlElement,
  InlinePictureElement,
  ProtocolImageData,
} from "@/socketio/types/protocol";

// ============================================================================
// Additional types not covered by Zod schemas (Office-specific, enums, etc.)
// ============================================================================

/**
 * 内容元素基础信息 / Base Content Element Info
 */
export interface ContentElement {
  /** 元素唯一标识 / Element unique ID */
  id: string;
  /** 元素类型 / Element type */
  type: ContentElementType;
  /** 文本内容 / Text content */
  text?: string;
  /** 元数据 / Metadata */
  metadata?: Record<string, unknown>;
}

/**
 * 段落元素扩展（包含 listLevel） / Paragraph Element with listLevel
 */
export interface ParagraphElementWithListLevel extends ParagraphElement {
  /** 列表级别 / List level */
  listLevel?: number;
}

/**
 * 图片元素 / Image Element
 */
export interface ImageElement extends ContentElement {
  type: "Image";
  /** 宽度（磅）/ Width in points */
  width?: number;
  /** 高度（磅）/ Height in points */
  height?: number;
  /** 替代文本 / Alt text */
  altText?: string;
  /** 超链接 / Hyperlink */
  hyperlink?: string;
  /** Base64 编码（可选）/ Base64 encoding (optional) */
  base64?: string;
}

/**
 * 文本框元素 / Text Box Element
 */
export interface TextBoxElement extends ContentElement {
  type: "TextBox";
  /** 名称 / Name */
  name?: string;
  /** 宽度（磅）/ Width in points */
  width?: number;
  /** 高度（磅）/ Height in points */
  height?: number;
  /** 左边距（磅）/ Left position in points */
  left?: number;
  /** 上边距（磅）/ Top position in points */
  top?: number;
  /** 旋转角度 / Rotation in degrees */
  rotation?: number;
  /** 是否可见 / Visible */
  visible?: boolean;
  /** 是否锁定纵横比 / Lock aspect ratio */
  lockAspectRatio?: boolean;
  /** 文本框内的段落列表 / Paragraphs in text box */
  paragraphs?: ParagraphElement[];
}

/**
 * 内容元素类型 / Content Element Type
 */
export type ContentElementType =
  | "Paragraph"
  | "Table"
  | "Image"
  | "ContentControl"
  | "InlinePicture"
  | "TextBox"
  | "Unknown";

/**
 * 所有内容元素的联合类型（包含扩展类型）/ Union type with extended types
 */
export type AnyContentElementExtended =
  | ParagraphElementWithListLevel
  | TableElement
  | ImageElement
  | ContentControlElement
  | InlinePictureElement
  | TextBoxElement
  | ContentElement;

/**
 * Word-specific content element type (internal use only)
 * Word 专用的内容元素类型（仅内部使用）
 *
 * This is used for internal Word operations where we need Word-specific types
 * like 'Paragraph', 'InlinePicture', 'Table', 'ContentControl'
 * 用于内部 Word 操作，需要 Word 特定类型如 'Paragraph', 'InlinePicture', 'Table', 'ContentControl'
 */
export type WordContentElement =
  | ParagraphElement
  | InlinePictureElement
  | TableElement
  | ContentControlElement;

/**
 * Word-specific content info type (internal use only)
 * Word 专用的内容信息类型（仅内部使用）
 *
 * This is used by internal word-tools functions that work with Word-specific types
 * 用于内部 word-tools 函数，使用 Word 特定类型
 */
export interface WordContentInfo {
  /** 文本内容 / Text content */
  text: string;
  /** 内容元素列表（Word 特定类型）/ Content elements (Word-specific types) */
  elements: WordContentElement[];
  /** 元数据 / Metadata */
  metadata?: {
    /** 是否为空 / Is empty */
    isEmpty: boolean;
    /** 字符数 / Character count */
    characterCount: number;
    /** 段落数 / Paragraph count */
    paragraphCount: number;
    /** 表格数 / Table count */
    tableCount?: number;
    /** 图片数 / Image count */
    imageCount?: number;
  };
}

/**
 * 页面信息 / Page Info
 */
export interface PageInfo {
  /** 页面索引（从0开始）/ Page index (0-based) */
  index: number;
  /** 页面内的内容元素 / Content elements in the page */
  elements: WordContentElement[];
  /** 页面的完整文本 / Complete text of the page */
  text?: string;
}

/**
 * 页面统计信息 / Page Statistics
 *
 * @remarks
 * 包含页面级别的详细统计信息，用于分析页面内容构成
 * Contains detailed page-level statistics for analyzing page content composition
 */
export interface PageStats {
  /** 页面索引（从0开始）/ Page index (0-based) */
  pageIndex: number;
  /** 元素总数 / Total element count */
  elementCount: number;
  /** 字符数 / Character count */
  characterCount: number;
  /** 段落数 / Paragraph count */
  paragraphCount: number;
  /** 表格数 / Table count */
  tableCount: number;
  /** 图片数 / Image count (including inline pictures) */
  imageCount: number;
  /** 内容控件数 / Content control count */
  contentControlCount: number;
}

/**
 * 范围定位器类型 / Range Locator Type
 */
export type RangeLocatorType = "bookmark" | "heading" | "paragraph" | "section" | "contentControl";

/**
 * 书签定位器 / Bookmark Locator
 */
export interface BookmarkLocator {
  type: "bookmark";
  /** 书签名称 / Bookmark name */
  name: string;
}

/**
 * 标题定位器 / Heading Locator
 */
export interface HeadingLocator {
  type: "heading";
  /** 标题文本（精确匹配或部分匹配）/ Heading text (exact or partial match) */
  text?: string;
  /** 标题级别（1-9）/ Heading level (1-9) */
  level?: number;
  /** 标题索引（从0开始，同级别中的第几个）/ Heading index (0-based, which one among same level) */
  index?: number;
}

/**
 * 段落定位器 / Paragraph Locator
 */
export interface ParagraphLocator {
  type: "paragraph";
  /** 段落索引（从0开始）/ Paragraph index (0-based) */
  startIndex: number;
  /** 结束段落索引（可选，不指定则只获取单个段落）/ End paragraph index (optional, if not specified, only get single paragraph) */
  endIndex?: number;
}

/**
 * 节定位器 / Section Locator
 */
export interface SectionLocator {
  type: "section";
  /** 节索引（从0开始）/ Section index (0-based) */
  index: number;
}

/**
 * 内容控件定位器 / Content Control Locator
 */
export interface ContentControlLocator {
  type: "contentControl";
  /** 控件标题 / Control title */
  title?: string;
  /** 控件标签 / Control tag */
  tag?: string;
  /** 控件索引（从0开始）/ Control index (0-based) */
  index?: number;
}

/**
 * 范围定位器联合类型 / Range Locator Union Type
 */
export type RangeLocator =
  | BookmarkLocator
  | HeadingLocator
  | ParagraphLocator
  | SectionLocator
  | ContentControlLocator;

/**
 * 页眉页脚类型 / Header Footer Type
 */
export enum HeaderFooterType {
  /** 首页 / First page */
  FirstPage = "firstPage",
  /** 奇数页 / Odd pages */
  OddPages = "oddPages",
  /** 偶数页 / Even pages */
  EvenPages = "evenPages",
}

/**
 * 单个页眉或页脚的内容信息 / Single Header or Footer Content Info
 */
export interface HeaderFooterContentItem {
  /** 类型 / Type */
  type: HeaderFooterType;
  /** 是否存在 / Exists */
  exists: boolean;
  /** 文本内容 / Text content */
  text?: string;
  /** 内容元素列表 / Content elements list */
  elements?: WordContentElement[];
  /** 是否链接到上一节 / Link to previous section */
  linkToPrevious?: boolean;
}

/**
 * 单个节的页眉页脚信息 / Single Section Header Footer Info
 */
export interface SectionHeaderFooterInfo {
  /** 节索引（从0开始）/ Section index (0-based) */
  sectionIndex: number;
  /** 页眉列表 / Headers list */
  headers: HeaderFooterContentItem[];
  /** 页脚列表 / Footers list */
  footers: HeaderFooterContentItem[];
  /** 是否首页不同 / Different first page */
  differentFirstPage: boolean;
  /** 是否奇偶页不同 / Different odd and even pages */
  differentOddAndEven: boolean;
}

/**
 * 文档所有页眉页脚信息 / Document All Headers Footers Info
 */
export interface DocumentHeaderFooterInfo {
  /** 所有节的页眉页脚信息 / All sections header footer info */
  sections: SectionHeaderFooterInfo[];
  /** 文档总节数 / Total section count */
  totalSections: number;
  /** 元数据 / Metadata */
  metadata?: {
    /** 是否有任何页眉 / Has any header */
    hasAnyHeader: boolean;
    /** 是否有任何页脚 / Has any footer */
    hasAnyFooter: boolean;
    /** 页眉总数 / Total header count */
    totalHeaders: number;
    /** 页脚总数 / Total footer count */
    totalFooters: number;
  };
}

/**
 * 获取页眉页脚内容的选项 / Get Header Footer Content Options
 */
export interface GetHeaderFooterContentOptions {
  /** 指定节索引（可选，不指定则获取所有节）/ Specific section index (optional, get all if not specified) */
  sectionIndex?: number;
  /** 是否包含详细内容元素，默认为 false / Include detailed content elements, default false */
  includeElements?: boolean;
  /** 是否包含元数据统计，默认为 true / Include metadata statistics, default true */
  includeMetadata?: boolean;
}

/**
 * 文本框信息 / Text Box Info
 */
export interface TextBoxInfo {
  /** 文本框唯一标识 / Text box unique ID */
  id: string;
  /** 名称 / Name */
  name?: string;
  /** 文本内容 / Text content */
  text?: string;
  /** 宽度（磅）/ Width in points */
  width?: number;
  /** 高度（磅）/ Height in points */
  height?: number;
  /** 左边距（磅）/ Left position in points */
  left?: number;
  /** 上边距（磅）/ Top position in points */
  top?: number;
  /** 旋转角度 / Rotation in degrees */
  rotation?: number;
  /** 是否可见 / Visible */
  visible?: boolean;
  /** 是否锁定纵横比 / Lock aspect ratio */
  lockAspectRatio?: boolean;
  /** 文本框内的段落列表 / Paragraphs in text box */
  paragraphs?: ParagraphElement[];
}

/**
 * 获取文本框内容的选项 / Get Text Box Content Options
 */
export interface GetTextBoxOptions {
  /** 是否包含文本内容，默认为 true / Include text content, default true */
  includeText?: boolean;
  /** 是否包含段落详情，默认为 false / Include paragraph details, default false */
  includeParagraphs?: boolean;
  /** 是否包含详细的元数据，默认为 false / Include detailed metadata, default false */
  detailedMetadata?: boolean;
  /** 文本内容的最大长度，默认不限制 / Max text length, default unlimited */
  maxTextLength?: number;
}

/**
 * 批注引用范围的位置信息 / Comment Range Location Info
 *
 * @remarks
 * 注意：start、end 等是导航属性，在 Office Add-ins 中加载这些属性会降低性能
 * 但为了提供精确的位置信息，这些属性是必需的
 * Note: start, end etc. are navigation properties, loading them in Office Add-ins will slow down performance
 * But these properties are necessary to provide precise location information
 */
export interface CommentRangeLocation {
  /** 范围样式 / Range style */
  style?: string;
  /** 范围所在段落索引（如果可获取）/ Paragraph index if available */
  paragraphIndex?: number;
  /** 范围起始位置（字符偏移）/ Range start position (character offset) */
  start?: number;
  /** 范围结束位置（字符偏移）/ Range end position (character offset) */
  end?: number;
  /** 故事类型（MainText, Footnotes, Headers 等）/ Story type (MainText, Footnotes, Headers, etc.) */
  storyType?: string;
  /** 文本哈希值，用于识别重复引用 / Text hash for identifying duplicate references */
  textHash?: string;
  /** 文本长度（字符数）/ Text length in characters */
  textLength?: number;
  /** 是否为列表项 / Is list item */
  isListItem?: boolean;
  /** 列表级别（如果是列表项）/ List level if is list item */
  listLevel?: number;
  /** 字体名称 / Font name */
  font?: string;
  /** 字体大小（磅）/ Font size in points */
  fontSize?: number;
  /** 是否加粗 / Is bold */
  isBold?: boolean;
  /** 是否斜体 / Is italic */
  isItalic?: boolean;
  /** 是否有下划线 / Is underlined */
  isUnderlined?: boolean;
  /** 高亮颜色 / Highlight color */
  highlightColor?: string;
}

/**
 * 批注回复信息 / Comment Reply Info
 */
export interface CommentReplyInfo {
  /** 回复唯一标识 / Reply unique ID */
  id: string;
  /** 回复内容 / Reply content */
  content: string;
  /** 回复作者 / Reply author */
  authorName?: string;
  /** 回复作者邮箱 / Reply author email */
  authorEmail?: string;
  /** 回复创建时间 / Reply creation date */
  creationDate?: Date;
}

/**
 * 批注信息 / Comment Info
 */
export interface CommentInfo {
  /** 批注唯一标识 / Comment unique ID */
  id: string;
  /** 批注内容 / Comment content */
  content: string;
  /** 批注作者 / Comment author */
  authorName?: string;
  /** 批注作者邮箱 / Comment author email */
  authorEmail?: string;
  /** 批注创建时间 / Comment creation date */
  creationDate?: Date;
  /** 批注是否已解决 / Comment is resolved */
  resolved?: boolean;
  /** 批注关联的文本 / Comment associated text */
  associatedText?: string;
  /** 批注引用范围的位置信息 / Comment range location info */
  rangeLocation?: CommentRangeLocation;
  /** 批注回复列表 / Comment replies */
  replies?: CommentReplyInfo[];
}

/**
 * 获取批注的选项 / Get Comments Options
 */
export interface GetCommentsOptions {
  /** 是否包含已解决的批注，默认为 true / Include resolved comments, default true */
  includeResolved?: boolean;
  /** 是否包含批注回复，默认为 true / Include comment replies, default true */
  includeReplies?: boolean;
  /** 是否包含关联文本，默认为 true / Include associated text, default true */
  includeAssociatedText?: boolean;
  /** 是否包含详细的元数据，默认为 false / Include detailed metadata, default false */
  detailedMetadata?: boolean;
  /** 文本内容的最大长度，默认不限制 / Max text length, default unlimited */
  maxTextLength?: number;
}

/**
 * Word 下划线类型 / Word Underline Type
 *
 * @remarks
 * 对应 Word.UnderlineType 枚举和所有可能的字符串值
 * Corresponds to Word.UnderlineType enum and all possible string values
 */
export type WordUnderlineType =
  | "Mixed"
  | "None"
  | "Hidden"
  | "DotLine"
  | "Single"
  | "Word"
  | "Double"
  | "Thick"
  | "Dotted"
  | "DottedHeavy"
  | "DashLine"
  | "DashLineHeavy"
  | "DashLineLong"
  | "DashLineLongHeavy"
  | "DotDashLine"
  | "DotDashLineHeavy"
  | "TwoDotDashLine"
  | "TwoDotDashLineHeavy"
  | "Wave"
  | "WaveHeavy"
  | "WaveDouble";

/**
 * 文本格式扩展（包含 Office 特定属性）/ Text Format with Office-specific properties
 *
 * 注意：此接口包含 TextFormat 的所有属性，并添加了 Office 特定的扩展属性
 * Note: This interface includes all TextFormat properties plus Office-specific extensions
 */
export interface TextFormatExtended {
  // 基础属性（来自 TextFormat）/ Base properties (from TextFormat)
  /** 是否加粗 / Bold */
  bold?: boolean;
  /** 是否斜体 / Italic */
  italic?: boolean;
  /** 字体大小 / Font size */
  fontSize?: number;
  /** 字体名称 / Font name */
  fontName?: string;
  /** 颜色（十六进制格式）/ Color (hex format) */
  color?: string;
  /** 下划线类型 / Underline type */
  underline?: WordUnderlineType;
  /** Word 样式名称（如 "Heading 1", "Normal", "Caption"）/ Word style name (e.g., "Heading 1", "Normal", "Caption") */
  styleName?: string;

  // Office 特定扩展属性 / Office-specific extension properties
  /** 高亮颜色 / Highlight color */
  highlightColor?: string;
  /** 删除线 / Strikethrough */
  strikeThrough?: boolean;
  /** 上标 / Superscript */
  superscript?: boolean;
  /** 下标 / Subscript */
  subscript?: boolean;
}

/**
 * 替换选中内容的选项 / Replace Selection Options
 */
export interface ReplaceSelectionOptions {
  /** 文本内容 / Text content */
  text?: string;
  /**
   * 文本格式（可选，不指定则使用原格式或 styleName）
   * Text format (optional, use original format or styleName if not specified)
   *
   * @remarks
   * 优先级：format 优先。如果 format 存在（包括 format.styleName），则使用 format
   * Priority: format takes precedence. If format exists (including format.styleName), use format
   * 如果 format 为空，则使用 styleName（如果提供了）
   * If format is empty, use styleName (if provided)
   * 如果 format 和 styleName 都为空，则使用原选中范围的格式
   * If both format and styleName are empty, use original selection format
   */
  format?: TextFormatExtended;
  /**
   * Word 样式名称（可选，仅在 format 未提供时使用）
   * Word style name (optional, only used when format is not provided)
   *
   * @remarks
   * 这是 format.styleName 的简化版本，用于快速应用样式而不需要指定其他格式属性
   * This is a simplified version of format.styleName, for quickly applying styles without specifying other format properties
   * 示例：replaceSelection({ text: "标题", styleName: "Heading 1" })
   * Example: replaceSelection({ text: "Title", styleName: "Heading 1" })
   */
  styleName?: string;
  /** 图片列表（可选，按顺序插入）/ Image list (optional, insert in order) */
  images?: ProtocolImageData[];
}

/**
 * 插入位置类型 / Insert Location Type
 */
export type InsertLocation = "Start" | "End" | "Before" | "After" | "Replace";

/**
 * 文本环绕方式 / Text Wrapping Type
 * 基于 Word.ShapeTextWrapType / Based on Word.ShapeTextWrapType
 */
export type WrapType =
  | "Inline" // 嵌入型（内联）/ Inline with text
  | "Square" // 四周型环绕 / Square wrapping
  | "Tight" // 紧密型环绕 / Tight wrapping
  | "Through" // 穿越型环绕 / Through wrapping
  | "TopBottom" // 上下型环绕 / Top and bottom wrapping
  | "Behind" // 衬于文字下方 / Behind text
  | "Front"; // 浮于文字上方 / In front of text

// ============================================================================
// Comment Operation Types
// ============================================================================

/**
 * 插入批注的目标范围 / Insert Comment Target
 */
export type InsertCommentTarget =
  | { type: "selection" }
  | {
      type: "searchText";
      searchText: string;
      searchOptions?: {
        matchCase?: boolean;
        matchWholeWord?: boolean;
      };
    };

/**
 * 插入批注选项 / Insert Comment Options
 */
export interface InsertCommentOptions {
  /** 批注文本 / Comment text */
  text: string;
  /** 目标范围（默认当前选区）/ Target range (default: current selection) */
  target?: InsertCommentTarget;
}

/**
 * 插入批注结果 / Insert Comment Result
 */
export interface InsertCommentResult {
  /** 新批注 ID / New comment ID */
  commentId: string;
}

/**
 * 删除批注选项 / Delete Comment Options
 */
export interface DeleteCommentOptions {
  /** 批注 ID / Comment ID */
  commentId: string;
}

/**
 * 删除批注结果 / Delete Comment Result
 */
export interface DeleteCommentResult {
  /** 是否删除成功 / Whether deletion succeeded */
  deleted: boolean;
}

/**
 * 回复批注选项 / Reply Comment Options
 */
export interface ReplyCommentOptions {
  /** 批注 ID / Comment ID */
  commentId: string;
  /** 回复文本 / Reply text */
  text: string;
}

/**
 * 回复批注结果 / Reply Comment Result
 */
export interface ReplyCommentResult {
  /** 新回复 ID / New reply ID */
  replyId: string;
}

/**
 * 解决批注选项 / Resolve Comment Options
 */
export interface ResolveCommentOptions {
  /** 批注 ID / Comment ID */
  commentId: string;
  /** 是否解决 (true) 或取消解决 (false) / Resolve (true) or unresolve (false) */
  resolved: boolean;
}

/**
 * 解决批注结果 / Resolve Comment Result
 */
export interface ResolveCommentResult {
  /** 当前解决状态 / Current resolved state */
  resolved: boolean;
}

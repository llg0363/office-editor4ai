/**
 * Zod v4 Schemas for Word Socket.IO Events
 *
 * This file defines Zod schemas for validating Socket.IO event payloads.
 * All event types are inferred from these schemas using z.infer.
 *
 * @module socketio/schemas/word-schemas
 */

import { z } from "zod";

// ============================================================================
// Base Schemas
// ============================================================================

/**
 * Base request schema for all Word events
 */
export const BaseRequestSchema = z.object({
  requestId: z.string().min(1, "requestId is required"),
  documentUri: z.string().url("documentUri must be a valid URI"),
  timestamp: z.number().int().positive().optional(),
});

/**
 * Base response schema for all Word events
 */
export const BaseResponseSchema = z.object({
  requestId: z.string(),
  success: z.boolean(),
  data: z.unknown().optional(),
  error: z
    .object({
      code: z.string(),
      message: z.string(),
      details: z.unknown().optional(),
    })
    .optional(),
  timestamp: z.number(),
  duration: z.number().optional(),
});

/**
 * Error response schema
 */
export const ErrorResponseSchema = z.object({
  code: z.string(),
  message: z.string(),
  details: z.unknown().optional(),
});

// ============================================================================
// Content Type Schemas
// ============================================================================

/**
 * Content options schema
 */
export const GetContentOptionsSchema = z.object({
  includeText: z.boolean().optional().default(true),
  includeImages: z.boolean().optional().default(true),
  includeTables: z.boolean().optional().default(true),
  includeContentControls: z.boolean().optional().default(true),
  detailedMetadata: z.boolean().optional().default(false),
  maxTextLength: z.number().int().positive().optional(),
});

/**
 * Content metadata schema
 */
export const ContentMetadataSchema = z.object({
  isEmpty: z.boolean(),
  characterCount: z.number().int().nonnegative(),
  paragraphCount: z.number().int().nonnegative(),
  tableCount: z.number().int().nonnegative().optional(),
  imageCount: z.number().int().nonnegative().optional(),
});

/**
 * Paragraph element schema
 */
export const ParagraphElementSchema = z.object({
  id: z.string(),
  type: z.literal("Paragraph"),
  text: z.string().optional(),
  style: z.string().optional(),
  alignment: z.string().optional(),
  firstLineIndent: z.number().optional(),
  leftIndent: z.number().optional(),
  rightIndent: z.number().optional(),
  lineSpacing: z.number().optional(),
  spaceAfter: z.number().optional(),
  spaceBefore: z.number().optional(),
  isListItem: z.boolean().optional(),
});

/**
 * Inline picture element schema
 */
export const InlinePictureElementSchema = z.object({
  id: z.string(),
  type: z.literal("InlinePicture"),
  width: z.number().optional(),
  height: z.number().optional(),
  altText: z.string().optional(),
  hyperlink: z.string().optional(),
});

/**
 * Table cell info schema
 */
export const TableCellInfoSchema = z.object({
  text: z.string().optional(),
  rowIndex: z.number().int().nonnegative(),
  columnIndex: z.number().int().nonnegative(),
  width: z.number().optional(),
});

/**
 * Table element schema
 */
export const TableElementSchema = z.object({
  id: z.string(),
  type: z.literal("Table"),
  rowCount: z.number().int().nonnegative(),
  columnCount: z.number().int().nonnegative(),
  cells: z.array(z.array(TableCellInfoSchema)).optional(),
});

/**
 * Content control element schema
 */
export const ContentControlElementSchema = z.object({
  id: z.string(),
  type: z.literal("ContentControl"),
  text: z.string().optional(),
  title: z.string().optional(),
  tag: z.string().optional(),
  controlType: z.string().optional(),
  cannotDelete: z.boolean().optional(),
  cannotEdit: z.boolean().optional(),
  placeholderText: z.string().optional(),
});

/**
 * Any content element schema (protocol-compliant)
 *
 * NOTE: This uses the generic protocol types from Confluence:
 * - 'text' | 'image' | 'table' | 'other'
 *
 * Word-specific types (Paragraph, InlinePicture, etc.) are mapped to these
 * generic types in the word-tools layer, not in the schema.
 */
export const AnyContentElementSchema = z.discriminatedUnion("type", [
  z.object({
    type: z.literal("text"),
    content: z.any(), // Can contain Paragraph, text string, etc.
  }),
  z.object({
    type: z.literal("image"),
    content: z.any(), // Can contain InlinePicture with base64 data
  }),
  z.object({
    type: z.literal("table"),
    content: z.any(), // Can contain Table with cells
  }),
  z.object({
    type: z.literal("other"),
    content: z.any(), // Can contain ContentControl or other elements
  }),
]);

/**
 * Content info schema
 */
export const ContentInfoSchema = z.object({
  text: z.string(),
  elements: z.array(AnyContentElementSchema),
  metadata: ContentMetadataSchema.optional(),
});

// ============================================================================
// Word Event Schemas
// ============================================================================

/**
 * Request schema for word:get:selectedContent
 */
export const GetSelectedContentRequestSchema = BaseRequestSchema.extend({
  options: GetContentOptionsSchema.optional(),
});

/**
 * Response schema for word:get:selectedContent
 */
export const GetSelectedContentResponseSchema = BaseResponseSchema.extend({
  data: ContentInfoSchema.optional(),
});

/**
 * Text format schema
 */
export const TextFormatSchema = z.object({
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  fontSize: z.number().positive().optional(),
  fontName: z.string().optional(),
  color: z
    .string()
    .regex(/^#[0-9A-Fa-f]{6}$/, "Color must be hex format (#RRGGBB)")
    .optional(),
  underline: z
    .enum([
      "Mixed",
      "None",
      "Hidden",
      "DotLine",
      "Single",
      "Word",
      "Double",
      "Thick",
      "Dotted",
      "DottedHeavy",
      "DashLine",
      "DashLineHeavy",
      "DashLineLong",
      "DashLineLongHeavy",
      "DotDashLine",
      "DotDashLineHeavy",
      "TwoDotDashLine",
      "TwoDotDashLineHeavy",
      "Wave",
      "WaveHeavy",
      "WaveDouble",
    ])
    .optional(),
  styleName: z.string().optional(),
});

/**
 * Selection info schema (lightweight)
 */
export const SelectionInfoSchema = z.object({
  isEmpty: z.boolean(),
  type: z.enum(["NoSelection", "InsertionPoint", "Normal"]),
  start: z.number().int().nonnegative().optional(),
  end: z.number().int().nonnegative().optional(),
  text: z.string().optional(),
});

/**
 * GoTo target type schema for cursor movement
 */
export const GoToTargetTypeSchema = z.enum([
  "Page",
  "Section",
  "Heading",
  "Line",
  "Table",
  "Comment",
  "Bookmark",
  "Field",
  "Graphic",
  "Equation",
  "Endnote",
  "Footnote",
]);

/**
 * Request schema for word:get:selection
 */
export const GetSelectionRequestSchema = BaseRequestSchema;

/**
 * Response schema for word:get:selection
 */
export const GetSelectionResponseSchema = BaseResponseSchema.extend({
  data: SelectionInfoSchema.optional(),
});

/**
 * GoTo target schema for cursor movement
 */
export const GoToTargetSchema = z.object({
  what: GoToTargetTypeSchema,
  which: z.enum(["next", "previous"]).optional().default("next"),
  count: z.number().int().positive().optional(),
});

/**
 * Request schema for word:move:cursor
 */
export const MoveCursorRequestSchema = BaseRequestSchema.extend({
  mode: z.enum(["absolute", "relative", "goTo"]),
  absolutePosition: z.number().int().nonnegative().optional(),
  relativeOffset: z.number().int().optional(),
  goToTarget: GoToTargetSchema.optional(),
}).refine(
  (data) => {
    // Validate that required fields are provided based on mode
    if (data.mode === "absolute") {
      return data.absolutePosition !== undefined;
    }
    if (data.mode === "relative") {
      return data.relativeOffset !== undefined;
    }
    if (data.mode === "goTo") {
      return data.goToTarget !== undefined;
    }
    return true;
  },
  {
    message: "Required fields missing for the specified mode",
    path: ["mode"],
  }
);

/**
 * Response schema for word:move:cursor
 */
export const MoveCursorResponseSchema = BaseResponseSchema.extend({
  data: SelectionInfoSchema.optional(),
});

/**
 * Request schema for word:insert:text
 */
export const InsertTextRequestSchema = BaseRequestSchema.extend({
  text: z.string().min(1, "text is required"),
  location: z.enum(["Cursor", "Start", "End"]).optional().default("Cursor"),
  format: TextFormatSchema.optional(),
});

/**
 * Insert text result schema
 */
export const InsertTextResultSchema = z.object({
  inserted: z.boolean(),
});

/**
 * Response schema for word:insert:text
 */
export const InsertTextResponseSchema = BaseResponseSchema.extend({
  data: InsertTextResultSchema.optional(),
});

/**
 * Image data schema
 */
export const ImageDataSchema = z.object({
  base64: z.string().min(1, "base64 is required"),
  width: z.number().positive().optional(),
  height: z.number().positive().optional(),
  altText: z.string().optional(),
});

/**
 * Replace content schema
 */
export const ReplaceContentSchema = z.object({
  text: z.string().optional(),
  images: z.array(ImageDataSchema).optional(),
  format: TextFormatSchema.optional(),
  /**
   * Word style name (optional, only used when format is not provided)
   * 优先级：format 优先，如果 format 为空则使用 styleName
   * Priority: format takes precedence, use styleName if format is empty
   */
  styleName: z.string().optional(),
});

/**
 * Request schema for word:replace:selection
 */
export const ReplaceSelectionRequestSchema = BaseRequestSchema.extend({
  content: ReplaceContentSchema,
});

/**
 * Replace selection result schema
 */
export const ReplaceSelectionResultSchema = z.object({
  replaced: z.boolean(),
  characterCount: z.number().int().nonnegative(),
});

/**
 * Response schema for word:replace:selection
 */
export const ReplaceSelectionResponseSchema = BaseResponseSchema.extend({
  data: ReplaceSelectionResultSchema.optional(),
});

// ============================================================================
// Type Exports (using z.infer)
// ============================================================================

/**
 * Infer types from schemas
 */
export type BaseRequest = z.infer<typeof BaseRequestSchema>;
export type BaseResponse<T = unknown> = z.infer<typeof BaseResponseSchema> & { data?: T };
export type ErrorResponse = z.infer<typeof ErrorResponseSchema>;

export type GetContentOptions = z.infer<typeof GetContentOptionsSchema>;
export type ContentMetadata = z.infer<typeof ContentMetadataSchema>;
export type ParagraphElement = z.infer<typeof ParagraphElementSchema>;
export type InlinePictureElement = z.infer<typeof InlinePictureElementSchema>;
export type TableCellInfo = z.infer<typeof TableCellInfoSchema>;
export type TableElement = z.infer<typeof TableElementSchema>;
export type ContentControlElement = z.infer<typeof ContentControlElementSchema>;
export type AnyContentElement = z.infer<typeof AnyContentElementSchema>;
export type ContentInfo = z.infer<typeof ContentInfoSchema>;

export type GetSelectedContentRequest = z.infer<typeof GetSelectedContentRequestSchema>;
export type GetSelectedContentResponse = z.infer<typeof GetSelectedContentResponseSchema>;

export type SelectionInfo = z.infer<typeof SelectionInfoSchema>;
export type GoToTargetType = z.infer<typeof GoToTargetTypeSchema>;
export type GoToTarget = z.infer<typeof GoToTargetSchema>;
export type GetSelectionRequest = z.infer<typeof GetSelectionRequestSchema>;
export type GetSelectionResponse = z.infer<typeof GetSelectionResponseSchema>;
export type MoveCursorRequest = z.infer<typeof MoveCursorRequestSchema>;
export type MoveCursorResponse = z.infer<typeof MoveCursorResponseSchema>;

export type TextFormat = z.infer<typeof TextFormatSchema>;
export type InsertTextRequest = z.infer<typeof InsertTextRequestSchema>;
export type InsertTextResult = z.infer<typeof InsertTextResultSchema>;
export type InsertTextResponse = z.infer<typeof InsertTextResponseSchema>;

export type ImageData = z.infer<typeof ImageDataSchema>;
export type ReplaceContent = z.infer<typeof ReplaceContentSchema>;
export type ReplaceSelectionRequest = z.infer<typeof ReplaceSelectionRequestSchema>;
export type ReplaceSelectionResult = z.infer<typeof ReplaceSelectionResultSchema>;
export type ReplaceSelectionResponse = z.infer<typeof ReplaceSelectionResponseSchema>;

// ============================================================================
// Additional Word Event Schemas
// ============================================================================

/**
 * Replace options schema
 */
export const ReplaceOptionsSchema = z.object({
  matchCase: z.boolean().optional(),
  matchWholeWord: z.boolean().optional(),
  replaceAll: z.boolean().optional(),
});

/**
 * Request schema for word:replace:text
 */
export const ReplaceTextRequestSchema = BaseRequestSchema.extend({
  searchText: z
    .string()
    .min(1, "searchText is required")
    .max(255, "searchText length cannot exceed 255 characters (Word API limit)"),
  replaceText: z.string(),
  options: ReplaceOptionsSchema.optional(),
  format: TextFormatSchema.optional(),
});

/**
 * Replace text result schema
 */
export const ReplaceTextResultSchema = z.object({
  replaceCount: z.number().int().nonnegative(),
});

/**
 * Response schema for word:replace:text
 */
export const ReplaceTextResponseSchema = BaseResponseSchema.extend({
  data: ReplaceTextResultSchema.optional(),
});

/**
 * Request schema for word:append:text
 */
export const AppendTextRequestSchema = BaseRequestSchema.extend({
  text: z.string().min(1, "text is required"),
  location: z.enum(["Start", "End"]).optional().default("End"),
  format: TextFormatSchema.optional(),
});

/**
 * Append text result schema
 */
export const AppendTextResultSchema = z.object({
  appended: z.boolean(),
  length: z.number().int().nonnegative(),
});

/**
 * Response schema for word:append:text
 */
export const AppendTextResponseSchema = BaseResponseSchema.extend({
  data: AppendTextResultSchema.optional(),
});

/**
 * Insert location detail schema
 */
export const InsertLocationDetailSchema = z.object({
  type: z.enum(["Cursor", "Start", "End", "BeforeBookmark", "AfterBookmark"]),
  bookmarkName: z.string().optional(),
});

/**
 * Request schema for word:insert:image
 */
export const InsertImageRequestSchema = BaseRequestSchema.extend({
  image: ImageDataSchema,
  location: InsertLocationDetailSchema.optional(),
  wrapType: z.enum(["Inline", "Square", "Tight", "Behind", "InFront"]).optional(),
});

/**
 * Insert image result schema
 */
export const InsertImageResultSchema = z.object({
  inserted: z.boolean(),
  imageId: z.string(),
});

/**
 * Response schema for word:insert:image
 */
export const InsertImageResponseSchema = BaseResponseSchema.extend({
  data: InsertImageResultSchema.optional(),
});

/**
 * Table insert options schema
 */
export const TableInsertOptionsSchema = z.object({
  rows: z.number().int().positive(),
  columns: z.number().int().positive(),
  data: z.array(z.array(z.string())).optional(),
  style: z.string().optional(),
});

/**
 * Request schema for word:insert:table
 */
export const InsertTableRequestSchema = BaseRequestSchema.extend({
  options: TableInsertOptionsSchema,
});

/**
 * Insert table result schema
 */
export const InsertTableResultSchema = z.object({
  tableId: z.string(),
  rowCount: z.number().int().nonnegative(),
  columnCount: z.number().int().nonnegative(),
});

/**
 * Response schema for word:insert:table
 */
export const InsertTableResponseSchema = BaseResponseSchema.extend({
  data: InsertTableResultSchema.optional(),
});

/**
 * Equation options schema
 */
export const EquationOptionsSchema = z.object({
  inline: z.boolean().optional(),
});

/**
 * Request schema for word:insert:equation
 */
export const InsertEquationRequestSchema = BaseRequestSchema.extend({
  latex: z.string().min(1, "latex is required"),
  options: EquationOptionsSchema.optional(),
});

/**
 * Insert equation result schema
 */
export const InsertEquationResultSchema = z.object({
  equationId: z.string(),
});

/**
 * Response schema for word:insert:equation
 */
export const InsertEquationResponseSchema = BaseResponseSchema.extend({
  data: InsertEquationResultSchema.optional(),
});

/**
 * Table of contents options schema
 */
export const TOCOptionsSchema = z.object({
  maxLevel: z.number().int().positive().optional(),
  styles: z.array(z.string()).optional(),
});

/**
 * Request schema for word:insert:toc
 */
export const InsertTOCRequestSchema = BaseRequestSchema.extend({
  options: TOCOptionsSchema.optional(),
});

/**
 * TOC result schema
 */
export const TOCResultSchema = z.object({
  inserted: z.boolean(),
});

/**
 * Response schema for word:insert:toc
 */
export const InsertTOCResponseSchema = BaseResponseSchema.extend({
  data: TOCResultSchema.optional(),
});

/**
 * Export options schema
 */
export const ExportOptionsSchema = z.object({
  includeImages: z.boolean().optional(),
  includeTables: z.boolean().optional(),
});

/**
 * Request schema for word:export:content
 */
export const ExportContentRequestSchema = BaseRequestSchema.extend({
  format: z.enum(["text", "html", "markdown"]),
  options: ExportOptionsSchema.optional(),
});

/**
 * Export content result schema
 */
export const ExportContentResultSchema = z.object({
  content: z.string(),
  format: z.string(),
});

/**
 * Response schema for word:export:content
 */
export const ExportContentResponseSchema = BaseResponseSchema.extend({
  data: ExportContentResultSchema.optional(),
});

/**
 * Request schema for word:get:visibleContent
 */
export const GetVisibleContentRequestSchema = BaseRequestSchema.extend({
  options: GetContentOptionsSchema.optional(),
});

/**
 * Response schema for word:get:visibleContent
 */
export const GetVisibleContentResponseSchema = BaseResponseSchema.extend({
  data: ContentInfoSchema.optional(),
});

/**
 * Request schema for word:get:documentStructure
 */
export const GetDocumentStructureRequestSchema = BaseRequestSchema;

/**
 * Document structure result schema
 */
export const DocumentStructureResultSchema = z.object({
  sectionCount: z.number().int().nonnegative(),
  paragraphCount: z.number().int().nonnegative(),
  tableCount: z.number().int().nonnegative(),
  imageCount: z.number().int().nonnegative(),
});

/**
 * Response schema for word:get:documentStructure
 */
export const GetDocumentStructureResponseSchema = BaseResponseSchema.extend({
  data: DocumentStructureResultSchema.optional(),
});

/**
 * Request schema for word:get:documentStats
 */
export const GetDocumentStatsRequestSchema = BaseRequestSchema;

/**
 * Document statistics result schema
 */
export const DocumentStatsResultSchema = z.object({
  characterCount: z.number().int().nonnegative(),
  characterCountWithSpaces: z.number().int().nonnegative(),
  wordCount: z.number().int().nonnegative(),
  paragraphCount: z.number().int().nonnegative(),
  pageCount: z.number().int().nonnegative().optional(),
});

/**
 * Response schema for word:get:documentStats
 */
export const GetDocumentStatsResponseSchema = BaseResponseSchema.extend({
  data: DocumentStatsResultSchema.optional(),
});

// ============================================================================
// Additional Type Exports (using z.infer)
// ============================================================================

export type ReplaceOptions = z.infer<typeof ReplaceOptionsSchema>;
export type ReplaceTextRequest = z.infer<typeof ReplaceTextRequestSchema>;
export type ReplaceTextResult = z.infer<typeof ReplaceTextResultSchema>;
export type ReplaceTextResponse = z.infer<typeof ReplaceTextResponseSchema>;
export type AppendTextRequest = z.infer<typeof AppendTextRequestSchema>;
export type AppendTextResult = z.infer<typeof AppendTextResultSchema>;
export type AppendTextResponse = z.infer<typeof AppendTextResponseSchema>;
export type InsertLocationDetail = z.infer<typeof InsertLocationDetailSchema>;
export type InsertImageRequest = z.infer<typeof InsertImageRequestSchema>;
export type InsertImageResult = z.infer<typeof InsertImageResultSchema>;
export type InsertImageResponse = z.infer<typeof InsertImageResponseSchema>;
export type TableInsertOptions = z.infer<typeof TableInsertOptionsSchema>;
export type InsertTableRequest = z.infer<typeof InsertTableRequestSchema>;
export type InsertTableResult = z.infer<typeof InsertTableResultSchema>;
export type InsertTableResponse = z.infer<typeof InsertTableResponseSchema>;
export type EquationOptions = z.infer<typeof EquationOptionsSchema>;
export type InsertEquationRequest = z.infer<typeof InsertEquationRequestSchema>;
export type InsertEquationResult = z.infer<typeof InsertEquationResultSchema>;
export type InsertEquationResponse = z.infer<typeof InsertEquationResponseSchema>;
export type TOCOptions = z.infer<typeof TOCOptionsSchema>;
export type InsertTOCRequest = z.infer<typeof InsertTOCRequestSchema>;
export type TOCResult = z.infer<typeof TOCResultSchema>;
export type InsertTOCResponse = z.infer<typeof InsertTOCResponseSchema>;
export type ExportOptions = z.infer<typeof ExportOptionsSchema>;
export type ExportContentRequest = z.infer<typeof ExportContentRequestSchema>;
export type ExportContentResult = z.infer<typeof ExportContentResultSchema>;
export type ExportContentResponse = z.infer<typeof ExportContentResponseSchema>;
export type GetVisibleContentRequest = z.infer<typeof GetVisibleContentRequestSchema>;
export type GetVisibleContentResponse = z.infer<typeof GetVisibleContentResponseSchema>;
export type GetDocumentStructureRequest = z.infer<typeof GetDocumentStructureRequestSchema>;
export type DocumentStructureResult = z.infer<typeof DocumentStructureResultSchema>;
export type GetDocumentStructureResponse = z.infer<typeof GetDocumentStructureResponseSchema>;
export type GetDocumentStatsRequest = z.infer<typeof GetDocumentStatsRequestSchema>;
export type DocumentStatsResult = z.infer<typeof DocumentStatsResultSchema>;
export type GetDocumentStatsResponse = z.infer<typeof GetDocumentStatsResponseSchema>;

// ============================================================================
// Style Schemas
// ============================================================================

/**
 * Style info schema
 */
export const StyleInfoSchema = z.object({
  name: z.string().min(1, "Style name is required"),
  type: z.enum(["Paragraph", "Character", "Table", "List"]),
  builtIn: z.boolean(),
  inUse: z.boolean(),
  description: z.string().optional(),
});

/**
 * Get styles options schema
 */
export const GetStylesOptionsSchema = z.object({
  includeBuiltIn: z.boolean().optional().default(true),
  includeCustom: z.boolean().optional().default(true),
  includeUnused: z.boolean().optional().default(false),
  detailedInfo: z.boolean().optional().default(false),
});

/**
 * Request schema for word:get:styles
 */
export const GetStylesRequestSchema = BaseRequestSchema.extend({
  options: GetStylesOptionsSchema.optional(),
});

/**
 * Response schema for word:get:styles
 */
export const GetStylesResponseSchema = BaseResponseSchema.extend({
  data: z.array(StyleInfoSchema).optional(),
});

// ============================================================================
// Style Type Exports
// ============================================================================

export type StyleInfo = z.infer<typeof StyleInfoSchema>;
export type GetStylesOptions = z.infer<typeof GetStylesOptionsSchema>;
export type GetStylesRequest = z.infer<typeof GetStylesRequestSchema>;
export type GetStylesResponse = z.infer<typeof GetStylesResponseSchema>;

/**
 * Request schema for word:add:style
 */
export const AddStyleRequestSchema = BaseRequestSchema.extend({
  styleName: z.string().min(1, "Style name is required"),
  styleType: z.enum(["Paragraph", "Character", "Table", "List"]),
  basedOn: z.string().optional(),
});

/**
 * Add style result schema
 */
export const AddStyleResultSchema = z.object({
  success: z.boolean(),
  styleName: z.string(),
  message: z.string().optional(),
});

/**
 * Response schema for word:add:style
 */
export const AddStyleResponseSchema = BaseResponseSchema.extend({
  data: AddStyleResultSchema.optional(),
});

/**
 * Request schema for word:apply:style
 */
export const ApplyStyleRequestSchema = BaseRequestSchema.extend({
  styleName: z.string().min(1).optional(),
  format: TextFormatSchema.optional(),
  target: z.enum(["selection", "paragraph"]).optional(),
  locator: z.any().optional(), // Locator is complex, use any for now
}).refine((data) => data.styleName || data.format, {
  message: "Either styleName or format must be provided",
});

/**
 * Apply style or format result schema
 */
export const ApplyStyleResultSchema = z.object({
  success: z.boolean(),
  appliedCount: z.number().int().nonnegative(),
  message: z.string().optional(),
});

/**
 * Response schema for word:apply:style
 */
export const ApplyStyleResponseSchema = BaseResponseSchema.extend({
  data: ApplyStyleResultSchema.optional(),
});

// ============================================================================
// Additional Style Type Exports
// ============================================================================

export type AddStyleRequest = z.infer<typeof AddStyleRequestSchema>;
export type AddStyleResult = z.infer<typeof AddStyleResultSchema>;
export type AddStyleResponse = z.infer<typeof AddStyleResponseSchema>;
export type ApplyStyleRequest = z.infer<typeof ApplyStyleRequestSchema>;
export type ApplyStyleResult = z.infer<typeof ApplyStyleResultSchema>;
export type ApplyStyleResponse = z.infer<typeof ApplyStyleResponseSchema>;

// ============================================================================
// Select Text Schemas
// ============================================================================

/**
 * Search options schema
 */
export const SelectTextSearchOptionsSchema = z.object({
  matchCase: z.boolean().optional(),
  matchWholeWord: z.boolean().optional(),
  matchWildcards: z.boolean().optional(),
});

/**
 * Request schema for word:select:text
 */
export const SelectTextRequestSchema = BaseRequestSchema.extend({
  searchText: z
    .string()
    .min(1, "searchText is required")
    .max(255, "searchText length cannot exceed 255 characters (Word API limit)"),
  searchOptions: SelectTextSearchOptionsSchema.optional(),
  selectionMode: z.enum(["select", "start", "end"]).optional(),
  selectIndex: z.number().int().positive().optional(),
});

/**
 * Select text result schema
 */
export const SelectTextResultSchema = z.object({
  success: z.boolean(),
  matchCount: z.number().int().nonnegative(),
  selectedIndex: z.number().int().positive(),
  selectedText: z.string(),
  selectionInfo: SelectionInfoSchema.optional(),
});

/**
 * Response schema for word:select:text
 */
export const SelectTextResponseSchema = BaseResponseSchema.extend({
  data: SelectTextResultSchema.optional(),
});

// ============================================================================
// Select Text Type Exports
// ============================================================================

export type SelectTextSearchOptions = z.infer<typeof SelectTextSearchOptionsSchema>;
export type SelectTextRequest = z.infer<typeof SelectTextRequestSchema>;
export type SelectTextResult = z.infer<typeof SelectTextResultSchema>;
export type SelectTextResponse = z.infer<typeof SelectTextResponseSchema>;

// ============================================================================
// Comment Schemas
// ============================================================================

/**
 * Comment reply data schema
 */
export const CommentReplyDataSchema = z.object({
  id: z.string(),
  content: z.string(),
  authorName: z.string().optional(),
  authorEmail: z.string().optional(),
  creationDate: z.string().optional(),
});

/**
 * Comment data schema
 */
export const CommentDataSchema = z.object({
  id: z.string(),
  content: z.string(),
  authorName: z.string().optional(),
  authorEmail: z.string().optional(),
  creationDate: z.string().optional(),
  resolved: z.boolean(),
  associatedText: z.string().optional(),
  replies: z.array(CommentReplyDataSchema).optional(),
});

/**
 * Get comments options schema
 */
export const GetCommentsOptionsSchema = z.object({
  includeResolved: z.boolean().optional().default(true),
  includeReplies: z.boolean().optional().default(true),
  includeAssociatedText: z.boolean().optional().default(true),
  detailedMetadata: z.boolean().optional().default(false),
  maxTextLength: z.number().int().positive().optional(),
});

/**
 * Request schema for word:get:comments
 */
export const GetCommentsRequestSchema = BaseRequestSchema.extend({
  options: GetCommentsOptionsSchema.optional(),
});

/**
 * Get comments result schema
 */
export const GetCommentsResultSchema = z.object({
  comments: z.array(CommentDataSchema),
});

/**
 * Response schema for word:get:comments
 */
export const GetCommentsResponseSchema = BaseResponseSchema.extend({
  data: GetCommentsResultSchema.optional(),
});

/**
 * Insert comment target schema
 */
export const InsertCommentTargetSchema = z.discriminatedUnion("type", [
  z.object({ type: z.literal("selection") }),
  z.object({
    type: z.literal("searchText"),
    searchText: z
      .string()
      .min(1, "searchText is required")
      .max(255, "searchText length cannot exceed 255 characters (Word API limit)"),
    searchOptions: z
      .object({
        matchCase: z.boolean().optional(),
        matchWholeWord: z.boolean().optional(),
      })
      .optional(),
  }),
]);

/**
 * Request schema for word:insert:comment
 */
export const InsertCommentRequestSchema = BaseRequestSchema.extend({
  text: z.string().min(1, "Comment text is required"),
  target: InsertCommentTargetSchema.optional(),
});

/**
 * Insert comment result schema
 */
export const InsertCommentResultSchema = z.object({
  commentId: z.string(),
});

/**
 * Response schema for word:insert:comment
 */
export const InsertCommentResponseSchema = BaseResponseSchema.extend({
  data: InsertCommentResultSchema.optional(),
});

/**
 * Request schema for word:delete:comment
 */
export const DeleteCommentRequestSchema = BaseRequestSchema.extend({
  commentId: z.string().min(1, "commentId is required"),
});

/**
 * Delete comment result schema
 */
export const DeleteCommentResultSchema = z.object({
  deleted: z.boolean(),
});

/**
 * Response schema for word:delete:comment
 */
export const DeleteCommentResponseSchema = BaseResponseSchema.extend({
  data: DeleteCommentResultSchema.optional(),
});

/**
 * Request schema for word:reply:comment
 */
export const ReplyCommentRequestSchema = BaseRequestSchema.extend({
  commentId: z.string().min(1, "commentId is required"),
  text: z.string().min(1, "Reply text is required"),
});

/**
 * Reply comment result schema
 */
export const ReplyCommentResultSchema = z.object({
  replyId: z.string(),
});

/**
 * Response schema for word:reply:comment
 */
export const ReplyCommentResponseSchema = BaseResponseSchema.extend({
  data: ReplyCommentResultSchema.optional(),
});

/**
 * Request schema for word:resolve:comment
 */
export const ResolveCommentRequestSchema = BaseRequestSchema.extend({
  commentId: z.string().min(1, "commentId is required"),
  resolved: z.boolean(),
});

/**
 * Resolve comment result schema
 */
export const ResolveCommentResultSchema = z.object({
  resolved: z.boolean(),
});

/**
 * Response schema for word:resolve:comment
 */
export const ResolveCommentResponseSchema = BaseResponseSchema.extend({
  data: ResolveCommentResultSchema.optional(),
});

// ============================================================================
// Comment Type Exports
// ============================================================================

export type CommentReplyData = z.infer<typeof CommentReplyDataSchema>;
export type CommentData = z.infer<typeof CommentDataSchema>;
export type GetCommentsOptions = z.infer<typeof GetCommentsOptionsSchema>;
export type GetCommentsRequest = z.infer<typeof GetCommentsRequestSchema>;
export type GetCommentsResult = z.infer<typeof GetCommentsResultSchema>;
export type GetCommentsResponse = z.infer<typeof GetCommentsResponseSchema>;
export type InsertCommentTarget = z.infer<typeof InsertCommentTargetSchema>;
export type InsertCommentRequest = z.infer<typeof InsertCommentRequestSchema>;
export type InsertCommentResult = z.infer<typeof InsertCommentResultSchema>;
export type InsertCommentResponse = z.infer<typeof InsertCommentResponseSchema>;
export type DeleteCommentRequest = z.infer<typeof DeleteCommentRequestSchema>;
export type DeleteCommentResult = z.infer<typeof DeleteCommentResultSchema>;
export type DeleteCommentResponse = z.infer<typeof DeleteCommentResponseSchema>;
export type ReplyCommentRequest = z.infer<typeof ReplyCommentRequestSchema>;
export type ReplyCommentResult = z.infer<typeof ReplyCommentResultSchema>;
export type ReplyCommentResponse = z.infer<typeof ReplyCommentResponseSchema>;
export type ResolveCommentRequest = z.infer<typeof ResolveCommentRequestSchema>;
export type ResolveCommentResult = z.infer<typeof ResolveCommentResultSchema>;
export type ResolveCommentResponse = z.infer<typeof ResolveCommentResponseSchema>;

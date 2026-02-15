/**
 * Socket.IO Types
 *
 * Shared TypeScript type definitions for Socket.IO communication
 * between office4ai (Workspace) and Office Add-In clients.
 *
 * These types are synchronized with Python Pydantic models in:
 * office4ai/environment/workspace/dtos/
 *
 * @module shared/socketio-types
 */

// ============================================================================
// Base Types
// ============================================================================

/**
 * Base structure for Server → Client requests
 */
export interface BaseRequest {
  /** Unique request identifier for matching responses */
  requestId: string;
  /** Document URI (file:///path/to.docx) */
  documentUri: string;
  /** Client timestamp in milliseconds */
  timestamp?: number;
}

/**
 * Base structure for Client → Server responses
 */
export interface BaseResponse<T = unknown> {
  /** Request ID being responded to */
  requestId: string;
  /** Whether the operation succeeded */
  success: boolean;
  /** Response data */
  data?: T;
  /** Error details if failed */
  error?: ErrorResponse;
  /** Server timestamp in milliseconds */
  timestamp: number;
  /** Operation duration in milliseconds */
  duration?: number;
}

/**
 * Standardized error information
 */
export interface ErrorResponse {
  /** Error code (e.g., '3000') */
  code: string;
  /** Human-readable error message */
  message: string;
  /** Additional error details */
  details?: unknown;
}

/**
 * Standard error codes for Socket.IO communication
 *
 * Code ranges:
 * - 1xxx: General errors
 * - 2xxx: Authentication errors
 * - 3xxx: Office API errors
 * - 4xxx: Validation errors
 */
export const ErrorCode = {
  // General errors (1xxx)
  UNKNOWN_ERROR: "1000",
  INVALID_REQUEST: "1001",
  TIMEOUT: "1002",
  NOT_IMPLEMENTED: "1003",

  // Authentication errors (2xxx)
  UNAUTHORIZED: "2000",
  TOKEN_EXPIRED: "2001",
  INVALID_TOKEN: "2002",
  HANDSHAKE_FAILED: "2003",

  // Office API errors (3xxx)
  OFFICE_API_ERROR: "3000",
  DOCUMENT_NOT_FOUND: "3001",
  SELECTION_EMPTY: "3002",
  OPERATION_FAILED: "3003",
  FILE_NOT_ACCESSIBLE: "3004",

  // Validation errors (4xxx)
  VALIDATION_ERROR: "4000",
  MISSING_PARAM: "4001",
  INVALID_PARAM: "4002",
  INVALID_PARAM_TYPE: "4003",
} as const;

export type ErrorCodeValue = (typeof ErrorCode)[keyof typeof ErrorCode];

// ============================================================================
// Word Event Types
// ============================================================================

/**
 * Word Namespace Events
 */
export namespace WordEvents {
  // ------------------------------------------------------------------------
  // Content Retrieval
  // ------------------------------------------------------------------------

  /**
   * Request: Get selected content
   * Event: word:get:selectedContent
   */
  export interface GetSelectedContentRequest extends BaseRequest {
    options?: GetContentOptions;
  }

  /**
   * Response: Get selected content
   */
  export interface GetSelectedContentResponse extends BaseResponse<ContentInfo> {}

  /**
   * Request: Get selection info
   * Event: word:get:selection
   *
   * Lightweight query for cursor/selection position without full content
   */
  export interface GetSelectionRequest extends BaseRequest {}

  /**
   * Response: Get selection info
   *
   * data field structure: SelectionInfo
   */
  export interface GetSelectionResponse extends BaseResponse<SelectionInfo> {}

  /**
   * Selection information (lightweight)
   *
   * Represents the state information of the current selection or cursor
   */
  export interface SelectionInfo {
    /** Whether selection is empty (cursor point) */
    isEmpty: boolean;
    /** Selection type */
    type: "NoSelection" | "InsertionPoint" | "Normal";
    /** Start position (character offset) */
    start?: number;
    /** End position (character offset) */
    end?: number;
    /** Selection text */
    text?: string;
  }

  /**
   * Request: Get visible content
   * Event: word:get:visibleContent
   */
  export interface GetVisibleContentRequest extends BaseRequest {
    options?: GetContentOptions;
  }

  /**
   * Request: Get document structure
   * Event: word:get:documentStructure
   */
  export interface GetDocumentStructureRequest extends BaseRequest {}

  /**
   * Response: Get document structure
   *
   * data field structure: DocumentStructureResult
   * Matches protocol specification in Confluence doc
   */
  export interface GetDocumentStructureResponse extends BaseResponse<DocumentStructureResult> {}

  /**
   * Result: Document structure statistics
   */
  export interface DocumentStructureResult {
    /** Number of sections in the document */
    sectionCount: number;
    /** Number of paragraphs in the document */
    paragraphCount: number;
    /** Number of tables in the document */
    tableCount: number;
    /** Number of images in the document */
    imageCount: number;
  }

  /**
   * Request: Get document statistics
   * Event: word:get:documentStats
   */
  export interface GetDocumentStatsRequest extends BaseRequest {}

  /**
   * Response: Get document statistics
   *
   * data field structure: DocumentStatsResult
   * Matches protocol specification in Confluence doc
   */
  export interface GetDocumentStatsResponse extends BaseResponse<DocumentStatsResult> {}

  /**
   * Result: Document statistics
   */
  export interface DocumentStatsResult {
    /** Character count (without spaces) */
    characterCount: number;
    /** Character count (with spaces) */
    characterCountWithSpaces: number;
    /** Word count */
    wordCount: number;
    /** Paragraph count */
    paragraphCount: number;
    /** Page count (optional) */
    pageCount?: number;
  }

  /**
   * Request: Get document styles
   * Event: word:get:styles
   */
  export interface GetStylesRequest extends BaseRequest {
    options?: GetStylesOptions;
  }

  /**
   * Request: Get document styles
   * Event: word:get:styles
   */
  export interface GetStylesRequest extends BaseRequest {
    options?: GetStylesOptions;
  }

  /**
   * Response: Get document styles
   *
   * data field structure: { styles: StyleInfo[] }
   * Matches protocol specification in Confluence doc
   */
  export interface GetStylesResponse extends BaseResponse<{
    styles: StyleInfo[];
  }> {}

  /**
   * Request: Add a new style to the document
   * Event: word:add:style
   */
  export interface AddStyleRequest extends BaseRequest {
    styleName: string;
    styleType: "Paragraph" | "Character" | "Table" | "List";
    basedOn?: string;
  }

  /**
   * Response: Add a new style
   */
  export interface AddStyleResponse extends BaseResponse<{
    success: boolean;
    styleName: string;
    message?: string;
  }> {}

  /**
   * Request: Apply a style to selection or range
   * Event: word:apply:style
   */
  export interface ApplyStyleRequest extends BaseRequest {
    styleName: string;
    target?: "selection" | "paragraph";
    locator?: RangeLocator;
  }

  /**
   * Response: Apply a style
   */
  export interface ApplyStyleResponse extends BaseResponse<{
    success: boolean;
    appliedCount: number;
    message?: string;
  }> {}

  // ------------------------------------------------------------------------
  // Text Operations
  // ------------------------------------------------------------------------

  /**
   * Request: Move cursor
   * Event: word:move:cursor
   *
   * Move cursor or position to specified location (supports 3 modes)
   *
   * Platform compatibility:
   * - All platforms: absolute, relative modes
   * - Windows Desktop only: goTo mode (semantic navigation)
   */
  export interface MoveCursorRequest extends BaseRequest {
    /** Movement mode */
    mode: "absolute" | "relative" | "goTo";
    /** Absolute position (character offset from document start) - for mode=absolute */
    absolutePosition?: number;
    /** Relative offset (positive/negative) - for mode=relative */
    relativeOffset?: number;
    /** GoTo target - for mode=goTo (Windows Desktop only) */
    goToTarget?: {
      what: "Page" | "Section" | "Heading" | "Line" | "Table" | "Comment" | "Bookmark" | "Field" | "Graphic" | "Equation" | "Endnote" | "Footnote";
      which?: "next" | "previous";
      count?: number;
    };
  }

  /**
   * Response: Move cursor
   *
   * data field structure: SelectionInfo
   */
  export interface MoveCursorResponse extends BaseResponse<SelectionInfo> {}

  /**
   * Request: Insert text
   * Event: word:insert:text
   */
  export interface InsertTextRequest extends BaseRequest {
    text: string;
    location?: "Cursor" | "Start" | "End";
    format?: TextFormat;
  }

  /**
   * Response: Insert text
   */
  export interface InsertTextResponse extends BaseResponse<{
    inserted: boolean;
    position: number;
  }> {}

  /**
   * Request: Replace selection
   * Event: word:replace:selection
   */
  export interface ReplaceSelectionRequest extends BaseRequest {
    content: ReplaceContent;
  }

  /**
   * Response: Replace selection
   */
  export interface ReplaceSelectionResponse extends BaseResponse<{
    replaced: boolean;
    characterCount: number;
  }> {}

  /**
   * Request: Replace text (find and replace)
   * Event: word:replace:text
   */
  export interface ReplaceTextRequest extends BaseRequest {
    searchText: string;
    replaceText: string;
    options?: ReplaceOptions;
    format?: TextFormat;
  }

  /**
   * Response: Replace text
   */
  export interface ReplaceTextResponse extends BaseResponse<{
    replaceCount: number;
  }> {}

  /**
   * Request: Append text
   * Event: word:append:text
   */
  export interface AppendTextRequest extends BaseRequest {
    text: string;
    location?: "Start" | "End";
    format?: TextFormat;
  }

  // ------------------------------------------------------------------------
  // Multimedia Operations
  // ------------------------------------------------------------------------

  /**
   * Request: Insert image
   * Event: word:insert:image
   */
  export interface InsertImageRequest extends BaseRequest {
    image: ImageData;
    location?: InsertLocation;
    wrapType?: "Inline" | "Square" | "Tight" | "Behind" | "InFront";
  }

  /**
   * Response: Insert image
   */
  export interface InsertImageResponse extends BaseResponse<{
    inserted: boolean;
    imageId: string;
  }> {}

  /**
   * Request: Insert table
   * Event: word:insert:table
   */
  export interface InsertTableRequest extends BaseRequest {
    options: TableInsertOptions;
  }

  /**
   * Response: Insert table
   */
  export interface InsertTableResponse extends BaseResponse<{
    tableId: string;
    rowCount: number;
    columnCount: number;
  }> {}

  /**
   * Request: Insert equation
   * Event: word:insert:equation
   */
  export interface InsertEquationRequest extends BaseRequest {
    latex: string;
    options?: EquationOptions;
  }

  /**
   * Response: Insert equation
   */
  export interface InsertEquationResponse extends BaseResponse<{
    equationId: string;
  }> {}

  // ------------------------------------------------------------------------
  // Advanced Features
  // ------------------------------------------------------------------------

  /**
   * Request: Insert table of contents
   * Event: word:insert:toc
   */
  export interface InsertTOCRequest extends BaseRequest {
    options?: TOCOptions;
  }

  /**
   * Request: Export content
   * Event: word:export:content
   */
  export interface ExportContentRequest extends BaseRequest {
    format: "text" | "html" | "markdown";
    options?: ExportOptions;
  }

  /**
   * Response: Export content
   */
  export interface ExportContentResponse extends BaseResponse<{
    content: string;
    format: string;
  }> {}

  // ------------------------------------------------------------------------
  // Comment Operations
  // ------------------------------------------------------------------------

  /**
   * Comment data returned in responses
   */
  export interface CommentData {
    /** Comment unique ID */
    id: string;
    /** Comment text content */
    content: string;
    /** Comment author name */
    authorName?: string;
    /** Comment author email */
    authorEmail?: string;
    /** Comment creation date (ISO 8601 string) */
    creationDate?: string;
    /** Whether the comment is resolved */
    resolved: boolean;
    /** Text associated with the comment (the commented text) */
    associatedText?: string;
    /** Comment replies */
    replies?: CommentReplyData[];
  }

  /**
   * Comment reply data
   */
  export interface CommentReplyData {
    /** Reply unique ID */
    id: string;
    /** Reply text content */
    content: string;
    /** Reply author name */
    authorName?: string;
    /** Reply author email */
    authorEmail?: string;
    /** Reply creation date (ISO 8601 string) */
    creationDate?: string;
  }

  /**
   * Request: Get comments
   * Event: word:get:comments
   */
  export interface GetCommentsRequest extends BaseRequest {
    options?: {
      /** Include resolved comments, default true */
      includeResolved?: boolean;
      /** Include comment replies, default true */
      includeReplies?: boolean;
      /** Include associated text, default true */
      includeAssociatedText?: boolean;
      /** Include detailed metadata (author, dates), default false */
      detailedMetadata?: boolean;
      /** Max text length for content truncation */
      maxTextLength?: number;
    };
  }

  /**
   * Response: Get comments
   */
  export interface GetCommentsResponse extends BaseResponse<{
    comments: CommentData[];
  }> {}

  /**
   * Target for insert comment operation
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
   * Request: Insert comment on current selection or searched text
   * Event: word:insert:comment
   */
  export interface InsertCommentRequest extends BaseRequest {
    /** Comment text */
    text: string;
    /** Target range for the comment (default: current selection) */
    target?: InsertCommentTarget;
  }

  /**
   * Response: Insert comment
   */
  export interface InsertCommentResponse extends BaseResponse<{
    commentId: string;
  }> {}

  /**
   * Request: Delete a comment by ID
   * Event: word:delete:comment
   */
  export interface DeleteCommentRequest extends BaseRequest {
    /** Comment ID to delete */
    commentId: string;
  }

  /**
   * Response: Delete comment
   */
  export interface DeleteCommentResponse extends BaseResponse<{
    deleted: boolean;
  }> {}

  /**
   * Request: Reply to a comment
   * Event: word:reply:comment
   */
  export interface ReplyCommentRequest extends BaseRequest {
    /** Comment ID to reply to */
    commentId: string;
    /** Reply text */
    text: string;
  }

  /**
   * Response: Reply comment
   */
  export interface ReplyCommentResponse extends BaseResponse<{
    replyId: string;
  }> {}

  /**
   * Request: Resolve or unresolve a comment
   * Event: word:resolve:comment
   */
  export interface ResolveCommentRequest extends BaseRequest {
    /** Comment ID to resolve/unresolve */
    commentId: string;
    /** Whether to resolve (true) or unresolve (false) */
    resolved: boolean;
  }

  /**
   * Response: Resolve comment
   */
  export interface ResolveCommentResponse extends BaseResponse<{
    resolved: boolean;
  }> {}
}

// ============================================================================
// Word Type Definitions
// ============================================================================

/**
 * Options for content retrieval operations
 */
export interface GetContentOptions {
  includeText?: boolean;
  includeImages?: boolean;
  includeTables?: boolean;
  includeContentControls?: boolean;
  detailedMetadata?: boolean;
  maxTextLength?: number;
}

/**
 * Text formatting options
 */
export interface TextFormat {
  bold?: boolean;
  italic?: boolean;
  fontSize?: number;
  fontName?: string;
  color?: string; // hex color
  underline?: string; // Underline type (e.g., "Single", "Double", "None")
  styleName?: string; // Word style name (e.g., "Heading 1", "Normal", "Caption")
}

/**
 * Content for replacement operation
 */
export interface ReplaceContent {
  text?: string;
  images?: ImageData[];
  format?: TextFormat;
}

/**
 * Options for find and replace operation
 */
export interface ReplaceOptions {
  matchCase?: boolean;
  matchWholeWord?: boolean;
  replaceAll?: boolean;
}

/**
 * Image data for insertion
 */
export interface ImageData {
  base64: string;
  width?: number;
  height?: number;
  altText?: string;
}

/**
 * Insertion location details
 */
export interface InsertLocation {
  type: "Cursor" | "Start" | "End" | "BeforeBookmark" | "AfterBookmark";
  bookmarkName?: string;
}

/**
 * Table insertion options
 */
export interface TableInsertOptions {
  rows: number;
  columns: number;
  data?: string[][];
  headerRow?: string[];
  columnWidths?: number | number[];
  alignment?: "Left" | "Centered" | "Right" | "Justified";
  styleOptions?: TableStyleOptions;
  borderOptions?: TableBorderOptions;
  headerFormat?: CellFormatOptions;
  dataFormat?: CellFormatOptions;
  title?: string;
  description?: string;
}

/**
 * Table style options
 */
export interface TableStyleOptions {
  styleType?: string;
  firstColumn?: boolean;
  lastColumn?: boolean;
  totalRow?: boolean;
  bandedRows?: boolean;
  bandedColumns?: boolean;
}

/**
 * Table border options
 */
export interface TableBorderOptions {
  style?: "Single" | "Dotted" | "Dashed" | "Double" | "None";
  width?: number;
  color?: string;
  insideBorders?: boolean;
  outsideBorders?: boolean;
}

/**
 * Cell format options
 */
export interface CellFormatOptions {
  alignment?: "Left" | "Centered" | "Right" | "Justified" | "Distributed";
  verticalAlignment?: "Top" | "Center" | "Bottom";
  backgroundColor?: string;
  fontName?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  fontColor?: string;
  cellPadding?: number;
}

/**
 * Equation insertion options
 */
export interface EquationOptions {
  inline?: boolean;
}

/**
 * Table of contents options
 */
export interface TOCOptions {
  maxLevel?: number;
  styles?: string[];
}

/**
 * Content export options
 */
export interface ExportOptions {
  includeImages?: boolean;
  includeTables?: boolean;
}

/**
 * Style information
 */
export interface StyleInfo {
  /** Localized style name (e.g., "标题一", "正文") */
  name: string;
  /** Style type: Paragraph, Character, Table, or List */
  type: "Paragraph" | "Character" | "Table" | "List";
  /** Whether this is a built-in Word style */
  builtIn: boolean;
  /** Whether this style is currently used in the document */
  inUse: boolean;
  /** Style description (optional) */
  description?: string;
}

/**
 * Options for retrieving document styles
 */
export interface GetStylesOptions {
  /** Whether to include built-in styles (default: true) */
  includeBuiltIn?: boolean;
  /** Whether to include custom styles (default: true) */
  includeCustom?: boolean;
  /** Whether to include unused styles (default: false) */
  includeUnused?: boolean;
  /** Whether to include detailed information like description (default: false) */
  detailedInfo?: boolean;
}

/**
 * Content information
 */
export interface ContentInfo {
  text: string;
  elements: AnyContentElement[];
  metadata?: {
    isEmpty: boolean;
    characterCount: number;
    paragraphCount: number;
    tableCount?: number;
    imageCount?: number;
  };
}

/**
 * Range locator types for targeting specific document ranges
 */
export type RangeLocatorType = "bookmark" | "heading" | "paragraph" | "section" | "contentControl";

/**
 * Bookmark locator - locates content by bookmark name
 */
export interface BookmarkLocator {
  type: "bookmark";
  /** Bookmark name */
  name: string;
}

/**
 * Heading locator - locates content by heading level and/or text
 */
export interface HeadingLocator {
  type: "heading";
  /** Heading text (exact or partial match) */
  text?: string;
  /** Heading level (1-9) */
  level?: number;
  /** Heading index (0-based, which one among same level) */
  index?: number;
}

/**
 * Paragraph locator - locates content by paragraph index
 */
export interface ParagraphLocator {
  type: "paragraph";
  /** Start paragraph index (0-based) */
  startIndex: number;
  /** End paragraph index (optional, if not specified only get single paragraph) */
  endIndex?: number;
}

/**
 * Section locator - locates content by section index
 */
export interface SectionLocator {
  type: "section";
  /** Section index (0-based) */
  index: number;
}

/**
 * Content control locator - locates content by content control properties
 */
export interface ContentControlLocator {
  type: "contentControl";
  /** Control title */
  title?: string;
  /** Control tag */
  tag?: string;
  /** Control index (0-based) */
  index?: number;
}

/**
 * Range locator union type - for targeting specific document ranges
 */
export type RangeLocator =
  | BookmarkLocator
  | HeadingLocator
  | ParagraphLocator
  | SectionLocator
  | ContentControlLocator;

/**
 * Generic content element
 */
export interface AnyContentElement {
  type: string;
  [key: string]: unknown;
}

// ============================================================================
// PowerPoint Event Types
// ============================================================================

/**
 * PowerPoint Namespace Events
 */
export namespace PptEvents {
  // ------------------------------------------------------------------------
  // Content Retrieval
  // ------------------------------------------------------------------------

  /**
   * Request: Get current slide elements
   * Event: ppt:get:currentSlideElements
   */
  export interface GetCurrentSlideElementsRequest extends BaseRequest {}

  /**
   * Response: Get current slide elements
   */
  export interface GetCurrentSlideElementsResponse extends BaseResponse<{
    slideIndex: number;
    elements: SlideElement[];
  }> {}

  /**
   * Request: Get slide elements
   * Event: ppt:get:slideElements
   */
  export interface GetSlideElementsRequest extends BaseRequest {
    slideIndex: number;
    options?: SlideElementsOptions;
  }

  /**
   * Response: Get slide elements
   */
  export interface GetSlideElementsResponse extends BaseResponse<{
    slideIndex: number;
    elements: SlideElement[];
  }> {}

  /**
   * Request: Get slide screenshot
   * Event: ppt:get:slideScreenshot
   */
  export interface GetSlideScreenshotRequest extends BaseRequest {
    slideIndex: number;
    options?: ScreenshotOptions;
  }

  /**
   * Response: Get slide screenshot
   */
  export interface GetSlideScreenshotResponse extends BaseResponse<{
    base64: string;
    format: string;
  }> {}

  // ------------------------------------------------------------------------
  // Content Insertion
  // ------------------------------------------------------------------------

  /**
   * Request: Insert text
   * Event: ppt:insert:text
   */
  export interface InsertTextRequest extends BaseRequest {
    text: string;
    options?: TextInsertOptions;
  }

  /**
   * Response: Insert text
   */
  export interface InsertTextResponse extends BaseResponse<{
    elementId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {}

  /**
   * Request: Insert image
   * Event: ppt:insert:image
   */
  export interface InsertImageRequest extends BaseRequest {
    image: SlideImageData;
    options?: ElementInsertOptions;
  }

  /**
   * Response: Insert image
   */
  export interface InsertImageResponse extends BaseResponse<{
    imageId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {}

  /**
   * Request: Insert table
   * Event: ppt:insert:table
   */
  export interface InsertTableRequest extends BaseRequest {
    options: SlideTableInsertOptions;
  }

  /**
   * Response: Insert table
   */
  export interface InsertTableResponse extends BaseResponse<{
    elementId: string;
    rowCount: number;
    columnCount: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {}

  /**
   * Request: Insert shape
   * Event: ppt:insert:shape
   */
  export interface InsertShapeRequest extends BaseRequest {
    shapeType:
      | "Rectangle"
      | "RoundedRectangle"
      | "Circle"
      | "Oval"
      | "Triangle"
      | "Line"
      | "Arrow"
      | "Star"
      | "TextBox";
    options?: ShapeInsertOptions;
  }

  /**
   * Response: Insert shape
   */
  export interface InsertShapeResponse extends BaseResponse<{
    shapeId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {}

  // ------------------------------------------------------------------------
  // Slide Management
  // ------------------------------------------------------------------------

  /**
   * Request: Delete slide
   * Event: ppt:delete:slide
   */
  export interface DeleteSlideRequest extends BaseRequest {
    slideIndex: number;
  }

  /**
   * Request: Add slide
   * Event: ppt:add:slide
   */
  export interface AddSlideRequest extends BaseRequest {
    options?: {
      /** Insert position (0-based), default: append to end */
      insertIndex?: number;
      /** Layout name */
      layout?: string;
    };
  }

  /**
   * Response: Add slide
   */
  export interface AddSlideResponse extends BaseResponse<{
    slideIndex: number;
    slideId: string;
  }> {}

  /**
   * Response: Delete slide
   */
  export interface DeleteSlideResponse extends BaseResponse<{
    deleted: boolean;
    totalSlides: number;
  }> {}

  /**
   * Request: Move slide
   * Event: ppt:move:slide
   */
  export interface MoveSlideRequest extends BaseRequest {
    fromIndex: number;
    toIndex: number;
  }

  /**
   * Response: Move slide
   */
  export interface MoveSlideResponse extends BaseResponse<{
    fromIndex: number;
    toIndex: number;
    totalSlides: number;
  }> {}

  /**
   * Request: Go to slide
   * Event: ppt:goto:slide
   */
  export interface GotoSlideRequest extends BaseRequest {
    /** Target slide index (0-based) */
    slideIndex: number;
  }

  /**
   * Response: Go to slide
   */
  export interface GotoSlideResponse extends BaseResponse<{
    slideIndex: number;
  }> {}

  // ------------------------------------------------------------------------
  // Update Operations
  // ------------------------------------------------------------------------

  /**
   * Request: Update text box
   * Event: ppt:update:textBox
   */
  export interface UpdateTextBoxRequest extends BaseRequest {
    elementId: string;
    updates: TextBoxUpdates;
  }

  /**
   * Response: Update text box
   */
  export interface UpdateTextBoxResponse extends BaseResponse<{
    elementId: string;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {}

  // ------------------------------------------------------------------------
  // Content Retrieval (additional)
  // ------------------------------------------------------------------------

  /**
   * Request: Get slide info
   * Event: ppt:get:slideInfo
   */
  export interface GetSlideInfoRequest extends BaseRequest {
    slideIndex?: number;
  }

  /**
   * Response: Get slide info
   */
  export interface GetSlideInfoResponse extends BaseResponse<{
    slideCount: number;
    dimensions: {
      width: number;
      height: number;
      aspectRatio: string;
      isFromAPI: boolean;
    };
    currentSlideIndex: number;
    slideInfo?: {
      slideIndex: number;
      slideId: string;
      layout: { name: string; type: string };
      elements: SlideElement[];
      background?: SlideBackgroundInfo;
    };
  }> {}

  /**
   * Request: Get slide layouts
   * Event: ppt:get:slideLayouts
   */
  export interface GetSlideLayoutsRequest extends BaseRequest {
    options?: {
      includePlaceholders?: boolean;
    };
  }

  /**
   * Response: Get slide layouts
   */
  export interface GetSlideLayoutsResponse extends BaseResponse<{
    layouts: SlideLayoutTemplate[];
  }> {}

  // ------------------------------------------------------------------------
  // Content Operations (additional)
  // ------------------------------------------------------------------------

  /**
   * Request: Delete element
   * Event: ppt:delete:element
   */
  export interface DeleteElementRequest extends BaseRequest {
    elementId?: string;
    elementIds?: string[];
    slideIndex?: number;
  }

  /**
   * Response: Delete element
   */
  export interface DeleteElementResponse extends BaseResponse<{
    deletedCount: number;
    slideIndex: number;
  }> {}

  /**
   * Request: Update image
   * Event: ppt:update:image
   */
  export interface UpdateImageRequest extends BaseRequest {
    elementId: string;
    image: SlideImageData;
    options?: {
      keepDimensions?: boolean;
      width?: number;
      height?: number;
    };
  }

  /**
   * Response: Update image
   */
  export interface UpdateImageResponse extends BaseResponse<{
    elementId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {}

  /**
   * Request: Update table cell
   * Event: ppt:update:tableCell
   */
  export interface UpdateTableCellRequest extends BaseRequest {
    elementId: string;
    cells: Array<{
      rowIndex: number;
      columnIndex: number;
      text: string;
    }>;
  }

  /**
   * Response: Update table cell
   */
  export interface UpdateTableCellResponse extends BaseResponse<{
    elementId: string;
    cellsUpdated: number;
    rowCount: number;
    columnCount: number;
  }> {}

  /**
   * Request: Update table row/column
   * Event: ppt:update:tableRowColumn
   */
  export interface UpdateTableRowColumnRequest extends BaseRequest {
    elementId: string;
    rows?: Array<{ rowIndex: number; values: string[] }>;
    columns?: Array<{ columnIndex: number; values: string[] }>;
  }

  /**
   * Response: Update table row/column
   */
  export interface UpdateTableRowColumnResponse extends BaseResponse<{
    elementId: string;
    cellsUpdated: number;
    rowCount: number;
    columnCount: number;
  }> {}

  /**
   * Request: Update table format
   * Event: ppt:update:tableFormat
   */
  export interface UpdateTableFormatRequest extends BaseRequest {
    elementId: string;
    cellFormats?: Array<{
      rowIndex: number;
      columnIndex: number;
      backgroundColor?: string;
      fontSize?: number;
      fontColor?: string;
      bold?: boolean;
      italic?: boolean;
      horizontalAlignment?: string;
      verticalAlignment?: string;
    }>;
    rowFormats?: Array<{
      rowIndex: number;
      height?: number;
      backgroundColor?: string;
      fontSize?: number;
    }>;
    columnFormats?: Array<{
      columnIndex: number;
      width?: number;
      backgroundColor?: string;
      fontSize?: number;
    }>;
  }

  /**
   * Response: Update table format
   */
  export interface UpdateTableFormatResponse extends BaseResponse<{
    elementId: string;
    cellsFormatted: number;
  }> {}

  // ------------------------------------------------------------------------
  // Layout Operations
  // ------------------------------------------------------------------------

  /**
   * Request: Update element position/size
   * Event: ppt:update:element
   */
  export interface UpdateElementRequest extends BaseRequest {
    elementId: string;
    slideIndex?: number;
    updates: {
      left?: number;
      top?: number;
      width?: number;
      height?: number;
      rotation?: number;
    };
  }

  /**
   * Response: Update element position/size
   */
  export interface UpdateElementResponse extends BaseResponse<{
    elementId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
    rotation: number;
  }> {}

  /**
   * Request: Reorder element z-order
   * Event: ppt:reorder:element
   */
  export interface ReorderElementRequest extends BaseRequest {
    elementId: string;
    slideIndex?: number;
    action: "bringToFront" | "sendToBack" | "bringForward" | "sendBackward";
  }

  /**
   * Response: Reorder element z-order
   */
  export interface ReorderElementResponse extends BaseResponse<{
    elementId: string;
    slideIndex: number;
    zOrder: number;
  }> {}
}

// ============================================================================
// PowerPoint Type Definitions
// ============================================================================

/**
 * Options for slide elements retrieval
 */
export interface SlideElementsOptions {
  includeText?: boolean;
  includeImages?: boolean;
  includeShapes?: boolean;
  includeTables?: boolean;
  includeCharts?: boolean;
}

/**
 * Screenshot generation options
 */
export interface ScreenshotOptions {
  format?: "png" | "jpeg";
  quality?: number;
}

/**
 * Text insertion options
 */
export interface TextInsertOptions {
  slideIndex?: number;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  fontSize?: number;
  fontName?: string;
  color?: string;
  fillColor?: string;
}

/**
 * Slide image data
 */
export interface SlideImageData {
  base64: string;
}

/**
 * Common element insertion options
 */
export interface ElementInsertOptions {
  slideIndex?: number;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
}

/**
 * Table insertion options for slides
 */
export interface SlideTableInsertOptions {
  rows: number;
  columns: number;
  slideIndex?: number;
  left?: number;
  top?: number;
  data?: string[][];
}

/**
 * Shape insertion options
 */
export interface ShapeInsertOptions {
  slideIndex?: number;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  fillColor?: string;
  borderColor?: string;
  borderWidth?: number;
  text?: string;
}

/**
 * Text box update fields
 */
export interface TextBoxUpdates {
  text?: string;
  fontSize?: number;
  fontName?: string;
  color?: string;
  fillColor?: string;
  bold?: boolean;
  italic?: boolean;
}

/**
 * Relative position (percentage of slide dimensions)
 */
export interface RelativePosition {
  leftPercent: number;
  topPercent: number;
  widthPercent: number;
  heightPercent: number;
}

/**
 * Structured text info for slide elements
 */
export interface SlideTextInfo {
  content: string;
  fontSize?: number;
  fontFamily?: string;
  color?: string;
  alignment?: string;
}

/**
 * Image info for slide elements
 */
export interface SlideImageInfo {
  format: "picture" | "picture-placeholder" | "picture-fill";
  data?: string;
  url?: string;
}

/**
 * Fill info for slide elements
 */
export interface SlideFillInfo {
  type: "solid" | "gradient" | "image" | "none" | "unknown";
  color?: string;
}

/**
 * Background info for slides
 */
export interface SlideBackgroundInfo {
  type: "solid" | "gradient" | "image" | "pattern" | "none" | "unknown";
  color?: string;
  imageData?: string;
}

/**
 * Slide layout template info
 */
export interface SlideLayoutTemplate {
  id: string;
  name: string;
  type: string;
  placeholderCount: number;
  placeholderTypes: string[];
  isCustom: boolean;
}

/**
 * Generic slide element
 */
export interface SlideElement {
  id: string;
  type: string;
  left: number;
  top: number;
  width: number;
  height: number;
  name?: string;
  text?: string;
  placeholderType?: string;
  rotation?: number;
  zOrder?: number;
  relativePosition?: RelativePosition;
  textInfo?: SlideTextInfo;
  imageInfo?: SlideImageInfo;
  fillInfo?: SlideFillInfo;
}

// ============================================================================
// Excel Event Types
// ============================================================================

/**
 * Excel Namespace Events
 */
export namespace ExcelEvents {
  /**
   * Request: Get selected range
   * Event: excel:get:selectedRange
   */
  export interface GetSelectedRangeRequest extends BaseRequest {}

  /**
   * Response: Get selected range
   */
  export interface GetSelectedRangeResponse extends BaseResponse<{
    address: string;
    values: unknown[][];
    rowCount: number;
    columnCount: number;
  }> {}

  /**
   * Request: Set cell value
   * Event: excel:set:cellValue
   */
  export interface SetCellValueRequest extends BaseRequest {
    address: string;
    value: unknown;
    worksheetName?: string;
  }

  /**
   * Response: Set cell value
   */
  export interface SetCellValueResponse extends BaseResponse<{
    updated: boolean;
  }> {}

  /**
   * Request: Insert table
   * Event: excel:insert:table
   */
  export interface InsertTableRequest extends BaseRequest {
    options: ExcelTableInsertOptions;
  }

  /**
   * Response: Insert table
   */
  export interface InsertTableResponse extends BaseResponse<{
    tableId: string;
    rowCount: number;
    columnCount: number;
  }> {}

  /**
   * Request: Get used range
   * Event: excel:get:usedRange
   */
  export interface GetUsedRangeRequest extends BaseRequest {
    worksheetName?: string;
  }

  /**
   * Response: Get used range
   */
  export interface GetUsedRangeResponse extends BaseResponse<{
    address: string;
    rowCount: number;
    columnCount: number;
  }> {}
}

/**
 * Table insertion options for Excel
 */
export interface ExcelTableInsertOptions {
  rows: number;
  columns: number;
  data?: unknown[][];
  address?: string;
  worksheetName?: string;
  hasHeaders?: boolean;
  styleName?: string;
}

// ============================================================================
// Client Event Types (C→S)
// ============================================================================

/**
 * Client-reported events
 */
export namespace ClientEvents {
  /**
   * Connection status event
   * Event: common:event:connectionStatus
   */
  export interface ConnectionStatusEvent {
    eventType: "connectionStatus";
    clientId: string;
    documentUri: string;
    status: "connected" | "disconnected" | "reconnecting";
    timestamp: number;
  }

  /**
   * Word selection changed event
   * Event: word:event:selectionChanged
   */
  export interface SelectionChangedEvent {
    eventType: "selectionChanged";
    clientId: string;
    documentUri: string;
    data: {
      text: string;
      length: number;
    };
    timestamp: number;
  }

  /**
   * Word document modified event
   * Event: word:event:documentModified
   */
  export interface DocumentModifiedEvent {
    eventType: "documentModified";
    clientId: string;
    documentUri: string;
    data: {
      modificationType: "insert" | "delete" | "update";
    };
    timestamp: number;
  }

  /**
   * PowerPoint slide changed event
   * Event: ppt:event:slideChanged
   */
  export interface SlideChangedEvent {
    eventType: "slideChanged";
    clientId: string;
    documentUri: string;
    data: {
      fromIndex: number;
      toIndex: number;
    };
    timestamp: number;
  }

  /**
   * Excel selection changed event
   * Event: excel:event:selectionChanged
   */
  export interface ExcelSelectionChangedEvent {
    eventType: "selectionChanged";
    clientId: string;
    documentUri: string;
    data: {
      address: string;
      value: unknown;
    };
    timestamp: number;
  }
}

// ============================================================================
// Connection Types
// ============================================================================

/**
 * Handshake data sent during connection
 */
export interface HandshakeData {
  clientId: string;
  documentUri: string;
}

/**
 * Connection established confirmation
 * Event: connection:established
 */
export interface ConnectionEstablished {
  sessionId: string;
  status: "ready";
  serverTime: number;
}

// ============================================================================
// Utility Types
// ============================================================================

/**
 * Event name to request type mapping
 */
export type EventToRequest<T extends string> = T extends `word:get:${infer _}`
  ? BaseRequest
  : T extends `word:insert:${infer _}`
  ? BaseRequest
  : T extends `word:replace:${infer _}`
  ? BaseRequest
  : BaseRequest;

/**
 * Request handler type
 */
export type RequestHandler<T extends BaseRequest = BaseRequest> = (
  request: T,
  callback: (response: BaseResponse) => void
) => void | Promise<void>;

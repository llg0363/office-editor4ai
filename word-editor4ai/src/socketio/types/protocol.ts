/**
 * Word Protocol Types
 *
 * 所有协议类型通过命名空间统一导出，避免与 Office.js/浏览器全局类型冲突
 *
 * @module socketio/types/protocol
 */

import { z } from "zod";
import {
  BaseRequestSchema,
  BaseResponseSchema,
  ErrorResponseSchema,
  GetContentOptionsSchema,
  ContentInfoSchema,
  ContentMetadataSchema,
  ParagraphElementSchema,
  InlinePictureElementSchema,
  TableElementSchema,
  TableCellInfoSchema,
  ContentControlElementSchema,
  AnyContentElementSchema,
  GetSelectedContentRequestSchema,
  GetSelectedContentResponseSchema,
  TextFormatSchema,
  InsertTextRequestSchema,
  InsertTextResponseSchema,
  ImageDataSchema,
  ReplaceContentSchema,
  ReplaceSelectionRequestSchema,
  ReplaceSelectionResponseSchema,
  ReplaceOptionsSchema,
  ReplaceTextRequestSchema,
  ReplaceTextResponseSchema,
  AppendTextRequestSchema,
  AppendTextResponseSchema,
  InsertLocationDetailSchema,
  InsertImageRequestSchema,
  InsertImageResponseSchema,
  TableInsertOptionsSchema,
  InsertTableRequestSchema,
  InsertTableResponseSchema,
  EquationOptionsSchema,
  InsertEquationRequestSchema,
  InsertEquationResponseSchema,
  TOCOptionsSchema,
  InsertTOCRequestSchema,
  InsertTOCResponseSchema,
  ExportOptionsSchema,
  ExportContentRequestSchema,
  ExportContentResponseSchema,
  GetVisibleContentRequestSchema,
  GetVisibleContentResponseSchema,
  GetDocumentStructureRequestSchema,
  GetDocumentStructureResponseSchema,
  DocumentStructureResultSchema,
  GetDocumentStatsRequestSchema,
  GetDocumentStatsResponseSchema,
  DocumentStatsResultSchema,
  StyleInfoSchema,
  GetStylesOptionsSchema,
  GetStylesRequestSchema,
  GetStylesResponseSchema,
  AddStyleRequestSchema,
  AddStyleResponseSchema,
  ApplyStyleRequestSchema,
  ApplyStyleResponseSchema,
  SelectionInfoSchema,
  GoToTargetTypeSchema,
  GoToTargetSchema,
  GetSelectionRequestSchema,
  GetSelectionResponseSchema,
  MoveCursorRequestSchema,
  MoveCursorResponseSchema,
  SelectTextSearchOptionsSchema,
  SelectTextRequestSchema,
  SelectTextResultSchema,
  SelectTextResponseSchema,
  CommentReplyDataSchema,
  CommentDataSchema,
  GetCommentsOptionsSchema,
  GetCommentsRequestSchema,
  GetCommentsResultSchema,
  GetCommentsResponseSchema,
  InsertCommentTargetSchema,
  InsertCommentRequestSchema,
  InsertCommentResultSchema,
  InsertCommentResponseSchema,
  DeleteCommentRequestSchema,
  DeleteCommentResultSchema,
  DeleteCommentResponseSchema,
  ReplyCommentRequestSchema,
  ReplyCommentResultSchema,
  ReplyCommentResponseSchema,
  ResolveCommentRequestSchema,
  ResolveCommentResultSchema,
  ResolveCommentResponseSchema,
} from "../schemas/word-schemas";

/**
 * Word Protocol Types Namespace
 *
 * 所有 Socket.IO 协议类型通过 z.infer 从 Zod schemas 推断
 * 确保运行时验证（Zod）和编译时类型（TypeScript）始终同步
 */
// eslint-disable-next-line @typescript-eslint/no-namespace
export namespace WordProtocol {
  // ============================================================================
  // Base Types
  // ============================================================================

  export type BaseRequest = z.infer<typeof BaseRequestSchema>;
  export type BaseResponse<T = unknown> = z.infer<typeof BaseResponseSchema> & { data?: T };
  export type ErrorResponse = z.infer<typeof ErrorResponseSchema>;

  // ============================================================================
  // Content Types
  // ============================================================================

  export type GetContentOptions = z.infer<typeof GetContentOptionsSchema>;
  export type ContentInfo = z.infer<typeof ContentInfoSchema>;
  export type ContentMetadata = z.infer<typeof ContentMetadataSchema>;
  export type ParagraphElement = z.infer<typeof ParagraphElementSchema>;
  export type InlinePictureElement = z.infer<typeof InlinePictureElementSchema>;
  export type TableElement = z.infer<typeof TableElementSchema>;
  export type TableCellInfo = z.infer<typeof TableCellInfoSchema>;
  export type ContentControlElement = z.infer<typeof ContentControlElementSchema>;
  export type AnyContentElement = z.infer<typeof AnyContentElementSchema>;

  // ============================================================================
  // Event Types
  // ============================================================================

  // word:get:selectedContent
  export type GetSelectedContentRequest = z.infer<typeof GetSelectedContentRequestSchema>;
  export type GetSelectedContentResponse = z.infer<typeof GetSelectedContentResponseSchema>;

  // word:insert:text
  export type TextFormat = z.infer<typeof TextFormatSchema>;
  export type InsertTextRequest = z.infer<typeof InsertTextRequestSchema>;
  export type InsertTextResponse = z.infer<typeof InsertTextResponseSchema>;

  // word:replace:selection
  /**
   * ProtocolImageData - 图片数据类型
   * 注意：使用 ProtocolImageData 名称避免与浏览器全局 ImageData 接口冲突
   */
  export type ProtocolImageData = z.infer<typeof ImageDataSchema>;
  export type ReplaceContent = z.infer<typeof ReplaceContentSchema>;
  export type ReplaceSelectionRequest = z.infer<typeof ReplaceSelectionRequestSchema>;
  export type ReplaceSelectionResponse = z.infer<typeof ReplaceSelectionResponseSchema>;

  // word:replace:text
  export type ReplaceOptions = z.infer<typeof ReplaceOptionsSchema>;
  export type ReplaceTextRequest = z.infer<typeof ReplaceTextRequestSchema>;
  export type ReplaceTextResponse = z.infer<typeof ReplaceTextResponseSchema>;

  // word:append:text
  export type AppendTextRequest = z.infer<typeof AppendTextRequestSchema>;
  export type AppendTextResponse = z.infer<typeof AppendTextResponseSchema>;

  // word:insert:image
  export type InsertLocationDetail = z.infer<typeof InsertLocationDetailSchema>;
  export type InsertImageRequest = z.infer<typeof InsertImageRequestSchema>;
  export type InsertImageResponse = z.infer<typeof InsertImageResponseSchema>;

  // word:insert:table
  export type TableInsertOptions = z.infer<typeof TableInsertOptionsSchema>;
  export type InsertTableRequest = z.infer<typeof InsertTableRequestSchema>;
  export type InsertTableResponse = z.infer<typeof InsertTableResponseSchema>;

  // word:insert:equation
  export type EquationOptions = z.infer<typeof EquationOptionsSchema>;
  export type InsertEquationRequest = z.infer<typeof InsertEquationRequestSchema>;
  export type InsertEquationResponse = z.infer<typeof InsertEquationResponseSchema>;

  // word:insert:toc
  export type TOCOptions = z.infer<typeof TOCOptionsSchema>;
  export type InsertTOCRequest = z.infer<typeof InsertTOCRequestSchema>;
  export type InsertTOCResponse = z.infer<typeof InsertTOCResponseSchema>;

  // word:export:content
  export type ExportOptions = z.infer<typeof ExportOptionsSchema>;
  export type ExportContentRequest = z.infer<typeof ExportContentRequestSchema>;
  export type ExportContentResponse = z.infer<typeof ExportContentResponseSchema>;

  // word:get:visibleContent
  export type GetVisibleContentRequest = z.infer<typeof GetVisibleContentRequestSchema>;
  export type GetVisibleContentResponse = z.infer<typeof GetVisibleContentResponseSchema>;

  // word:get:documentStructure
  export type GetDocumentStructureRequest = z.infer<typeof GetDocumentStructureRequestSchema>;
  export type GetDocumentStructureResponse = z.infer<typeof GetDocumentStructureResponseSchema>;
  export type DocumentStructureResult = z.infer<typeof DocumentStructureResultSchema>;

  // word:get:documentStats
  export type GetDocumentStatsRequest = z.infer<typeof GetDocumentStatsRequestSchema>;
  export type GetDocumentStatsResponse = z.infer<typeof GetDocumentStatsResponseSchema>;
  export type DocumentStatsResult = z.infer<typeof DocumentStatsResultSchema>;

  // word:get:styles
  export type StyleInfo = z.infer<typeof StyleInfoSchema>;
  export type GetStylesOptions = z.infer<typeof GetStylesOptionsSchema>;
  export type GetStylesRequest = z.infer<typeof GetStylesRequestSchema>;
  export type GetStylesResponse = z.infer<typeof GetStylesResponseSchema>;

  // word:add:style
  export type AddStyleRequest = z.infer<typeof AddStyleRequestSchema>;
  export type AddStyleResponse = z.infer<typeof AddStyleResponseSchema>;

  // word:apply:style
  export type ApplyStyleRequest = z.infer<typeof ApplyStyleRequestSchema>;
  export type ApplyStyleResponse = z.infer<typeof ApplyStyleResponseSchema>;

  // word:get:selection
  export type SelectionInfo = z.infer<typeof SelectionInfoSchema>;
  export type GetSelectionRequest = z.infer<typeof GetSelectionRequestSchema>;
  export type GetSelectionResponse = z.infer<typeof GetSelectionResponseSchema>;

  // word:move:cursor
  export type GoToTargetType = z.infer<typeof GoToTargetTypeSchema>;
  export type GoToTarget = z.infer<typeof GoToTargetSchema>;
  export type MoveCursorRequest = z.infer<typeof MoveCursorRequestSchema>;
  export type MoveCursorResponse = z.infer<typeof MoveCursorResponseSchema>;

  // word:select:text
  export type SelectTextSearchOptions = z.infer<typeof SelectTextSearchOptionsSchema>;
  export type SelectTextRequest = z.infer<typeof SelectTextRequestSchema>;
  export type SelectTextResult = z.infer<typeof SelectTextResultSchema>;
  export type SelectTextResponse = z.infer<typeof SelectTextResponseSchema>;

  // word:get:comments
  export type CommentReplyData = z.infer<typeof CommentReplyDataSchema>;
  export type CommentData = z.infer<typeof CommentDataSchema>;
  export type GetCommentsOptions = z.infer<typeof GetCommentsOptionsSchema>;
  export type GetCommentsRequest = z.infer<typeof GetCommentsRequestSchema>;
  export type GetCommentsResult = z.infer<typeof GetCommentsResultSchema>;
  export type GetCommentsResponse = z.infer<typeof GetCommentsResponseSchema>;

  // word:insert:comment
  export type InsertCommentTarget = z.infer<typeof InsertCommentTargetSchema>;
  export type InsertCommentRequest = z.infer<typeof InsertCommentRequestSchema>;
  export type InsertCommentResult = z.infer<typeof InsertCommentResultSchema>;
  export type InsertCommentResponse = z.infer<typeof InsertCommentResponseSchema>;

  // word:delete:comment
  export type DeleteCommentRequest = z.infer<typeof DeleteCommentRequestSchema>;
  export type DeleteCommentResult = z.infer<typeof DeleteCommentResultSchema>;
  export type DeleteCommentResponse = z.infer<typeof DeleteCommentResponseSchema>;

  // word:reply:comment
  export type ReplyCommentRequest = z.infer<typeof ReplyCommentRequestSchema>;
  export type ReplyCommentResult = z.infer<typeof ReplyCommentResultSchema>;
  export type ReplyCommentResponse = z.infer<typeof ReplyCommentResponseSchema>;

  // word:resolve:comment
  export type ResolveCommentRequest = z.infer<typeof ResolveCommentRequestSchema>;
  export type ResolveCommentResult = z.infer<typeof ResolveCommentResultSchema>;
  export type ResolveCommentResponse = z.infer<typeof ResolveCommentResponseSchema>;
}

// ============================================================================
// Direct type exports for convenience (can be imported without WordProtocol prefix)
// ============================================================================

export type BaseRequest = z.infer<typeof BaseRequestSchema>;
export type BaseResponse<T = unknown> = z.infer<typeof BaseResponseSchema> & { data?: T };
export type ErrorResponse = z.infer<typeof ErrorResponseSchema>;
export type GetContentOptions = z.infer<typeof GetContentOptionsSchema>;
export type ContentInfo = z.infer<typeof ContentInfoSchema>;
export type ContentMetadata = z.infer<typeof ContentMetadataSchema>;
export type ParagraphElement = z.infer<typeof ParagraphElementSchema>;
export type InlinePictureElement = z.infer<typeof InlinePictureElementSchema>;
export type TableElement = z.infer<typeof TableElementSchema>;
export type TableCellInfo = z.infer<typeof TableCellInfoSchema>;
export type ContentControlElement = z.infer<typeof ContentControlElementSchema>;
export type AnyContentElement = z.infer<typeof AnyContentElementSchema>;
export type GetSelectedContentRequest = z.infer<typeof GetSelectedContentRequestSchema>;
export type GetSelectedContentResponse = z.infer<typeof GetSelectedContentResponseSchema>;
export type TextFormat = z.infer<typeof TextFormatSchema>;
export type InsertTextRequest = z.infer<typeof InsertTextRequestSchema>;
export type InsertTextResponse = z.infer<typeof InsertTextResponseSchema>;
export type ProtocolImageData = z.infer<typeof ImageDataSchema>;
export type ReplaceContent = z.infer<typeof ReplaceContentSchema>;
export type ReplaceSelectionRequest = z.infer<typeof ReplaceSelectionRequestSchema>;
export type ReplaceSelectionResponse = z.infer<typeof ReplaceSelectionResponseSchema>;
export type StyleInfo = z.infer<typeof StyleInfoSchema>;
export type GetStylesOptions = z.infer<typeof GetStylesOptionsSchema>;
export type GetStylesRequest = z.infer<typeof GetStylesRequestSchema>;
export type GetStylesResponse = z.infer<typeof GetStylesResponseSchema>;
export type AddStyleRequest = z.infer<typeof AddStyleRequestSchema>;
export type AddStyleResponse = z.infer<typeof AddStyleResponseSchema>;
export type ApplyStyleRequest = z.infer<typeof ApplyStyleRequestSchema>;
export type ApplyStyleResponse = z.infer<typeof ApplyStyleResponseSchema>;
export type SelectionInfo = z.infer<typeof SelectionInfoSchema>;
export type GoToTargetType = z.infer<typeof GoToTargetTypeSchema>;
export type GoToTarget = z.infer<typeof GoToTargetSchema>;
export type GetSelectionRequest = z.infer<typeof GetSelectionRequestSchema>;
export type GetSelectionResponse = z.infer<typeof GetSelectionResponseSchema>;
export type MoveCursorRequest = z.infer<typeof MoveCursorRequestSchema>;
export type MoveCursorResponse = z.infer<typeof MoveCursorResponseSchema>;
export type SelectTextSearchOptions = z.infer<typeof SelectTextSearchOptionsSchema>;
export type SelectTextRequest = z.infer<typeof SelectTextRequestSchema>;
export type SelectTextResult = z.infer<typeof SelectTextResultSchema>;
export type SelectTextResponse = z.infer<typeof SelectTextResponseSchema>;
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

export default WordProtocol;

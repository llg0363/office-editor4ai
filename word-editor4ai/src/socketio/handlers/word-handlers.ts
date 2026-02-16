/**
 * Word Event Handlers
 *
 * Socket.IO event handlers for Word operations.
 *
 * @module socketio/handlers/word-handlers
 */

import type { ErrorCode } from "@office4ai/shared";
import { ErrorCodes } from "@office4ai/shared";
import type { WordProtocol } from "@/socketio/types";
import { BaseHandler } from "@office4ai/shared/socketio";
import type { Logger } from "@office4ai/shared/socketio";
import { getSelectedContent } from "@/word-tools";
import { insertText } from "@/word-tools";
import { replaceSelection } from "@/word-tools";
import { replaceText } from "@/word-tools";
import { getDocumentStyles } from "@/word-tools";
import { getVisibleContentForSocket } from "@/word-tools";
import { getDocumentStructureStats } from "@/word-tools";
import { getDocumentStats } from "@/word-tools";
import { getSelection } from "@/word-tools";
import { moveCursor } from "@/word-tools";
import { selectText } from "@/word-tools";
import { appendText } from "@/word-tools";
import { insertImage } from "@/word-tools";
import { insertTable } from "@/word-tools";
import { insertEquation } from "@/word-tools";
import { insertTableOfContents } from "@/word-tools";
import { exportContent } from "@/word-tools";
import { getComments } from "@/word-tools";
import { insertComment } from "@/word-tools";
import { deleteComment } from "@/word-tools";
import { replyComment } from "@/word-tools";
import { resolveComment } from "@/word-tools";
import type { TextFormatExtended, ProtocolImageData, StyleInfo, WrapType } from "@/word-tools";
import {
  GetSelectedContentRequestSchema,
  InsertTextRequestSchema,
  ReplaceSelectionRequestSchema,
  ReplaceTextRequestSchema,
  GetStylesRequestSchema,
  GetVisibleContentRequestSchema,
  GetDocumentStructureRequestSchema,
  GetDocumentStatsRequestSchema,
  AddStyleRequestSchema,
  ApplyStyleRequestSchema,
  GetSelectionRequestSchema,
  MoveCursorRequestSchema,
  SelectTextRequestSchema,
  AppendTextRequestSchema,
  InsertImageRequestSchema,
  InsertTableRequestSchema,
  InsertEquationRequestSchema,
  InsertTOCRequestSchema,
  ExportContentRequestSchema,
  GetCommentsRequestSchema,
  InsertCommentRequestSchema,
  DeleteCommentRequestSchema,
  ReplyCommentRequestSchema,
  ResolveCommentRequestSchema,
} from "../schemas/word-schemas";
import type { ZodError } from "zod";

/**
 * Handler for word:get:selectedContent event
 */
export class GetSelectedContentHandler extends BaseHandler<WordProtocol.GetSelectedContentRequest> {
  constructor(logger?: Logger) {
    super("GetSelectedContent", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.GetSelectedContentRequest {
    try {
      return GetSelectedContentRequestSchema.parse(request);
    } catch (error) {
      // Re-throw as ValidationError for BaseHandler to catch
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(
    request: WordProtocol.GetSelectedContentRequest
  ): Promise<WordProtocol.ContentInfo> {
    this.log("debug", `Getting selected content (requestId: ${request.requestId})`);

    // Call word-tools function (returns WordContentInfo with Word-specific types)
    const wordResult = await getSelectedContent(request.options);

    // Map Word-specific types to protocol types
    const mapWordTypeToProtocolType = (wordType: string): "text" | "image" | "table" | "other" => {
      switch (wordType) {
        case "Paragraph":
          return "text";
        case "InlinePicture":
          return "image";
        case "Table":
          return "table";
        case "ContentControl":
          return "other";
        default:
          return "other";
      }
    };

    // Convert WordContentInfo to protocol-compliant ContentInfo
    const result: WordProtocol.ContentInfo = {
      text: wordResult.text,
      elements: wordResult.elements.map((element) => ({
        type: mapWordTypeToProtocolType(element.type),
        content: element,
      })),
      metadata: wordResult.metadata,
    };

    this.log("debug", `Selected content retrieved: ${result.metadata?.characterCount || 0} chars`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    // Map selection-related errors
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      if (message.includes("selection") && message.includes("empty")) {
        return ErrorCodes.SELECTION_EMPTY;
      }

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:insert:text event
 */
export class InsertTextHandler extends BaseHandler<WordProtocol.InsertTextRequest> {
  constructor(logger?: Logger) {
    super("InsertText", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.InsertTextRequest {
    try {
      return InsertTextRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.InsertTextRequest): Promise<{
    inserted: boolean;
  }> {
    const { text, location = "Cursor", format } = request;

    this.log("debug", `Inserting text at ${location} (requestId: ${request.requestId})`);

    // Call word-tools insertText function
    // 类型转换：WordProtocol.TextFormat 与 TextFormat 完全兼容，可以安全转换
    // Type conversion: WordProtocol.TextFormat is fully compatible with TextFormat, safe to convert
    const result = await insertText({
      text,
      location,
      format: format as TextFormatExtended,
    });

    this.log("debug", `Text inserted successfully`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:replace:selection event
 */
export class ReplaceSelectionHandler extends BaseHandler<WordProtocol.ReplaceSelectionRequest> {
  constructor(logger?: Logger) {
    super("ReplaceSelection", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.ReplaceSelectionRequest {
    try {
      return ReplaceSelectionRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.ReplaceSelectionRequest): Promise<{
    replaced: boolean;
    characterCount: number;
  }> {
    const { content } = request;

    this.log("debug", `Replacing selection (requestId: ${request.requestId})`);

    // Call word-tools replaceSelection function
    // 类型转换：WordProtocol.TextFormat 是 TextFormatExtended 的子集，可以安全转换
    // Type conversion: WordProtocol.TextFormat is a subset of TextFormatExtended, safe to convert
    await replaceSelection({
      text: content.text,
      images: content.images as ProtocolImageData[] | undefined,
      format: content.format as TextFormatExtended | undefined,
      styleName: content.styleName,
    });

    // Calculate character count
    const characterCount = content.text ? content.text.length : 0;

    this.log("debug", `Selection replaced: ${characterCount} chars`);

    return {
      replaced: true,
      characterCount,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    // Map selection-related errors
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      if (message.includes("selection") && message.includes("empty")) {
        return ErrorCodes.SELECTION_EMPTY;
      }

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:replace:text event
 */
export class ReplaceTextHandler extends BaseHandler<WordProtocol.ReplaceTextRequest> {
  constructor(logger?: Logger) {
    super("ReplaceText", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.ReplaceTextRequest {
    try {
      return ReplaceTextRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.ReplaceTextRequest): Promise<{
    replaceCount: number;
  }> {
    const { searchText, replaceText: replacementText, options, format } = request;

    this.log(
      "debug",
      `Replacing text "${searchText}" with "${replacementText}" (requestId: ${request.requestId})`
    );

    // Call word-tools replaceText function
    // Note: word-tools uses 'newText' parameter, but protocol uses 'replaceText'
    const result = await replaceText({
      locator: {
        type: "search",
        searchText,
        searchOptions: {
          matchCase: options?.matchCase,
          matchWholeWord: options?.matchWholeWord,
        },
      },
      newText: replacementText, // Map protocol's 'replaceText' to word-tools' 'newText'
      replaceAll: options?.replaceAll ?? false,
      format: format as TextFormatExtended,
    });

    if (!result.success) {
      throw new Error(result.error || "Failed to replace text");
    }

    this.log("debug", `Text replaced successfully: ${result.count} occurrence(s)`);

    return {
      replaceCount: result.count,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // Handle validation errors from Schema layer (Zod)
      // These errors have specific format: "Validation failed: {details}"
      if (message.startsWith("validation failed:")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle missing parameters from word-tools
      // But not general "validation" messages which should be OFFICE_API_ERROR
      if (
        message.includes("searchtext") ||
        message.includes("required") ||
        message.includes("min")
      ) {
        return ErrorCodes.MISSING_PARAM;
      }

      // Handle document not found errors
      if (message.includes("document") && message.includes("not found")) {
        return ErrorCodes.DOCUMENT_NOT_FOUND;
      }

      // Note: word-tools validation errors should NOT map to VALIDATION_ERROR
      // VALIDATION_ERROR is reserved for Schema layer (Zod) validation failures
      // word-tools validation errors default to OFFICE_API_ERROR
    }

    // Default error for all other cases (including word-tools validation errors)
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:get:styles event
 */
export class GetStylesHandler extends BaseHandler<WordProtocol.GetStylesRequest> {
  constructor(logger?: Logger) {
    super("GetStyles", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.GetStylesRequest {
    try {
      return GetStylesRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.GetStylesRequest): Promise<{
    styles: StyleInfo[];
  }> {
    this.log("debug", `Getting document styles (requestId: ${request.requestId})`);

    // Call word-tools function
    const result = await getDocumentStyles(request.options);

    this.log("debug", `Retrieved ${result.length} styles`);

    // Return styles wrapped in object to match protocol specification
    // Protocol expects: { styles: StyleInfo[] } instead of StyleInfo[] directly
    // This matches Confluence doc: https://turingfocus.atlassian.net/wiki/pages/32702465
    return { styles: result };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle style-specific errors
      if (message.includes("style")) {
        return ErrorCodes.OFFICE_API_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:get:visibleContent event
 */
export class GetVisibleContentHandler extends BaseHandler<WordProtocol.GetVisibleContentRequest> {
  constructor(logger?: Logger) {
    super("GetVisibleContent", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.GetVisibleContentRequest {
    try {
      return GetVisibleContentRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(
    request: WordProtocol.GetVisibleContentRequest
  ): Promise<WordProtocol.ContentInfo> {
    this.log("debug", `Getting visible content (requestId: ${request.requestId})`);

    // Call word-tools function
    const result = await getVisibleContentForSocket(request.options);

    this.log("debug", `Visible content retrieved: ${result.metadata?.characterCount || 0} chars`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle document not found errors
      if (message.includes("document") && message.includes("not found")) {
        return ErrorCodes.DOCUMENT_NOT_FOUND;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:get:documentStructure event
 */
export class GetDocumentStructureHandler extends BaseHandler<WordProtocol.GetDocumentStructureRequest> {
  constructor(logger?: Logger) {
    super("GetDocumentStructure", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.GetDocumentStructureRequest {
    try {
      return GetDocumentStructureRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(
    request: WordProtocol.GetDocumentStructureRequest
  ): Promise<WordProtocol.DocumentStructureResult> {
    this.log("debug", `Getting document structure (requestId: ${request.requestId})`);

    // Call word-tools function
    const result = await getDocumentStructureStats();

    this.log(
      "debug",
      `Document structure retrieved: ${result.paragraphCount} paragraphs, ${result.tableCount} tables`
    );

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle document not found errors
      if (message.includes("document") && message.includes("not found")) {
        return ErrorCodes.DOCUMENT_NOT_FOUND;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:get:documentStats event
 */
export class GetDocumentStatsHandler extends BaseHandler<WordProtocol.GetDocumentStatsRequest> {
  constructor(logger?: Logger) {
    super("GetDocumentStats", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.GetDocumentStatsRequest {
    try {
      return GetDocumentStatsRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(
    request: WordProtocol.GetDocumentStatsRequest
  ): Promise<WordProtocol.DocumentStatsResult> {
    this.log("debug", `Getting document stats (requestId: ${request.requestId})`);

    // Call word-tools function
    const stats = await getDocumentStats();

    this.log(
      "debug",
      `Document stats retrieved: ${stats.wordCount} words, ${stats.characterCount} chars`
    );

    // Map word-tools DocumentStats to protocol DocumentStatsResult
    // word-tools: characterCount (with spaces), characterCountNoSpaces
    // protocol: characterCount (without spaces), characterCountWithSpaces
    return {
      characterCount: stats.characterCountNoSpaces,
      characterCountWithSpaces: stats.characterCount,
      wordCount: stats.wordCount,
      paragraphCount: stats.paragraphCount,
      pageCount: stats.pageCount,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle document not found errors
      if (message.includes("document") && message.includes("not found")) {
        return ErrorCodes.DOCUMENT_NOT_FOUND;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:add:style event
 */
export class AddStyleHandler extends BaseHandler<WordProtocol.AddStyleRequest> {
  constructor(logger?: Logger) {
    super("AddStyle", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.AddStyleRequest {
    try {
      return AddStyleRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.AddStyleRequest): Promise<{
    success: boolean;
    styleName: string;
    message?: string;
  }> {
    const { styleName, styleType, basedOn } = request;

    this.log("debug", `Adding style '${styleName}' (requestId: ${request.requestId})`);

    // Call word-tools function
    const { addStyle } = await import("@/word-tools");
    const result = await addStyle({ styleName, styleType, basedOn });

    this.log("debug", `Style added: ${result.success}`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle style-specific errors
      if (message.includes("style") && message.includes("exists")) {
        return ErrorCodes.OFFICE_API_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:apply:style event
 */
export class ApplyStyleHandler extends BaseHandler<WordProtocol.ApplyStyleRequest> {
  constructor(logger?: Logger) {
    super("ApplyStyle", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.ApplyStyleRequest {
    try {
      return ApplyStyleRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.ApplyStyleRequest): Promise<{
    success: boolean;
    appliedCount: number;
    message?: string;
  }> {
    const { styleName, format, target, locator } = request;

    const operationDesc = format ? "formatting" : `style '${styleName}'`;
    this.log("debug", `Applying ${operationDesc} (requestId: ${request.requestId})`);

    // Call word-tools function
    const { applyStyle } = await import("@/word-tools");
    const result = await applyStyle({ styleName, format, target, locator });

    this.log("debug", `Style/format applied: ${result.appliedCount} objects`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle style-specific errors
      if (message.includes("style") && message.includes("not found")) {
        return ErrorCodes.OFFICE_API_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:get:selection event
 *
 * Lightweight query for cursor/selection position without full content
 */
export class GetSelectionHandler extends BaseHandler<WordProtocol.GetSelectionRequest> {
  constructor(logger?: Logger) {
    super("GetSelection", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.GetSelectionRequest {
    try {
      return GetSelectionRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(
    request: WordProtocol.GetSelectionRequest
  ): Promise<WordProtocol.SelectionInfo> {
    this.log("debug", `Getting selection info (requestId: ${request.requestId})`);

    // Call word-tools getSelection function
    const result = await getSelection();

    this.log("debug", `Selection info retrieved: ${result.type}, isEmpty=${result.isEmpty}`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:move:cursor event
 *
 * Move cursor or position to specified location (supports 3 modes)
 * Platform compatibility:
 * - All platforms: absolute, relative modes
 * - Windows Desktop only: goTo mode (semantic navigation)
 */
export class MoveCursorHandler extends BaseHandler<WordProtocol.MoveCursorRequest> {
  constructor(logger?: Logger) {
    super("MoveCursor", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.MoveCursorRequest {
    try {
      return MoveCursorRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(
    request: WordProtocol.MoveCursorRequest
  ): Promise<WordProtocol.SelectionInfo> {
    const { mode, absolutePosition, relativeOffset, goToTarget } = request;

    this.log("debug", `Moving cursor in ${mode} mode (requestId: ${request.requestId})`);

    // Convert protocol request to word-tools options
    let options;
    if (mode === "absolute" && absolutePosition !== undefined) {
      options = { absolutePosition };
    } else if (mode === "relative" && relativeOffset !== undefined) {
      options = { relativeOffset };
    } else if (mode === "goTo" && goToTarget) {
      options = {
        goTo: {
          what: goToTarget.what,
          which: goToTarget.which,
          count: goToTarget.count,
        },
      };
    } else {
      throw new Error(`Invalid mode or missing required parameters for mode: ${mode}`);
    }

    // Call word-tools moveCursor function
    const result = await moveCursor(options);

    this.log("debug", `Cursor moved: ${result.type}, start=${result.start}`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      // Handle validation errors
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle API not supported errors (goTo mode on non-Windows platforms)
      if (message.includes("api_not_available") || message.includes("api_not_supported")) {
        return ErrorCodes.NOT_IMPLEMENTED;
      }

      // Handle invalid parameters
      if (message.includes("invalid_param")) {
        return ErrorCodes.INVALID_PARAM;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:select:text event
 *
 * Selects text in the document by searching for it
 */
export class SelectTextHandler extends BaseHandler<WordProtocol.SelectTextRequest> {
  constructor(logger?: Logger) {
    super("SelectText", logger);
  }

  /**
   * Validate request using Zod schema
   */
  protected validateRequest(request: unknown): WordProtocol.SelectTextRequest {
    try {
      return SelectTextRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(
    request: WordProtocol.SelectTextRequest
  ): Promise<WordProtocol.SelectTextResult> {
    const { searchText, searchOptions, selectionMode, selectIndex } = request;

    this.log("debug", `Selecting text "${searchText}" (requestId: ${request.requestId})`);

    // Call word-tools selectText function
    const result = await selectText({
      searchText,
      searchOptions,
      selectionMode,
      selectIndex,
    });

    // Check if text was found and selected
    // If not found, throw error to return proper error response (success=false)
    if (!result.success) {
      throw new Error(`Text not found: "${searchText}" (${result.matchCount} matches)`);
    }

    this.log(
      "debug",
      `Text selected: ${result.selectedText} (match ${result.selectedIndex}/${result.matchCount})`
    );

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }

      // Handle document not found errors
      if (message.includes("document") && message.includes("not found")) {
        return ErrorCodes.DOCUMENT_NOT_FOUND;
      }

      // Handle search-related errors
      if (message.includes("search") || message.includes("not found")) {
        return ErrorCodes.OFFICE_API_ERROR;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:append:text event
 */
export class AppendTextHandler extends BaseHandler<WordProtocol.AppendTextRequest> {
  constructor(logger?: Logger) {
    super("AppendText", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.AppendTextRequest {
    try {
      return AppendTextRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.AppendTextRequest): Promise<{
    appended: boolean;
    length: number;
  }> {
    const { text, location = "End", format } = request;

    this.log("debug", `Appending text at ${location} (requestId: ${request.requestId})`);

    if (location === "Start") {
      // word-tool appendText only supports End, use insertText for Start
      await insertText({
        text,
        location: "Start",
        format: format as TextFormatExtended | undefined,
      });
    } else {
      await appendText({
        text,
        format: format as TextFormatExtended | undefined,
      });
    }

    this.log("debug", `Text appended successfully`);

    return {
      appended: true,
      length: text.length,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:insert:image event
 */
export class InsertImageHandler extends BaseHandler<WordProtocol.InsertImageRequest> {
  constructor(logger?: Logger) {
    super("InsertImage", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.InsertImageRequest {
    try {
      return InsertImageRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.InsertImageRequest): Promise<{
    inserted: boolean;
    imageId: string;
  }> {
    const { image, location, wrapType } = request;

    this.log("debug", `Inserting image (requestId: ${request.requestId})`);

    // Map protocol location.type to word-tool insertLocation
    let insertLocation: "Start" | "End" | "Before" | "After" | "Replace" = "End";
    if (location?.type) {
      switch (location.type) {
        case "Cursor":
          insertLocation = "End";
          break;
        case "Start":
          insertLocation = "Start";
          break;
        case "End":
          insertLocation = "End";
          break;
        case "BeforeBookmark":
          insertLocation = "Before";
          break;
        case "AfterBookmark":
          insertLocation = "After";
          break;
      }
    }

    // Map protocol wrapType to word-tool WrapType
    // Protocol: "Inline"|"Square"|"Tight"|"Behind"|"InFront"
    // word-tool: "Inline"|"Square"|"Tight"|"Through"|"TopBottom"|"Behind"|"Front"
    const protocolToWrapType: Record<string, WrapType> = {
      Inline: "Inline",
      Square: "Square",
      Tight: "Tight",
      Behind: "Behind",
      InFront: "Front",
    };

    const mappedWrapType = wrapType ? protocolToWrapType[wrapType] : undefined;
    const isFloating = mappedWrapType && mappedWrapType !== "Inline";

    const result = await insertImage({
      base64: image.base64,
      width: image.width,
      height: image.height,
      altText: image.altText,
      insertLocation,
      layoutType: isFloating ? "floating" : "inline",
      floatingOptions: isFloating ? { wrapType: mappedWrapType } : undefined,
    });

    if (!result.success) {
      throw new Error(result.error || "Failed to insert image");
    }

    this.log("debug", `Image inserted successfully: ${result.imageId}`);

    return {
      inserted: true,
      imageId: result.imageId || `img-${Date.now()}`,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:insert:table event
 */
export class InsertTableHandler extends BaseHandler<WordProtocol.InsertTableRequest> {
  constructor(logger?: Logger) {
    super("InsertTable", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.InsertTableRequest {
    try {
      return InsertTableRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.InsertTableRequest): Promise<{
    tableId: string;
    rowCount: number;
    columnCount: number;
  }> {
    const { options } = request;

    this.log(
      "debug",
      `Inserting table ${options.rows}x${options.columns} (requestId: ${request.requestId})`
    );

    const result = await insertTable({
      rows: options.rows,
      columns: options.columns,
      data: options.data,
      styleOptions: options.style ? { styleType: options.style } : undefined,
    });

    if (!result.success) {
      throw new Error(result.error || "Failed to insert table");
    }

    this.log("debug", `Table inserted successfully: index=${result.tableIndex}`);

    return {
      tableId: `table-${result.tableIndex ?? 0}`,
      rowCount: options.rows,
      columnCount: options.columns,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:insert:equation event
 */
export class InsertEquationHandler extends BaseHandler<WordProtocol.InsertEquationRequest> {
  constructor(logger?: Logger) {
    super("InsertEquation", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.InsertEquationRequest {
    try {
      return InsertEquationRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.InsertEquationRequest): Promise<{
    equationId: string;
  }> {
    const { latex } = request;

    this.log("debug", `Inserting equation (requestId: ${request.requestId})`);

    const result = await insertEquation(latex, "End");

    if (!result.success) {
      throw new Error(result.error || "Failed to insert equation");
    }

    this.log("debug", `Equation inserted successfully`);

    return {
      equationId: `eq-${Date.now()}`,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:insert:toc event
 */
export class InsertTOCHandler extends BaseHandler<WordProtocol.InsertTOCRequest> {
  constructor(logger?: Logger) {
    super("InsertTOC", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.InsertTOCRequest {
    try {
      return InsertTOCRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.InsertTOCRequest): Promise<{
    inserted: boolean;
  }> {
    const { options } = request;

    this.log("debug", `Inserting table of contents (requestId: ${request.requestId})`);

    // Map protocol maxLevel to word-tool levels array
    const tocOptions = options
      ? {
          levels: options.maxLevel
            ? Array.from({ length: options.maxLevel }, (_, i) => i + 1)
            : undefined,
        }
      : undefined;

    const result = await insertTableOfContents("Start", tocOptions);

    if (!result.success) {
      throw new Error(result.error || "Failed to insert table of contents");
    }

    this.log("debug", `Table of contents inserted successfully`);

    return {
      inserted: true,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:export:content event
 */
export class ExportContentHandler extends BaseHandler<WordProtocol.ExportContentRequest> {
  constructor(logger?: Logger) {
    super("ExportContent", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.ExportContentRequest {
    try {
      return ExportContentRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.ExportContentRequest): Promise<{
    content: string;
    format: string;
  }> {
    const { format } = request;

    this.log("debug", `Exporting content as ${format} (requestId: ${request.requestId})`);

    let content: string;

    if (format === "text") {
      // Get plain text directly via Word.run
      content = await Word.run(async (context) => {
        const body = context.document.body;
        body.load("text");
        await context.sync();
        return body.text;
      });
    } else if (format === "html") {
      const result = await exportContent({ scope: "document", format: "html" });
      content = result.content;
    } else {
      // markdown: get HTML and do basic conversion
      const result = await exportContent({ scope: "document", format: "html" });
      content = this.htmlToBasicMarkdown(result.content);
    }

    this.log("debug", `Content exported: ${content.length} chars`);

    return {
      content,
      format,
    };
  }

  private htmlToBasicMarkdown(html: string): string {
    let md = html;
    // Convert headings
    md = md.replace(/<h1[^>]*>(.*?)<\/h1>/gi, "# $1\n\n");
    md = md.replace(/<h2[^>]*>(.*?)<\/h2>/gi, "## $1\n\n");
    md = md.replace(/<h3[^>]*>(.*?)<\/h3>/gi, "### $1\n\n");
    md = md.replace(/<h4[^>]*>(.*?)<\/h4>/gi, "#### $1\n\n");
    md = md.replace(/<h5[^>]*>(.*?)<\/h5>/gi, "##### $1\n\n");
    md = md.replace(/<h6[^>]*>(.*?)<\/h6>/gi, "###### $1\n\n");
    // Convert paragraphs
    md = md.replace(/<p[^>]*>(.*?)<\/p>/gi, "$1\n\n");
    // Convert bold and italic
    md = md.replace(/<strong[^>]*>(.*?)<\/strong>/gi, "**$1**");
    md = md.replace(/<em[^>]*>(.*?)<\/em>/gi, "*$1*");
    md = md.replace(/<b[^>]*>(.*?)<\/b>/gi, "**$1**");
    md = md.replace(/<i[^>]*>(.*?)<\/i>/gi, "*$1*");
    // Convert line breaks
    md = md.replace(/<br\s*\/?>/gi, "\n");
    // Strip remaining HTML tags
    md = md.replace(/<[^>]+>/g, "");
    // Decode HTML entities
    md = md.replace(/&amp;/g, "&");
    md = md.replace(/&lt;/g, "<");
    md = md.replace(/&gt;/g, ">");
    md = md.replace(/&quot;/g, '"');
    md = md.replace(/&#39;/g, "'");
    md = md.replace(/&nbsp;/g, " ");
    return md.trim();
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:get:comments event
 */
export class GetCommentsHandler extends BaseHandler<WordProtocol.GetCommentsRequest> {
  constructor(logger?: Logger) {
    super("GetComments", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.GetCommentsRequest {
    try {
      return GetCommentsRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.GetCommentsRequest): Promise<{
    comments: WordProtocol.CommentData[];
  }> {
    this.log("debug", `Getting comments (requestId: ${request.requestId})`);

    const comments = await getComments(request.options);

    // Map CommentInfo (Date) → CommentData (ISO string)
    const commentDataList: WordProtocol.CommentData[] = comments.map((c) => ({
      id: c.id,
      content: c.content,
      authorName: c.authorName,
      authorEmail: c.authorEmail,
      creationDate: c.creationDate instanceof Date ? c.creationDate.toISOString() : undefined,
      resolved: c.resolved ?? false,
      associatedText: c.associatedText,
      replies: c.replies?.map((r) => ({
        id: r.id,
        content: r.content,
        authorName: r.authorName,
        authorEmail: r.authorEmail,
        creationDate: r.creationDate instanceof Date ? r.creationDate.toISOString() : undefined,
      })),
    }));

    this.log("debug", `Retrieved ${commentDataList.length} comments`);

    return { comments: commentDataList };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:insert:comment event
 */
export class InsertCommentHandler extends BaseHandler<WordProtocol.InsertCommentRequest> {
  constructor(logger?: Logger) {
    super("InsertComment", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.InsertCommentRequest {
    try {
      return InsertCommentRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.InsertCommentRequest): Promise<{
    commentId: string;
  }> {
    const { text, target } = request;

    this.log(
      "debug",
      `Inserting comment (requestId: ${request.requestId}, target: ${target?.type ?? "selection"})`
    );

    const result = await insertComment({ text, target });

    this.log("debug", `Comment inserted: ${result.commentId}`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
      if (message.includes("selection") && message.includes("empty")) {
        return ErrorCodes.SELECTION_EMPTY;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:delete:comment event
 */
export class DeleteCommentHandler extends BaseHandler<WordProtocol.DeleteCommentRequest> {
  constructor(logger?: Logger) {
    super("DeleteComment", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.DeleteCommentRequest {
    try {
      return DeleteCommentRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.DeleteCommentRequest): Promise<{
    deleted: boolean;
  }> {
    const { commentId } = request;

    this.log("debug", `Deleting comment ${commentId} (requestId: ${request.requestId})`);

    const result = await deleteComment({ commentId });

    this.log("debug", `Comment deleted: ${commentId}`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
      if (message.includes("not found")) {
        return ErrorCodes.OFFICE_API_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:reply:comment event
 */
export class ReplyCommentHandler extends BaseHandler<WordProtocol.ReplyCommentRequest> {
  constructor(logger?: Logger) {
    super("ReplyComment", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.ReplyCommentRequest {
    try {
      return ReplyCommentRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.ReplyCommentRequest): Promise<{
    replyId: string;
  }> {
    const { commentId, text } = request;

    this.log("debug", `Replying to comment ${commentId} (requestId: ${request.requestId})`);

    const result = await replyComment({ commentId, text });

    this.log("debug", `Reply added: ${result.replyId}`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
      if (message.includes("not found")) {
        return ErrorCodes.OFFICE_API_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:resolve:comment event
 */
export class ResolveCommentHandler extends BaseHandler<WordProtocol.ResolveCommentRequest> {
  constructor(logger?: Logger) {
    super("ResolveComment", logger);
  }

  protected validateRequest(request: unknown): WordProtocol.ResolveCommentRequest {
    try {
      return ResolveCommentRequestSchema.parse(request);
    } catch (error) {
      const zodError = error as ZodError;
      const issues = zodError.issues.map((issue) => ({
        path: issue.path.join("."),
        message: issue.message,
      }));
      throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
    }
  }

  protected async execute(request: WordProtocol.ResolveCommentRequest): Promise<{
    resolved: boolean;
  }> {
    const { commentId, resolved } = request;

    this.log(
      "debug",
      `${resolved ? "Resolving" : "Unresolving"} comment ${commentId} (requestId: ${request.requestId})`
    );

    const result = await resolveComment({ commentId, resolved });

    this.log("debug", `Comment ${resolved ? "resolved" : "unresolved"}: ${commentId}`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    if (error instanceof Error) {
      const message = error.message.toLowerCase();
      if (message.includes("validation failed")) {
        return ErrorCodes.VALIDATION_ERROR;
      }
      if (message.includes("not found")) {
        return ErrorCodes.OFFICE_API_ERROR;
      }
    }
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Collection of all Word handlers
 */
export class WordHandlers {
  private getSelectedContent: GetSelectedContentHandler;
  private insertText: InsertTextHandler;
  private replaceSelection: ReplaceSelectionHandler;
  private replaceText: ReplaceTextHandler;
  private getStyles: GetStylesHandler;
  private getVisibleContent: GetVisibleContentHandler;
  private getDocumentStructure: GetDocumentStructureHandler;
  private getDocumentStats: GetDocumentStatsHandler;
  private addStyle: AddStyleHandler;
  private applyStyle: ApplyStyleHandler;
  private getSelection: GetSelectionHandler;
  private moveCursor: MoveCursorHandler;
  private selectText: SelectTextHandler;
  private appendText: AppendTextHandler;
  private insertImage: InsertImageHandler;
  private insertTable: InsertTableHandler;
  private insertEquation: InsertEquationHandler;
  private insertTOC: InsertTOCHandler;
  private exportContent: ExportContentHandler;
  private getComments: GetCommentsHandler;
  private insertComment: InsertCommentHandler;
  private deleteComment: DeleteCommentHandler;
  private replyComment: ReplyCommentHandler;
  private resolveComment: ResolveCommentHandler;

  constructor(logger?: Logger) {
    this.getSelectedContent = new GetSelectedContentHandler(logger);
    this.insertText = new InsertTextHandler(logger);
    this.replaceSelection = new ReplaceSelectionHandler(logger);
    this.replaceText = new ReplaceTextHandler(logger);
    this.getStyles = new GetStylesHandler(logger);
    this.getVisibleContent = new GetVisibleContentHandler(logger);
    this.getDocumentStructure = new GetDocumentStructureHandler(logger);
    this.getDocumentStats = new GetDocumentStatsHandler(logger);
    this.addStyle = new AddStyleHandler(logger);
    this.applyStyle = new ApplyStyleHandler(logger);
    this.getSelection = new GetSelectionHandler(logger);
    this.moveCursor = new MoveCursorHandler(logger);
    this.selectText = new SelectTextHandler(logger);
    this.appendText = new AppendTextHandler(logger);
    this.insertImage = new InsertImageHandler(logger);
    this.insertTable = new InsertTableHandler(logger);
    this.insertEquation = new InsertEquationHandler(logger);
    this.insertTOC = new InsertTOCHandler(logger);
    this.exportContent = new ExportContentHandler(logger);
    this.getComments = new GetCommentsHandler(logger);
    this.insertComment = new InsertCommentHandler(logger);
    this.deleteComment = new DeleteCommentHandler(logger);
    this.replyComment = new ReplyCommentHandler(logger);
    this.resolveComment = new ResolveCommentHandler(logger);
  }

  /**
   * Get all handlers as a map
   */
  getHandlers(): Map<string, BaseHandler> {
    return new Map<string, BaseHandler>([
      ["word:get:selectedContent", this.getSelectedContent],
      ["word:insert:text", this.insertText],
      ["word:replace:selection", this.replaceSelection],
      ["word:replace:text", this.replaceText],
      ["word:get:styles", this.getStyles],
      ["word:get:visibleContent", this.getVisibleContent],
      ["word:get:documentStructure", this.getDocumentStructure],
      ["word:get:documentStats", this.getDocumentStats],
      ["word:add:style", this.addStyle],
      ["word:apply:style", this.applyStyle],
      ["word:get:selection", this.getSelection],
      ["word:move:cursor", this.moveCursor],
      ["word:select:text", this.selectText],
      ["word:append:text", this.appendText],
      ["word:insert:image", this.insertImage],
      ["word:insert:table", this.insertTable],
      ["word:insert:equation", this.insertEquation],
      ["word:insert:toc", this.insertTOC],
      ["word:export:content", this.exportContent],
      ["word:get:comments", this.getComments],
      ["word:insert:comment", this.insertComment],
      ["word:delete:comment", this.deleteComment],
      ["word:reply:comment", this.replyComment],
      ["word:resolve:comment", this.resolveComment],
    ]);
  }

  /**
   * Get handler for specific event
   */
  getHandler(event: string): BaseHandler | undefined {
    const handlers = this.getHandlers();
    return handlers.get(event);
  }

  /**
   * Get required event names
   */
  getRequiredEvents(): string[] {
    return Array.from(this.getHandlers().keys());
  }
}

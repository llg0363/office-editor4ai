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
import type { Logger } from "../types";
import { BaseHandler } from "./base-handler";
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
import type { TextFormatExtended, ProtocolImageData, StyleInfo } from "@/word-tools";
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
    const { searchText, replaceText: replacementText, options } = request;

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

/**
 * PPT Event Handlers
 *
 * Socket.IO event handlers for PowerPoint operations.
 * Each handler extends BaseHandler from @office4ai/shared/socketio.
 *
 * @module socketio/handlers/ppt-handlers
 */

import type { ErrorCode } from "@office4ai/shared";
import { ErrorCodes } from "@office4ai/shared";
import { BaseHandler } from "@office4ai/shared/socketio";
import type { Logger } from "@office4ai/shared/socketio";
import type { PptProtocol } from "@/socketio/types";
import {
  GetCurrentSlideElementsRequestSchema,
  GetSlideElementsRequestSchema,
  GetSlideScreenshotRequestSchema,
  GetSlideInfoRequestSchema,
  GetSlideLayoutsRequestSchema,
  InsertTextRequestSchema,
  InsertImageRequestSchema,
  InsertTableRequestSchema,
  InsertShapeRequestSchema,
  DeleteSlideRequestSchema,
  AddSlideRequestSchema,
  MoveSlideRequestSchema,
  GotoSlideRequestSchema,
  UpdateTextBoxRequestSchema,
  DeleteElementRequestSchema,
  UpdateImageRequestSchema,
  UpdateTableCellRequestSchema,
  UpdateTableRowColumnRequestSchema,
  UpdateTableFormatRequestSchema,
  UpdateElementRequestSchema,
  ReorderElementRequestSchema,
} from "@/socketio/schemas";
import {
  getCurrentSlideElements,
  getSlideElements,
  getSlideScreenshot,
  getSlideLayoutInfo,
  getSlideDimensions,
  getAvailableSlideLayouts,
  insertTextToSlide,
  insertImageToSlide,
  insertTableToSlide,
  insertShapeToSlide,
  deleteSlides,
  addSlide,
  moveSlide,
  gotoSlide,
  updateTextBox,
  deleteElementById,
  deleteElementsByIds,
  replaceImage,
  updateTableCellsBatch,
  updateTableRow,
  updateTableColumn,
  updateCellFormatsBatch,
  updateRowFormat,
  updateColumnFormat,
  updateElement,
  reorderElement,
} from "@/ppt-tools";
import type { ZodError } from "zod";

// ============================================================================
// Helper: Zod validation
// ============================================================================

function parseZodOrThrow(schema: { parse: (data: unknown) => unknown }, request: unknown): void {
  try {
    schema.parse(request);
  } catch (error) {
    const zodError = error as ZodError;
    const issues = zodError.issues.map((issue) => ({
      path: issue.path.join("."),
      message: issue.message,
    }));
    throw new Error(`Validation failed: ${JSON.stringify(issues)}`);
  }
}

function mapValidationError(error: unknown): ErrorCode {
  if (error instanceof Error) {
    const message = error.message.toLowerCase();
    if (message.includes("validation failed")) {
      return ErrorCodes.VALIDATION_ERROR;
    }
  }
  return ErrorCodes.OFFICE_API_ERROR;
}

// ============================================================================
// Content Retrieval Handlers
// ============================================================================

/**
 * Handler for ppt:get:currentSlideElements
 */
export class GetCurrentSlideElementsHandler extends BaseHandler<PptProtocol.GetCurrentSlideElementsRequest> {
  constructor(logger?: Logger) {
    super("GetCurrentSlideElements", logger);
  }

  protected validateRequest(request: PptProtocol.GetCurrentSlideElementsRequest): void {
    parseZodOrThrow(GetCurrentSlideElementsRequestSchema, request);
  }

  protected async execute(
    request: PptProtocol.GetCurrentSlideElementsRequest
  ): Promise<{ slideIndex: number; elements: unknown[] }> {
    this.log("debug", `Getting current slide elements (requestId: ${request.requestId})`);

    const elements = await getCurrentSlideElements();

    this.log("debug", `Retrieved ${elements.length} elements from current slide`);

    return {
      slideIndex: 0, // Current slide, actual index unknown without additional API call
      elements,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:get:slideElements
 */
export class GetSlideElementsHandler extends BaseHandler<PptProtocol.GetSlideElementsRequest> {
  constructor(logger?: Logger) {
    super("GetSlideElements", logger);
  }

  protected validateRequest(request: PptProtocol.GetSlideElementsRequest): void {
    parseZodOrThrow(GetSlideElementsRequestSchema, request);
  }

  protected async execute(
    request: PptProtocol.GetSlideElementsRequest
  ): Promise<{ slideIndex: number; elements: unknown[] }> {
    const { slideIndex } = request;

    this.log("debug", `Getting elements for slide ${slideIndex} (requestId: ${request.requestId})`);

    // Protocol slideIndex is 0-based, ppt-tools slideNumber is 1-based
    const elements = await getSlideElements({ slideNumber: slideIndex + 1 });

    this.log("debug", `Retrieved ${elements.length} elements from slide ${slideIndex}`);

    return {
      slideIndex,
      elements,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:get:slideScreenshot
 */
export class GetSlideScreenshotHandler extends BaseHandler<PptProtocol.GetSlideScreenshotRequest> {
  constructor(logger?: Logger) {
    super("GetSlideScreenshot", logger);
  }

  protected validateRequest(request: PptProtocol.GetSlideScreenshotRequest): void {
    parseZodOrThrow(GetSlideScreenshotRequestSchema, request);
  }

  protected async execute(
    request: PptProtocol.GetSlideScreenshotRequest
  ): Promise<{ base64: string; format: string }> {
    const { slideIndex } = request;
    const format = request.options?.format;
    const quality = request.options?.quality;

    this.log(
      "debug",
      `Getting screenshot for slide ${slideIndex} (format: ${format ?? "png"}, requestId: ${request.requestId})`
    );

    const result = await getSlideScreenshot({ slideIndex, format, quality });

    this.log("debug", `Screenshot captured for slide ${slideIndex} (format: ${result.format})`);

    return {
      base64: result.imageBase64,
      format: result.format,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:get:slideInfo
 * Combines getSlideLayoutInfo() + getSlideDimensions()
 */
export class GetSlideInfoHandler extends BaseHandler<PptProtocol.GetSlideInfoRequest> {
  constructor(logger?: Logger) {
    super("GetSlideInfo", logger);
  }

  protected validateRequest(request: PptProtocol.GetSlideInfoRequest): void {
    parseZodOrThrow(GetSlideInfoRequestSchema, request);
  }

  protected async execute(request: PptProtocol.GetSlideInfoRequest): Promise<unknown> {
    const { slideIndex } = request;

    this.log("debug", `Getting slide info (requestId: ${request.requestId})`);

    // Get layout info and dimensions in parallel
    const slideNumber = slideIndex !== undefined ? slideIndex + 1 : undefined;
    const [layoutInfo, dimensions] = await Promise.all([
      getSlideLayoutInfo({ slideNumber }),
      getSlideDimensions(),
    ]);

    this.log("debug", `Slide info retrieved: ${layoutInfo.elements.length} elements`);

    const result: Record<string, unknown> = {
      slideCount: layoutInfo.slideCount,
      dimensions: {
        width: dimensions.width,
        height: dimensions.height,
        aspectRatio: dimensions.aspectRatio,
        isFromAPI: dimensions.isFromAPI,
      },
      currentSlideIndex: layoutInfo.slideNumber - 1,
    };

    // 仅当请求中指定 slideIndex 时返回 slideInfo
    if (slideIndex !== undefined) {
      result.slideInfo = {
        slideIndex: layoutInfo.slideNumber - 1,
        slideId: layoutInfo.slideId,
        layout: layoutInfo.layout,
        elements: layoutInfo.elements,
        background: layoutInfo.background,
      };
    }

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:get:slideLayouts
 */
export class GetSlideLayoutsHandler extends BaseHandler<PptProtocol.GetSlideLayoutsRequest> {
  constructor(logger?: Logger) {
    super("GetSlideLayouts", logger);
  }

  protected validateRequest(request: PptProtocol.GetSlideLayoutsRequest): void {
    parseZodOrThrow(GetSlideLayoutsRequestSchema, request);
  }

  protected async execute(
    request: PptProtocol.GetSlideLayoutsRequest
  ): Promise<{ layouts: unknown[] }> {
    this.log("debug", `Getting slide layouts (requestId: ${request.requestId})`);

    const layouts = await getAvailableSlideLayouts({
      includePlaceholders: request.options?.includePlaceholders,
    });

    this.log("debug", `Retrieved ${layouts.length} slide layouts`);

    return { layouts };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

// ============================================================================
// Content Insertion Handlers
// ============================================================================

/**
 * Handler for ppt:insert:text
 */
export class InsertTextHandler extends BaseHandler<PptProtocol.InsertTextRequest> {
  constructor(logger?: Logger) {
    super("InsertText", logger);
  }

  protected validateRequest(request: PptProtocol.InsertTextRequest): void {
    parseZodOrThrow(InsertTextRequestSchema, request);
  }

  protected async execute(request: PptProtocol.InsertTextRequest): Promise<{
    elementId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {
    const { text, options } = request;

    this.log("debug", `Inserting text (requestId: ${request.requestId})`);

    await insertTextToSlide({
      text,
      slideIndex: options?.slideIndex,
      left: options?.left,
      top: options?.top,
      width: options?.width,
      height: options?.height,
      fillColor: options?.fillColor,
    });

    this.log("debug", `Text inserted successfully`);

    return {
      elementId: `text-${Date.now()}`,
      slideIndex: options?.slideIndex ?? 0,
      left: options?.left ?? 100,
      top: options?.top ?? 100,
      width: options?.width ?? 400,
      height: options?.height ?? 50,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:insert:image
 */
export class InsertImageHandler extends BaseHandler<PptProtocol.InsertImageRequest> {
  constructor(logger?: Logger) {
    super("InsertImage", logger);
  }

  protected validateRequest(request: PptProtocol.InsertImageRequest): void {
    parseZodOrThrow(InsertImageRequestSchema, request);
  }

  protected async execute(request: PptProtocol.InsertImageRequest): Promise<{
    imageId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {
    const { image, options } = request;

    this.log("debug", `Inserting image (requestId: ${request.requestId})`);

    const result = await insertImageToSlide({
      imageSource: image.base64,
      slideIndex: options?.slideIndex,
      left: options?.left,
      top: options?.top,
      width: options?.width,
      height: options?.height,
    });

    this.log("debug", `Image inserted: ${result.imageId}`);

    return {
      imageId: result.imageId || `img-${Date.now()}`,
      slideIndex: options?.slideIndex ?? 0,
      left: options?.left ?? 100,
      top: options?.top ?? 100,
      width: result.width,
      height: result.height,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:insert:table
 */
export class InsertTableHandler extends BaseHandler<PptProtocol.InsertTableRequest> {
  constructor(logger?: Logger) {
    super("InsertTable", logger);
  }

  protected validateRequest(request: PptProtocol.InsertTableRequest): void {
    parseZodOrThrow(InsertTableRequestSchema, request);
  }

  protected async execute(request: PptProtocol.InsertTableRequest): Promise<{
    elementId: string;
    rowCount: number;
    columnCount: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {
    const { options } = request;

    this.log(
      "debug",
      `Inserting table ${options.rows}x${options.columns} (requestId: ${request.requestId})`
    );

    const result = await insertTableToSlide({
      rowCount: options.rows,
      columnCount: options.columns,
      slideIndex: options.slideIndex,
      left: options.left,
      top: options.top,
      values: options.data,
    });

    this.log("debug", `Table inserted: ${result.shapeId}`);

    return {
      elementId: result.shapeId,
      rowCount: result.rowCount,
      columnCount: result.columnCount,
      left: result.left,
      top: result.top,
      width: result.width,
      height: result.height,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:insert:shape
 */
export class InsertShapeHandler extends BaseHandler<PptProtocol.InsertShapeRequest> {
  constructor(logger?: Logger) {
    super("InsertShape", logger);
  }

  protected validateRequest(request: PptProtocol.InsertShapeRequest): void {
    parseZodOrThrow(InsertShapeRequestSchema, request);
  }

  protected async execute(request: PptProtocol.InsertShapeRequest): Promise<{
    shapeId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {
    const { shapeType, options } = request;

    this.log("debug", `Inserting shape ${shapeType} (requestId: ${request.requestId})`);

    // Map protocol shape type to ppt-tools ShapeType
    const shapeTypeMap: Record<string, string> = {
      Rectangle: "rectangle",
      RoundedRectangle: "roundRectangle",
      Circle: "ellipse",
      Oval: "ellipse",
      Triangle: "triangle",
      Line: "line",
      Arrow: "rightArrow",
      Star: "star5",
      TextBox: "rectangle",
    };

    const result = await insertShapeToSlide({
      shapeType: (shapeTypeMap[shapeType] || "rectangle") as Parameters<
        typeof insertShapeToSlide
      >[0]["shapeType"],
      slideIndex: options?.slideIndex,
      left: options?.left,
      top: options?.top,
      width: options?.width,
      height: options?.height,
      fillColor: options?.fillColor,
      lineColor: options?.borderColor,
      lineWeight: options?.borderWidth,
      text: options?.text,
    });

    this.log("debug", `Shape inserted: ${result.shapeId}`);

    return {
      shapeId: result.shapeId,
      slideIndex: options?.slideIndex ?? 0,
      left: result.left,
      top: result.top,
      width: result.width,
      height: result.height,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

// ============================================================================
// Slide Management Handlers
// ============================================================================

/**
 * Handler for ppt:delete:slide
 */
export class DeleteSlideHandler extends BaseHandler<PptProtocol.DeleteSlideRequest> {
  constructor(logger?: Logger) {
    super("DeleteSlide", logger);
  }

  protected validateRequest(request: PptProtocol.DeleteSlideRequest): void {
    parseZodOrThrow(DeleteSlideRequestSchema, request);
  }

  protected async execute(
    request: PptProtocol.DeleteSlideRequest
  ): Promise<{ deleted: boolean; totalSlides: number }> {
    const { slideIndex } = request;

    this.log("debug", `Deleting slide ${slideIndex} (requestId: ${request.requestId})`);

    // Protocol slideIndex is 0-based, ppt-tools slideNumbers is 1-based
    const result = await deleteSlides({ slideNumbers: [slideIndex + 1] });

    if (!result.success) {
      throw new Error(result.message || "Failed to delete slide");
    }

    this.log("debug", `Slide ${slideIndex} deleted`);

    return {
      deleted: true,
      totalSlides: result.deletedCount,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:add:slide
 */
export class AddSlideHandler extends BaseHandler<PptProtocol.AddSlideRequest> {
  constructor(logger?: Logger) {
    super("AddSlide", logger);
  }

  protected validateRequest(request: PptProtocol.AddSlideRequest): void {
    parseZodOrThrow(AddSlideRequestSchema, request);
  }

  protected async execute(
    request: PptProtocol.AddSlideRequest
  ): Promise<{ slideIndex: number; slideId: string }> {
    this.log("debug", `Adding slide (requestId: ${request.requestId})`);

    const result = await addSlide({
      insertIndex: request.options?.insertIndex,
      layout: request.options?.layout,
    });

    if (!result.success) {
      throw new Error(result.message || "Failed to add slide");
    }

    this.log("debug", `Slide added at index ${result.slideIndex}`);

    return {
      slideIndex: result.slideIndex ?? 0,
      slideId: result.slideId ?? `slide-${Date.now()}`,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:move:slide
 */
export class MoveSlideHandler extends BaseHandler<PptProtocol.MoveSlideRequest> {
  constructor(logger?: Logger) {
    super("MoveSlide", logger);
  }

  protected validateRequest(request: PptProtocol.MoveSlideRequest): void {
    parseZodOrThrow(MoveSlideRequestSchema, request);
  }

  protected async execute(
    request: PptProtocol.MoveSlideRequest
  ): Promise<{ fromIndex: number; toIndex: number; totalSlides: number }> {
    const { fromIndex, toIndex } = request;

    this.log("debug", `Moving slide ${fromIndex} → ${toIndex} (requestId: ${request.requestId})`);

    // ppt-tools moveSlide uses 1-based indices
    const result = await moveSlide({ fromIndex: fromIndex + 1, toIndex: toIndex + 1 });

    if (!result.success) {
      throw new Error(result.message || "Failed to move slide");
    }

    this.log("debug", `Slide moved: ${fromIndex} → ${toIndex}`);

    return {
      fromIndex,
      toIndex,
      totalSlides: result.totalSlides ?? 0,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:goto:slide
 */
export class GotoSlideHandler extends BaseHandler<PptProtocol.GotoSlideRequest> {
  constructor(logger?: Logger) {
    super("GotoSlide", logger);
  }

  protected validateRequest(request: PptProtocol.GotoSlideRequest): void {
    parseZodOrThrow(GotoSlideRequestSchema, request);
  }

  protected async execute(request: PptProtocol.GotoSlideRequest): Promise<{ slideIndex: number }> {
    const { slideIndex } = request;

    this.log("debug", `Going to slide ${slideIndex} (requestId: ${request.requestId})`);

    // gotoSlide takes 0-based index directly
    const result = await gotoSlide(slideIndex);

    if (!result.success) {
      throw new Error(result.message || "Failed to go to slide");
    }

    this.log("debug", `Navigated to slide ${slideIndex}`);

    return {
      slideIndex: result.slideIndex ?? slideIndex,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

// ============================================================================
// Update Operations Handlers
// ============================================================================

/**
 * Handler for ppt:update:textBox
 */
export class UpdateTextBoxHandler extends BaseHandler<PptProtocol.UpdateTextBoxRequest> {
  constructor(logger?: Logger) {
    super("UpdateTextBox", logger);
  }

  protected validateRequest(request: PptProtocol.UpdateTextBoxRequest): void {
    parseZodOrThrow(UpdateTextBoxRequestSchema, request);
  }

  protected async execute(request: PptProtocol.UpdateTextBoxRequest): Promise<{
    elementId: string;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {
    const { elementId, updates } = request;

    this.log("debug", `Updating text box ${elementId} (requestId: ${request.requestId})`);

    const result = await updateTextBox({
      elementId,
      text: updates.text,
      fontSize: updates.fontSize,
      fontName: updates.fontName,
      fontColor: updates.color,
      bold: updates.bold,
      italic: updates.italic,
    });

    if (!result.success) {
      throw new Error(result.message || "Failed to update text box");
    }

    this.log("debug", `Text box ${elementId} updated`);

    return {
      elementId,
      left: 0,
      top: 0,
      width: 0,
      height: 0,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:delete:element
 * Supports single and batch deletion
 */
export class DeleteElementHandler extends BaseHandler<PptProtocol.DeleteElementRequest> {
  constructor(logger?: Logger) {
    super("DeleteElement", logger);
  }

  protected validateRequest(request: PptProtocol.DeleteElementRequest): void {
    parseZodOrThrow(DeleteElementRequestSchema, request);
  }

  protected async execute(
    request: PptProtocol.DeleteElementRequest
  ): Promise<{ deletedCount: number; slideIndex: number }> {
    const { elementId, elementIds, slideIndex } = request;

    this.log("debug", `Deleting element(s) (requestId: ${request.requestId})`);

    // Protocol slideIndex is 0-based, ppt-tools slideNumber is 1-based
    const slideNumber = slideIndex !== undefined ? slideIndex + 1 : undefined;

    let result;
    if (elementIds && elementIds.length > 0) {
      // Batch deletion
      result = await deleteElementsByIds(elementIds, slideNumber);
    } else if (elementId) {
      // Single deletion
      result = await deleteElementById(elementId, slideNumber);
    } else {
      throw new Error("Either elementId or elementIds must be provided");
    }

    if (!result.success) {
      throw new Error(result.message || "Failed to delete element(s)");
    }

    this.log("debug", `Deleted ${result.deletedCount} element(s)`);

    return {
      deletedCount: result.deletedCount,
      slideIndex: slideIndex ?? 0,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:update:image
 */
export class UpdateImageHandler extends BaseHandler<PptProtocol.UpdateImageRequest> {
  constructor(logger?: Logger) {
    super("UpdateImage", logger);
  }

  protected validateRequest(request: PptProtocol.UpdateImageRequest): void {
    parseZodOrThrow(UpdateImageRequestSchema, request);
  }

  protected async execute(request: PptProtocol.UpdateImageRequest): Promise<{
    elementId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
  }> {
    const { elementId, image, options } = request;

    this.log("debug", `Updating image ${elementId} (requestId: ${request.requestId})`);

    const result = await replaceImage({
      elementId,
      imageSource: image.base64,
      keepDimensions: options?.keepDimensions,
      width: options?.width,
      height: options?.height,
    });

    if (!result.success) {
      throw new Error(result.message || "Failed to update image");
    }

    this.log("debug", `Image ${elementId} updated`);

    return {
      elementId,
      slideIndex: 0,
      left: result.originalDimensions?.left ?? 0,
      top: result.originalDimensions?.top ?? 0,
      width: result.originalDimensions?.width ?? 0,
      height: result.originalDimensions?.height ?? 0,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:update:tableCell
 */
export class UpdateTableCellHandler extends BaseHandler<PptProtocol.UpdateTableCellRequest> {
  constructor(logger?: Logger) {
    super("UpdateTableCell", logger);
  }

  protected validateRequest(request: PptProtocol.UpdateTableCellRequest): void {
    parseZodOrThrow(UpdateTableCellRequestSchema, request);
  }

  protected async execute(request: PptProtocol.UpdateTableCellRequest): Promise<{
    elementId: string;
    cellsUpdated: number;
    rowCount: number;
    columnCount: number;
  }> {
    const { elementId, cells } = request;

    this.log("debug", `Updating ${cells.length} table cells (requestId: ${request.requestId})`);

    const result = await updateTableCellsBatch(
      {
        cells: cells.map((c) => ({
          rowIndex: c.rowIndex,
          columnIndex: c.columnIndex,
          text: c.text,
        })),
      },
      { shapeId: elementId }
    );

    if (!result.success) {
      throw new Error(result.error || "Failed to update table cells");
    }

    this.log("debug", `Updated ${result.cellsUpdated} table cells`);

    return {
      elementId,
      cellsUpdated: result.cellsUpdated,
      rowCount: result.rowCount,
      columnCount: result.columnCount,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:update:tableRowColumn
 * Routes to updateTableRow() or updateTableColumn() based on request fields
 */
export class UpdateTableRowColumnHandler extends BaseHandler<PptProtocol.UpdateTableRowColumnRequest> {
  constructor(logger?: Logger) {
    super("UpdateTableRowColumn", logger);
  }

  protected validateRequest(request: PptProtocol.UpdateTableRowColumnRequest): void {
    parseZodOrThrow(UpdateTableRowColumnRequestSchema, request);
  }

  protected async execute(request: PptProtocol.UpdateTableRowColumnRequest): Promise<{
    elementId: string;
    cellsUpdated: number;
    rowCount: number;
    columnCount: number;
  }> {
    const { elementId, rows, columns } = request;

    this.log("debug", `Updating table rows/columns (requestId: ${request.requestId})`);

    let totalCellsUpdated = 0;
    let lastResult = { rowCount: 0, columnCount: 0 };

    // Process row updates
    if (rows && rows.length > 0) {
      for (const row of rows) {
        const result = await updateTableRow(
          { rowIndex: row.rowIndex, values: row.values },
          { shapeId: elementId }
        );
        if (!result.success) {
          throw new Error(result.error || `Failed to update row ${row.rowIndex}`);
        }
        totalCellsUpdated += result.cellsUpdated;
        lastResult = { rowCount: result.rowCount, columnCount: result.columnCount };
      }
    }

    // Process column updates
    if (columns && columns.length > 0) {
      for (const col of columns) {
        const result = await updateTableColumn(
          { columnIndex: col.columnIndex, values: col.values },
          { shapeId: elementId }
        );
        if (!result.success) {
          throw new Error(result.error || `Failed to update column ${col.columnIndex}`);
        }
        totalCellsUpdated += result.cellsUpdated;
        lastResult = { rowCount: result.rowCount, columnCount: result.columnCount };
      }
    }

    this.log("debug", `Updated ${totalCellsUpdated} cells in rows/columns`);

    return {
      elementId,
      cellsUpdated: totalCellsUpdated,
      rowCount: lastResult.rowCount,
      columnCount: lastResult.columnCount,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:update:tableFormat
 * Routes to updateCellFormatsBatch(), updateRowFormat(), or updateColumnFormat()
 */
export class UpdateTableFormatHandler extends BaseHandler<PptProtocol.UpdateTableFormatRequest> {
  constructor(logger?: Logger) {
    super("UpdateTableFormat", logger);
  }

  protected validateRequest(request: PptProtocol.UpdateTableFormatRequest): void {
    parseZodOrThrow(UpdateTableFormatRequestSchema, request);
  }

  protected async execute(request: PptProtocol.UpdateTableFormatRequest): Promise<{
    elementId: string;
    cellsFormatted: number;
  }> {
    const { elementId, cellFormats, rowFormats, columnFormats } = request;

    this.log("debug", `Updating table format (requestId: ${request.requestId})`);

    let totalFormatted = 0;
    const tableLocation = { shapeId: elementId };

    // Process cell formats
    if (cellFormats && cellFormats.length > 0) {
      const result = await updateCellFormatsBatch(
        {
          cells: cellFormats.map((cf) => ({
            rowIndex: cf.rowIndex,
            columnIndex: cf.columnIndex,
            backgroundColor: cf.backgroundColor,
            fontSize: cf.fontSize,
            fontColor: cf.fontColor,
            fontBold: cf.bold,
            fontItalic: cf.italic,
            horizontalAlignment: cf.horizontalAlignment as "Left" | "Center" | "Right" | undefined,
            verticalAlignment: cf.verticalAlignment as "Top" | "Middle" | "Bottom" | undefined,
          })),
        },
        tableLocation
      );
      if (!result.success) {
        throw new Error(result.error || "Failed to update cell formats");
      }
      totalFormatted += result.cellsUpdated;
    }

    // Process row formats
    if (rowFormats && rowFormats.length > 0) {
      for (const rf of rowFormats) {
        const result = await updateRowFormat(
          {
            rowIndex: rf.rowIndex,
            height: rf.height,
            backgroundColor: rf.backgroundColor,
            fontSize: rf.fontSize,
          },
          tableLocation
        );
        if (!result.success) {
          throw new Error(result.error || `Failed to update row format ${rf.rowIndex}`);
        }
        totalFormatted += result.cellsUpdated;
      }
    }

    // Process column formats
    if (columnFormats && columnFormats.length > 0) {
      for (const cf of columnFormats) {
        const result = await updateColumnFormat(
          {
            columnIndex: cf.columnIndex,
            width: cf.width,
            backgroundColor: cf.backgroundColor,
            fontSize: cf.fontSize,
          },
          tableLocation
        );
        if (!result.success) {
          throw new Error(result.error || `Failed to update column format ${cf.columnIndex}`);
        }
        totalFormatted += result.cellsUpdated;
      }
    }

    this.log("debug", `Formatted ${totalFormatted} cells`);

    return {
      elementId,
      cellsFormatted: totalFormatted,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:update:element
 */
export class UpdateElementHandler extends BaseHandler<PptProtocol.UpdateElementRequest> {
  constructor(logger?: Logger) {
    super("UpdateElement", logger);
  }

  protected validateRequest(request: PptProtocol.UpdateElementRequest): void {
    parseZodOrThrow(UpdateElementRequestSchema, request);
  }

  protected async execute(request: PptProtocol.UpdateElementRequest): Promise<{
    elementId: string;
    slideIndex: number;
    left: number;
    top: number;
    width: number;
    height: number;
    rotation: number;
  }> {
    const { elementId, slideIndex, updates } = request;

    this.log("debug", `Updating element ${elementId} (requestId: ${request.requestId})`);

    // Protocol slideIndex is 0-based, ppt-tools slideNumber is 1-based
    const slideNumber = slideIndex !== undefined ? slideIndex + 1 : undefined;

    const result = await updateElement({
      elementId,
      slideNumber,
      left: updates.left,
      top: updates.top,
      width: updates.width,
      height: updates.height,
      rotation: updates.rotation,
    });

    if (!result.success) {
      throw new Error(result.message || "Failed to update element");
    }

    this.log("debug", `Element ${elementId} updated`);

    return {
      elementId,
      slideIndex: result.slideIndex ?? slideIndex ?? 0,
      left: result.left ?? 0,
      top: result.top ?? 0,
      width: result.width ?? 0,
      height: result.height ?? 0,
      rotation: result.rotation ?? 0,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

/**
 * Handler for ppt:reorder:element
 */
export class ReorderElementHandler extends BaseHandler<PptProtocol.ReorderElementRequest> {
  constructor(logger?: Logger) {
    super("ReorderElement", logger);
  }

  protected validateRequest(request: PptProtocol.ReorderElementRequest): void {
    parseZodOrThrow(ReorderElementRequestSchema, request);
  }

  protected async execute(request: PptProtocol.ReorderElementRequest): Promise<{
    elementId: string;
    slideIndex: number;
    zOrder: number;
  }> {
    const { elementId, slideIndex, action } = request;

    this.log(
      "debug",
      `Reordering element ${elementId}: ${action} (requestId: ${request.requestId})`
    );

    // Protocol slideIndex is 0-based, ppt-tools slideNumber is 1-based
    const slideNumber = slideIndex !== undefined ? slideIndex + 1 : undefined;

    const result = await reorderElement({
      elementId,
      slideNumber,
      action,
    });

    if (!result.success) {
      throw new Error(result.message || "Failed to reorder element");
    }

    this.log("debug", `Element ${elementId} reordered: ${action}`);

    return {
      elementId,
      slideIndex: result.slideIndex ?? slideIndex ?? 0,
      zOrder: result.zOrder ?? 0,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    return mapValidationError(error);
  }
}

// ============================================================================
// PptHandlers Collection
// ============================================================================

/**
 * Collection of all PPT handlers
 */
export class PptHandlers {
  private getCurrentSlideElements: GetCurrentSlideElementsHandler;
  private getSlideElements: GetSlideElementsHandler;
  private getSlideScreenshot: GetSlideScreenshotHandler;
  private getSlideInfo: GetSlideInfoHandler;
  private getSlideLayouts: GetSlideLayoutsHandler;
  private insertText: InsertTextHandler;
  private insertImage: InsertImageHandler;
  private insertTable: InsertTableHandler;
  private insertShape: InsertShapeHandler;
  private deleteSlide: DeleteSlideHandler;
  private addSlide: AddSlideHandler;
  private moveSlide: MoveSlideHandler;
  private gotoSlide: GotoSlideHandler;
  private updateTextBox: UpdateTextBoxHandler;
  private deleteElement: DeleteElementHandler;
  private updateImage: UpdateImageHandler;
  private updateTableCell: UpdateTableCellHandler;
  private updateTableRowColumn: UpdateTableRowColumnHandler;
  private updateTableFormat: UpdateTableFormatHandler;
  private updateElement: UpdateElementHandler;
  private reorderElement: ReorderElementHandler;

  constructor(logger?: Logger) {
    this.getCurrentSlideElements = new GetCurrentSlideElementsHandler(logger);
    this.getSlideElements = new GetSlideElementsHandler(logger);
    this.getSlideScreenshot = new GetSlideScreenshotHandler(logger);
    this.getSlideInfo = new GetSlideInfoHandler(logger);
    this.getSlideLayouts = new GetSlideLayoutsHandler(logger);
    this.insertText = new InsertTextHandler(logger);
    this.insertImage = new InsertImageHandler(logger);
    this.insertTable = new InsertTableHandler(logger);
    this.insertShape = new InsertShapeHandler(logger);
    this.deleteSlide = new DeleteSlideHandler(logger);
    this.addSlide = new AddSlideHandler(logger);
    this.moveSlide = new MoveSlideHandler(logger);
    this.gotoSlide = new GotoSlideHandler(logger);
    this.updateTextBox = new UpdateTextBoxHandler(logger);
    this.deleteElement = new DeleteElementHandler(logger);
    this.updateImage = new UpdateImageHandler(logger);
    this.updateTableCell = new UpdateTableCellHandler(logger);
    this.updateTableRowColumn = new UpdateTableRowColumnHandler(logger);
    this.updateTableFormat = new UpdateTableFormatHandler(logger);
    this.updateElement = new UpdateElementHandler(logger);
    this.reorderElement = new ReorderElementHandler(logger);
  }

  /**
   * Get all handlers as a map
   */
  getHandlers(): Map<string, BaseHandler> {
    return new Map<string, BaseHandler>([
      ["ppt:get:currentSlideElements", this.getCurrentSlideElements],
      ["ppt:get:slideElements", this.getSlideElements],
      ["ppt:get:slideScreenshot", this.getSlideScreenshot],
      ["ppt:get:slideInfo", this.getSlideInfo],
      ["ppt:get:slideLayouts", this.getSlideLayouts],
      ["ppt:insert:text", this.insertText],
      ["ppt:insert:image", this.insertImage],
      ["ppt:insert:table", this.insertTable],
      ["ppt:insert:shape", this.insertShape],
      ["ppt:delete:slide", this.deleteSlide],
      ["ppt:add:slide", this.addSlide],
      ["ppt:move:slide", this.moveSlide],
      ["ppt:goto:slide", this.gotoSlide],
      ["ppt:update:textBox", this.updateTextBox],
      ["ppt:delete:element", this.deleteElement],
      ["ppt:update:image", this.updateImage],
      ["ppt:update:tableCell", this.updateTableCell],
      ["ppt:update:tableRowColumn", this.updateTableRowColumn],
      ["ppt:update:tableFormat", this.updateTableFormat],
      ["ppt:update:element", this.updateElement],
      ["ppt:reorder:element", this.reorderElement],
    ]);
  }

  /**
   * Get handler for specific event
   */
  getHandler(event: string): BaseHandler | undefined {
    return this.getHandlers().get(event);
  }

  /**
   * Get required event names
   */
  getRequiredEvents(): string[] {
    return Array.from(this.getHandlers().keys());
  }
}

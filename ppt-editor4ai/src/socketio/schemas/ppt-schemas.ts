/**
 * Zod Schemas for PPT Socket.IO Events
 *
 * Defines Zod schemas for validating Socket.IO event payloads.
 * All event types mirror PptEvents namespace in @office4ai/shared.
 *
 * @module socketio/schemas/ppt-schemas
 */

import { z } from "zod";

// ============================================================================
// Base Schemas
// ============================================================================

export const BaseRequestSchema = z.object({
  requestId: z.string().min(1, "requestId is required"),
  documentUri: z.string().min(1, "documentUri is required"),
  timestamp: z.number().int().positive().optional(),
});

// ============================================================================
// Content Retrieval Schemas
// ============================================================================

/**
 * ppt:get:currentSlideElements
 */
export const GetCurrentSlideElementsRequestSchema = BaseRequestSchema;

/**
 * ppt:get:slideElements
 */
export const GetSlideElementsRequestSchema = BaseRequestSchema.extend({
  slideIndex: z.number().int().nonnegative(),
  options: z
    .object({
      includeText: z.boolean().optional(),
      includeImages: z.boolean().optional(),
      includeShapes: z.boolean().optional(),
      includeTables: z.boolean().optional(),
      includeCharts: z.boolean().optional(),
    })
    .optional(),
});

/**
 * ppt:get:slideScreenshot
 */
export const GetSlideScreenshotRequestSchema = BaseRequestSchema.extend({
  slideIndex: z.number().int().nonnegative(),
  options: z
    .object({
      format: z.enum(["png", "jpeg"]).optional(),
      quality: z.number().min(0).max(100).optional(),
    })
    .optional(),
});

/**
 * ppt:get:slideInfo
 */
export const GetSlideInfoRequestSchema = BaseRequestSchema.extend({
  slideIndex: z.number().int().nonnegative().optional(),
});

/**
 * ppt:get:slideLayouts
 */
export const GetSlideLayoutsRequestSchema = BaseRequestSchema.extend({
  options: z
    .object({
      includePlaceholders: z.boolean().optional(),
    })
    .optional(),
});

// ============================================================================
// Content Insertion Schemas
// ============================================================================

/**
 * ppt:insert:text
 */
export const InsertTextRequestSchema = BaseRequestSchema.extend({
  text: z.string().min(1, "text is required"),
  options: z
    .object({
      slideIndex: z.number().int().nonnegative().optional(),
      left: z.number().optional(),
      top: z.number().optional(),
      width: z.number().positive().optional(),
      height: z.number().positive().optional(),
      fontSize: z.number().positive().optional(),
      fontName: z.string().optional(),
      color: z.string().optional(),
      fillColor: z.string().optional(),
    })
    .optional(),
});

/**
 * ppt:insert:image
 */
export const InsertImageRequestSchema = BaseRequestSchema.extend({
  image: z.object({
    base64: z.string().min(1, "base64 is required"),
  }),
  options: z
    .object({
      slideIndex: z.number().int().nonnegative().optional(),
      left: z.number().optional(),
      top: z.number().optional(),
      width: z.number().positive().optional(),
      height: z.number().positive().optional(),
    })
    .optional(),
});

/**
 * ppt:insert:table
 */
export const InsertTableRequestSchema = BaseRequestSchema.extend({
  options: z.object({
    rows: z.number().int().positive(),
    columns: z.number().int().positive(),
    slideIndex: z.number().int().nonnegative().optional(),
    left: z.number().optional(),
    top: z.number().optional(),
    data: z.array(z.array(z.string())).optional(),
  }),
});

/**
 * ppt:insert:shape
 */
export const InsertShapeRequestSchema = BaseRequestSchema.extend({
  shapeType: z.enum([
    "Rectangle",
    "RoundedRectangle",
    "Circle",
    "Oval",
    "Triangle",
    "Line",
    "Arrow",
    "Star",
    "TextBox",
  ]),
  options: z
    .object({
      slideIndex: z.number().int().nonnegative().optional(),
      left: z.number().optional(),
      top: z.number().optional(),
      width: z.number().positive().optional(),
      height: z.number().positive().optional(),
      fillColor: z.string().optional(),
      borderColor: z.string().optional(),
      borderWidth: z.number().nonnegative().optional(),
      text: z.string().optional(),
    })
    .optional(),
});

// ============================================================================
// Slide Management Schemas
// ============================================================================

/**
 * ppt:delete:slide
 */
export const DeleteSlideRequestSchema = BaseRequestSchema.extend({
  slideIndex: z.number().int().nonnegative(),
});

/**
 * ppt:add:slide
 */
export const AddSlideRequestSchema = BaseRequestSchema.extend({
  options: z
    .object({
      insertIndex: z.number().int().nonnegative().optional(),
      layout: z.string().optional(),
    })
    .optional(),
});

/**
 * ppt:move:slide
 */
export const MoveSlideRequestSchema = BaseRequestSchema.extend({
  fromIndex: z.number().int().nonnegative(),
  toIndex: z.number().int().nonnegative(),
});

/**
 * ppt:goto:slide
 */
export const GotoSlideRequestSchema = BaseRequestSchema.extend({
  slideIndex: z.number().int().nonnegative(),
});

// ============================================================================
// Update Operations Schemas
// ============================================================================

/**
 * ppt:update:textBox
 */
export const UpdateTextBoxRequestSchema = BaseRequestSchema.extend({
  elementId: z.string().min(1, "elementId is required"),
  updates: z.object({
    text: z.string().optional(),
    fontSize: z.number().positive().optional(),
    fontName: z.string().optional(),
    color: z.string().optional(),
    fillColor: z.string().optional(),
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
  }),
});

/**
 * ppt:delete:element
 */
export const DeleteElementRequestSchema = BaseRequestSchema.extend({
  elementId: z.string().optional(),
  elementIds: z.array(z.string()).optional(),
  slideIndex: z.number().int().nonnegative().optional(),
});

/**
 * ppt:update:image
 */
export const UpdateImageRequestSchema = BaseRequestSchema.extend({
  elementId: z.string().min(1, "elementId is required"),
  image: z.object({
    base64: z.string().min(1, "base64 is required"),
  }),
  options: z
    .object({
      keepDimensions: z.boolean().optional(),
      width: z.number().positive().optional(),
      height: z.number().positive().optional(),
    })
    .optional(),
});

/**
 * ppt:update:tableCell
 */
export const UpdateTableCellRequestSchema = BaseRequestSchema.extend({
  elementId: z.string().min(1, "elementId is required"),
  cells: z.array(
    z.object({
      rowIndex: z.number().int().nonnegative(),
      columnIndex: z.number().int().nonnegative(),
      text: z.string(),
    })
  ),
});

/**
 * ppt:update:tableRowColumn
 */
export const UpdateTableRowColumnRequestSchema = BaseRequestSchema.extend({
  elementId: z.string().min(1, "elementId is required"),
  rows: z
    .array(
      z.object({
        rowIndex: z.number().int().nonnegative(),
        values: z.array(z.string()),
      })
    )
    .optional(),
  columns: z
    .array(
      z.object({
        columnIndex: z.number().int().nonnegative(),
        values: z.array(z.string()),
      })
    )
    .optional(),
});

/**
 * ppt:update:tableFormat
 */
export const UpdateTableFormatRequestSchema = BaseRequestSchema.extend({
  elementId: z.string().min(1, "elementId is required"),
  cellFormats: z
    .array(
      z.object({
        rowIndex: z.number().int().nonnegative(),
        columnIndex: z.number().int().nonnegative(),
        backgroundColor: z.string().optional(),
        fontSize: z.number().positive().optional(),
        fontColor: z.string().optional(),
        bold: z.boolean().optional(),
        italic: z.boolean().optional(),
        horizontalAlignment: z.string().optional(),
        verticalAlignment: z.string().optional(),
      })
    )
    .optional(),
  rowFormats: z
    .array(
      z.object({
        rowIndex: z.number().int().nonnegative(),
        height: z.number().positive().optional(),
        backgroundColor: z.string().optional(),
        fontSize: z.number().positive().optional(),
      })
    )
    .optional(),
  columnFormats: z
    .array(
      z.object({
        columnIndex: z.number().int().nonnegative(),
        width: z.number().positive().optional(),
        backgroundColor: z.string().optional(),
        fontSize: z.number().positive().optional(),
      })
    )
    .optional(),
});

/**
 * ppt:update:element
 */
export const UpdateElementRequestSchema = BaseRequestSchema.extend({
  elementId: z.string().min(1, "elementId is required"),
  slideIndex: z.number().int().nonnegative().optional(),
  updates: z.object({
    left: z.number().optional(),
    top: z.number().optional(),
    width: z.number().positive().optional(),
    height: z.number().positive().optional(),
    rotation: z.number().optional(),
  }),
});

/**
 * ppt:reorder:element
 */
export const ReorderElementRequestSchema = BaseRequestSchema.extend({
  elementId: z.string().min(1, "elementId is required"),
  slideIndex: z.number().int().nonnegative().optional(),
  action: z.enum(["bringToFront", "sendToBack", "bringForward", "sendBackward"]),
});

/**
 * PPT Protocol Types
 *
 * Request types for PPT Socket.IO handlers.
 * Defined as interfaces extending BaseRequest for proper type compatibility.
 *
 * @module socketio/types/protocol
 */

import type { BaseRequest } from "@office4ai/shared";

/**
 * PPT Protocol namespace
 */
export namespace PptProtocol {
  // Content Retrieval
  export interface GetCurrentSlideElementsRequest extends BaseRequest {}

  export interface GetSlideElementsRequest extends BaseRequest {
    slideIndex: number;
    options?: {
      includeText?: boolean;
      includeImages?: boolean;
      includeShapes?: boolean;
      includeTables?: boolean;
      includeCharts?: boolean;
    };
  }

  export interface GetSlideScreenshotRequest extends BaseRequest {
    slideIndex: number;
    options?: {
      format?: "png" | "jpeg";
      quality?: number;
    };
  }

  export interface GetSlideInfoRequest extends BaseRequest {
    slideIndex?: number;
  }

  export interface GetSlideLayoutsRequest extends BaseRequest {
    options?: {
      includePlaceholders?: boolean;
    };
  }

  // Content Insertion
  export interface InsertTextRequest extends BaseRequest {
    text: string;
    options?: {
      slideIndex?: number;
      left?: number;
      top?: number;
      width?: number;
      height?: number;
      fontSize?: number;
      fontName?: string;
      color?: string;
      fillColor?: string;
    };
  }

  export interface InsertImageRequest extends BaseRequest {
    image: {
      base64: string;
    };
    options?: {
      slideIndex?: number;
      left?: number;
      top?: number;
      width?: number;
      height?: number;
    };
  }

  export interface InsertTableRequest extends BaseRequest {
    options: {
      rows: number;
      columns: number;
      slideIndex?: number;
      left?: number;
      top?: number;
      data?: string[][];
    };
  }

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
    options?: {
      slideIndex?: number;
      left?: number;
      top?: number;
      width?: number;
      height?: number;
      fillColor?: string;
      borderColor?: string;
      borderWidth?: number;
      text?: string;
    };
  }

  // Slide Management
  export interface DeleteSlideRequest extends BaseRequest {
    slideIndex: number;
  }

  export interface AddSlideRequest extends BaseRequest {
    options?: {
      insertIndex?: number;
      layout?: string;
    };
  }

  export interface MoveSlideRequest extends BaseRequest {
    fromIndex: number;
    toIndex: number;
  }

  export interface GotoSlideRequest extends BaseRequest {
    slideIndex: number;
  }

  // Update Operations
  export interface UpdateTextBoxRequest extends BaseRequest {
    elementId: string;
    updates: {
      text?: string;
      fontSize?: number;
      fontName?: string;
      color?: string;
      fillColor?: string;
      bold?: boolean;
      italic?: boolean;
    };
  }

  export interface DeleteElementRequest extends BaseRequest {
    elementId?: string;
    elementIds?: string[];
    slideIndex?: number;
  }

  export interface UpdateImageRequest extends BaseRequest {
    elementId: string;
    image: {
      base64: string;
    };
    options?: {
      keepDimensions?: boolean;
      width?: number;
      height?: number;
    };
  }

  export interface UpdateTableCellRequest extends BaseRequest {
    elementId: string;
    cells: Array<{
      rowIndex: number;
      columnIndex: number;
      text: string;
    }>;
  }

  export interface UpdateTableRowColumnRequest extends BaseRequest {
    elementId: string;
    rows?: Array<{
      rowIndex: number;
      values: string[];
    }>;
    columns?: Array<{
      columnIndex: number;
      values: string[];
    }>;
  }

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

  export interface ReorderElementRequest extends BaseRequest {
    elementId: string;
    slideIndex?: number;
    action: "bringToFront" | "sendToBack" | "bringForward" | "sendBackward";
  }
}

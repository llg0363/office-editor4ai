/**
 * Shared Types
 *
 * Re-exports all shared TypeScript type definitions for Socket.IO communication.
 *
 * @module shared
 */

// Export error codes (contains ErrorCode type and ErrorCodes value)
export * from "./error-codes";

// Export protocol utilities
export * from "./protocol";

// Export shared components
export * from "./components/NavigationTree";
export * from "./components/CallRecord";

// Export store
export * from "./store";

// Export namespaces from socketio-types (namespaces need regular exports, not export type)
export { WordEvents, PptEvents, ExcelEvents, ClientEvents } from "./socketio-types";

// Export types from socketio-types (exclude ErrorCode/ErrorCodeValue to avoid conflicts)
export type {
  BaseRequest,
  BaseResponse,
  ErrorResponse,
  HandshakeData,
  ConnectionEstablished,
  GetContentOptions,
  TextFormat,
  ReplaceContent,
  ReplaceOptions,
  ImageData,
  InsertLocation,
  TableInsertOptions,
  EquationOptions,
  TOCOptions,
  ExportOptions,
  ContentInfo,
  AnyContentElement,
  SlideElementsOptions,
  ScreenshotOptions,
  TextInsertOptions,
  SlideImageData,
  ElementInsertOptions,
  SlideTableInsertOptions,
  ShapeInsertOptions,
  TextBoxUpdates,
  SlideElement,
  RelativePosition,
  SlideTextInfo,
  SlideImageInfo,
  SlideFillInfo,
  SlideBackgroundInfo,
  SlideLayoutTemplate,
  ExcelTableInsertOptions,
  RequestHandler,
} from "./socketio-types";

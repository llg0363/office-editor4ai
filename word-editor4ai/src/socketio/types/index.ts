/**
 * Socket.IO Types Exports
 *
 * @module socketio/types
 */

export { WordProtocol, default } from './protocol';
export type { WordProtocol as WordProtocolNamespace } from './protocol';

// Re-export all direct types for convenience
export type {
  // Base types
  BaseRequest,
  BaseResponse,
  ErrorResponse,
  // Content types
  GetContentOptions,
  ContentInfo,
  ContentMetadata,
  ParagraphElement,
  InlinePictureElement,
  TableElement,
  TableCellInfo,
  ContentControlElement,
  AnyContentElement,
  // Event types
  GetSelectedContentRequest,
  GetSelectedContentResponse,
  TextFormat,
  InsertTextRequest,
  InsertTextResponse,
  ProtocolImageData,
  ReplaceContent,
  ReplaceSelectionRequest,
  ReplaceSelectionResponse,
} from './protocol';

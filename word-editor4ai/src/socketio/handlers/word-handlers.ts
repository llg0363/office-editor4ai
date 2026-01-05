/**
 * Word Event Handlers
 *
 * Socket.IO event handlers for Word operations.
 *
 * @module socketio/handlers/word-handlers
 */

import type {
  BaseRequest,
  WordEvents,
  ErrorCode,
} from '@/shared';
import { ErrorCodes } from '@/shared';
import type { Logger } from '../types';
import { BaseHandler } from './base-handler';
import { getSelectedContent } from '../../word-tools/selectedContent';
import { replaceSelection } from '../../word-tools/replaceSelection';
import type { ContentInfo } from '../../word-tools/selectedContent';

/**
 * Handler for word:get:selectedContent event
 */
export class GetSelectedContentHandler extends BaseHandler<WordEvents.GetSelectedContentRequest> {
  constructor(logger?: Logger) {
    super('GetSelectedContent', logger);
  }

  protected async execute(request: WordEvents.GetSelectedContentRequest): Promise<ContentInfo> {
    this.log('debug', `Getting selected content (requestId: ${request.requestId})`);

    // Call word-tools function
    const result = await getSelectedContent(request.options);

    this.log('debug', `Selected content retrieved: ${result.metadata.characterCount} chars`);

    return result;
  }

  protected getErrorCode(error: unknown): ErrorCode {
    // Map selection-related errors
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      if (message.includes('selection') && message.includes('empty')) {
        return ErrorCodes.SELECTION_EMPTY;
      }
    }

    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:insert:text event
 */
export class InsertTextHandler extends BaseHandler<WordEvents.InsertTextRequest> {
  constructor(logger?: Logger) {
    super('InsertText', logger);
  }

  protected async execute(request: WordEvents.InsertTextRequest): Promise<{
    inserted: boolean;
    position: number;
  }> {
    const { text, location = 'Cursor', format } = request;

    this.log('debug', `Inserting text at ${location} (requestId: ${request.requestId})`);

    // Determine insertion location
    let insertLocation: 'Replace' | 'Start' | 'End' = 'Replace';

    switch (location) {
      case 'Cursor':
        insertLocation = 'Replace'; // Insert at cursor (replace empty selection)
        break;
      case 'Start':
        insertLocation = 'Start';
        break;
      case 'End':
        insertLocation = 'End';
        break;
    }

    let inserted = false;
    let position = 0;

    await Word.run(async (context) => {
      let targetRange: Word.Range;

      // Get target range based on location
      if (location === 'Start') {
        // Insert at document start
        const body = context.document.body;
        targetRange = body.getRange('Start');
      } else if (location === 'End') {
        // Insert at document end
        const body = context.document.body;
        targetRange = body.getRange('End');
      } else {
        // Insert at cursor (current selection)
        const selection = context.document.getSelection();
        selection.load('text');
        await context.sync();
        targetRange = selection;
      }

      // Insert text
      const insertedRange = targetRange.insertText(text, insertLocation);

      // Apply formatting if provided
      if (format) {
        const font = insertedRange.font;
        if (format.bold !== undefined) font.bold = format.bold;
        if (format.italic !== undefined) font.italic = format.italic;
        if (format.fontSize !== undefined) font.size = format.fontSize;
        if (format.fontName !== undefined) font.name = format.fontName;
        if (format.color !== undefined) font.color = format.color;
        if (format.underline !== undefined) font.underline = format.underline as Word.UnderlineType;
      }

      await context.sync();

      // Get position
      insertedRange.load('text');
      await context.sync();

      inserted = true;
      position = insertedRange.text.length;
    });

    this.log('debug', `Text inserted successfully at position ${position}`);

    return { inserted, position };
  }

  protected getErrorCode(_error: unknown): ErrorCode {
    return ErrorCodes.OFFICE_API_ERROR;
  }
}

/**
 * Handler for word:replace:selection event
 */
export class ReplaceSelectionHandler extends BaseHandler<WordEvents.ReplaceSelectionRequest> {
  constructor(logger?: Logger) {
    super('ReplaceSelection', logger);
  }

  protected async execute(request: WordEvents.ReplaceSelectionRequest): Promise<{
    replaced: boolean;
    characterCount: number;
  }> {
    const { content } = request;

    this.log('debug', `Replacing selection (requestId: ${request.requestId})`);

    // Call word-tools replaceSelection function
    await replaceSelection({
      text: content.text,
      images: content.images,
      format: content.format,
      replaceSelection: true,
    });

    // Calculate character count
    const characterCount = content.text ? content.text.length : 0;

    this.log('debug', `Selection replaced: ${characterCount} chars`);

    return {
      replaced: true,
      characterCount,
    };
  }

  protected getErrorCode(error: unknown): ErrorCode {
    // Map selection-related errors
    if (error instanceof Error) {
      const message = error.message.toLowerCase();

      if (message.includes('selection') && message.includes('empty')) {
        return ErrorCodes.SELECTION_EMPTY;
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

  constructor(logger?: Logger) {
    this.getSelectedContent = new GetSelectedContentHandler(logger);
    this.insertText = new InsertTextHandler(logger);
    this.replaceSelection = new ReplaceSelectionHandler(logger);
  }

  /**
   * Get all handlers as a map
   */
  getHandlers(): Map<string, BaseHandler> {
    return new Map<string, BaseHandler>([
      ['word:get:selectedContent', this.getSelectedContent],
      ['word:insert:text', this.insertText],
      ['word:replace:selection', this.replaceSelection],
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

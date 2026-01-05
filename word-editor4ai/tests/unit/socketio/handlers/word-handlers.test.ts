/**
 * Word event handlers unit tests
 *
 * 测试 Word 事件处理器的核心功能。
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { GetSelectedContentHandler, InsertTextHandler, ReplaceSelectionHandler } from '@/socketio/handlers/word-handlers';
import * as selectedContent from '@/word-tools/selectedContent';
import * as replaceSelection from '@/word-tools/replaceSelection';
import { ErrorCodes } from '@/shared';

// Mock Word API functions
vi.mock('@/word-tools/selectedContent', () => ({
  getSelectedContent: vi.fn(),
}));

vi.mock('@/word-tools/replaceSelection', () => ({
  replaceSelection: vi.fn(),
}));

// Mock Word.run globally
global.Word = {
  run: vi.fn((callback) => {
    let insertedRange: any = null;

    const mockContext = {
      document: {
        getSelection: vi.fn(() => ({
          text: 'Mock selection',
          load: vi.fn(),
          insertText: vi.fn((text: string) => {
            insertedRange = {
              font: {},
              text,
              load: vi.fn(),
            };
            return insertedRange;
          }),
        })),
        body: {
          getRange: vi.fn(() => ({
            insertText: vi.fn((text: string) => {
              insertedRange = {
                font: {},
                text,
                load: vi.fn(),
              };
              return insertedRange;
            }),
          })),
          load: vi.fn(),
        },
        load: vi.fn(),
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };

    return Promise.resolve(callback(mockContext));
  }),
} as any;

describe('GetSelectedContentHandler', () => {
  let handler: GetSelectedContentHandler;

  beforeEach(() => {
    handler = new GetSelectedContentHandler();
    vi.clearAllMocks();
  });

  it('should handle get selected content request', async () => {
    const mockContent = {
      text: 'Selected text',
      elements: [],
      metadata: {
        isEmpty: false,
        characterCount: 13,
        paragraphCount: 1,
        tableCount: 0,
        imageCount: 0,
      },
    };

    vi.mocked(selectedContent.getSelectedContent).mockResolvedValue(mockContent);

    const request = {
      requestId: 'req-123',
      documentUri: 'file:///test.docx',
      options: { includeText: true },
    };

    // 使用 callback 模式
    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(selectedContent.getSelectedContent).toHaveBeenCalledWith(request.options);
    expect(response).toEqual({
      requestId: 'req-123',
      success: true,
      data: mockContent,
      timestamp: expect.any(Number),
      duration: expect.any(Number),
    });
  });

  it('should handle errors gracefully', async () => {
    vi.mocked(selectedContent.getSelectedContent).mockRejectedValue(
      new Error('Office API error')
    );

    const request = {
      requestId: 'req-error',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error).toEqual({
      code: ErrorCodes.OFFICE_API_ERROR,
      message: 'Office API error',
    });
  });

  it('should map selection empty errors', async () => {
    vi.mocked(selectedContent.getSelectedContent).mockRejectedValue(
      new Error('Selection is empty')
    );

    const request = {
      requestId: 'req-empty',
      documentUri: 'file:///test.docx',
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.error?.code).toBe(ErrorCodes.SELECTION_EMPTY);
  });
});

describe('InsertTextHandler', () => {
  let handler: InsertTextHandler;

  beforeEach(() => {
    handler = new InsertTextHandler();
    vi.clearAllMocks();
  });

  it('should insert text at cursor', async () => {
    const request = {
      requestId: 'req-456',
      documentUri: 'file:///test.docx',
      text: 'Hello World',
      location: 'Cursor' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(response.data).toEqual({
      inserted: true,
      position: expect.any(Number),
    });
  });

  it('should insert text at start', async () => {
    const request = {
      requestId: 'req-start',
      documentUri: 'file:///test.docx',
      text: 'Start text',
      location: 'Start' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(Word.run).toHaveBeenCalled();
  });

  it('should insert text at end', async () => {
    const request = {
      requestId: 'req-end',
      documentUri: 'file:///test.docx',
      text: 'End text',
      location: 'End' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(true);
    expect(Word.run).toHaveBeenCalled();
  });

  it('should handle Office API errors', async () => {
    (Word.run as any).mockRejectedValue(new Error('Insert failed'));

    const request = {
      requestId: 'req-error',
      documentUri: 'file:///test.docx',
      text: 'Test',
      location: 'Cursor' as const,
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });
});

describe('ReplaceSelectionHandler', () => {
  let handler: ReplaceSelectionHandler;

  beforeEach(() => {
    handler = new ReplaceSelectionHandler();
    vi.clearAllMocks();
  });

  it('should replace selection with text', async () => {
    vi.mocked(replaceSelection.replaceSelection).mockResolvedValue(undefined);

    const request = {
      requestId: 'req-789',
      documentUri: 'file:///test.docx',
      content: {
        text: 'New content',
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(replaceSelection.replaceSelection).toHaveBeenCalledWith({
      text: 'New content',
      format: undefined,
      images: undefined,
      replaceSelection: true,
    });
    expect(response.success).toBe(true);
  });

  it('should handle replace errors', async () => {
    vi.mocked(replaceSelection.replaceSelection).mockRejectedValue(
      new Error('Replace failed')
    );

    const request = {
      requestId: 'req-replace-error',
      documentUri: 'file:///test.docx',
      content: {
        text: 'Test',
      },
    };

    let response: any;
    const callback = (res: any) => { response = res; };

    await handler.handle(request, callback);

    expect(response.success).toBe(false);
    expect(response.error?.code).toBe(ErrorCodes.OFFICE_API_ERROR);
  });
});
